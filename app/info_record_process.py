from __future__ import annotations

from datetime import datetime
from pathlib import Path
from shutil import copy2
from threading import Event

from app.characteristic_process import ProgressCallback, _is_fatal_sap_error, _notify, read_logon_config
from app.info_record_reader import INFO_RECORD_FORMAT, InfoRecordStatusWriter, load_info_records
from app.info_record_flag_reader import INFO_RECORD_FLAG_FORMAT, InfoRecordFlagStatusWriter, load_info_record_flags
from app.me12_info_record_runner import InfoRecordSaveUnconfirmedError, Me12InfoRecordRunner
from app.me15_info_record_runner import InfoRecordFlagSkipped, Me15InfoRecordRunner
from app.info_record_flag_actions import FlagActions
from app.models import RunResult
from app.runner import close_logger, setup_logger
from app.sap_gui import SapGuiClient


def run_info_record_process(
    config_path: Path,
    source_path: Path,
    base_dir: Path,
    stop_event: Event | None = None,
    row_limit: int | None = None,
    progress_callback: ProgressCallback = None,
    artifact_dir: Path | None = None,
    format_name: str = INFO_RECORD_FORMAT,
    flag_actions: FlagActions | None = None,
) -> RunResult:
    if format_name not in {INFO_RECORD_FORMAT, INFO_RECORD_FLAG_FORMAT}:
        raise ValueError(f"Unsupported Info Record format: {format_name}")
    is_flag = format_name == INFO_RECORD_FLAG_FORMAT
    actions = flag_actions or FlagActions()
    transaction = "ME15" if is_flag else "ME12"
    title = "Info Record - Flag" if is_flag else "Info Record - Tolerance"
    load_items = load_info_record_flags if is_flag else load_info_records
    writer_type = InfoRecordFlagStatusWriter if is_flag else InfoRecordStatusWriter
    runner_type = Me15InfoRecordRunner if is_flag else Me12InfoRecordRunner
    config = read_logon_config(config_path)
    items = load_items(source_path, limit=row_limit)
    if not items:
        raise ValueError(f"{title}: no data rows found")
    log_dir = artifact_dir / "logs" if artifact_dir is not None else base_dir / config.runtime.log_folder
    output_dir = artifact_dir / "outputs" if artifact_dir is not None else base_dir / config.runtime.output_folder
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{source_path.stem}_{transaction.lower()}_result.xlsx"
    copy2(source_path, output_path)
    logger, log_path = setup_logger(log_dir)
    writer = None
    sap = None
    success_count = error_count = skipped_count = 0
    stopped = halted = False
    halt_reason = ""
    try:
        writer = writer_type(output_path)
        writer.save()
        logger.info("Start %s %s. rows=%s", transaction, title, len(items))
        _notify(progress_callback, {"type": "start", "total": len(items), "format": format_name})
        if stop_event is not None and stop_event.is_set():
            stopped = True
        else:
            _notify(progress_callback, {"type": "status", "message": f"กำลัง Login SAP สำหรับ {transaction}..."})
            sap = SapGuiClient(config.sap, logger)
            sap.connect()
            runner = runner_type(sap, logger, actions=actions) if is_flag else runner_type(sap, logger)
            _notify(progress_callback, {"type": "status", "message": "Login สำเร็จ · กำลังอัปเดต Info Record"})
            for item in items:
                if stop_event is not None and stop_event.is_set():
                    stopped = True
                    break
                already_done = item.confirmed_for(actions) if is_flag else item.error.strip().upper() == "SUCCESS"
                if config.runtime.skip_success_rows and already_done:
                    skipped_count += 1
                    logger.info("Row %s skipped: already marked Success", item.row_number)
                    _notify(progress_callback, {
                        "type": "progress", "row": item.row_number, "material": item.material,
                        "info_record": item.info_record,
                        "status": "Skipped - Already Success", "success": success_count,
                        "error": error_count, "skipped": skipped_count,
                    })
                    continue
                try:
                    item.error = "Processing"
                    if is_flag:
                        item.flag_results = (*actions.as_tuple(), "", "")
                    _notify(progress_callback, {
                        "type": "status",
                        "message": f"{transaction} แถว {item.row_number} · Info Rec. {item.info_record} · Material {item.material}"
                                   f" · Supplier {item.supplier} · POrg {item.purchasing_org} · Plnt {item.plant}",
                    })
                    message = runner.update_item(item)
                    item.error = "Success"
                    success_count += 1
                    logger.info("Row %s completed: %s", item.row_number, message.message)
                except InfoRecordFlagSkipped as exc:
                    item.error = f"Skipped - {exc}"
                    skipped_count += 1
                    logger.info("ME15 row %s skipped: %s", item.row_number, exc)
                except Exception as exc:
                    item.error = f"Error - {exc}"
                    error_count += 1
                    logger.exception("%s row %s failed", transaction, item.row_number)
                    if config.runtime.screenshot_on_error:
                        sap.screenshot(log_dir / f"{transaction.lower()}_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp")
                    # ME15 errors belong to the current row, including uncertain saves.
                    # Never replay the row: continue only after a verified reset. ME12
                    # retains its existing immediate halt for fatal/unconfirmed saves.
                    if not is_flag and (_is_fatal_sap_error(exc) or isinstance(exc, InfoRecordSaveUnconfirmedError)):
                        halted = True
                        halt_reason = f"{transaction} ต้องตรวจสอบก่อนทำต่อ: {exc}"
                    else:
                        try:
                            if is_flag:
                                runner.reset_to_me15()
                                logger.info("ME15 reset verified after row %s error; continuing with the next row without retrying this row",
                                            item.row_number)
                                if isinstance(exc, InfoRecordSaveUnconfirmedError):
                                    logger.warning("ME15 row %s save outcome remains unconfirmed; recorded as Error, check SAP before rerunning this row",
                                                   item.row_number)
                            else:
                                runner.reset_to_me12()
                        except Exception as reset_exc:
                            logger.exception("Could not reset %s after row %s", transaction, item.row_number)
                            halted = True
                            halt_reason = f"Reset {transaction} ไม่สำเร็จ: {reset_exc}"
                finally:
                    # Update one cell in the existing workbook, then persist every row.
                    writer.set_item_status(item)
                    writer.save()
                    _notify(progress_callback, {
                        "type": "progress", "row": item.row_number, "material": item.material,
                        "info_record": item.info_record,
                        "status": item.error, "success": success_count,
                        "error": error_count, "skipped": skipped_count,
                    })
                if halted:
                    break
    finally:
        try:
            if writer is not None:
                writer.close()
        finally:
            try:
                if sap is not None:
                    sap.close()
            except Exception as exc:
                logger.warning("Could not close SAP connection: %s", exc)
            finally:
                logger.info("Finished %s %s. success=%s error=%s skipped=%s",
                            transaction, title, success_count, error_count, skipped_count)
                close_logger(logger)
    return RunResult(output_path, log_path, success_count, error_count, skipped_count, False,
                     stopped, halted, halt_reason)
