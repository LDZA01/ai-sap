from __future__ import annotations

from datetime import datetime
from pathlib import Path
from shutil import copy2
from threading import Event

from app.characteristic_process import ProgressCallback, _is_fatal_sap_error, _notify, read_logon_config
from app.info_record_reader import INFO_RECORD_FORMAT, InfoRecordStatusWriter, load_info_records
from app.me12_info_record_runner import InfoRecordSaveUnconfirmedError, Me12InfoRecordRunner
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
) -> RunResult:
    config = read_logon_config(config_path)
    items = load_info_records(source_path, limit=row_limit)
    if not items:
        raise ValueError("Info Record - Tolerance: no data rows found")
    log_dir = artifact_dir / "logs" if artifact_dir is not None else base_dir / config.runtime.log_folder
    output_dir = artifact_dir / "outputs" if artifact_dir is not None else base_dir / config.runtime.output_folder
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{source_path.stem}_me12_result.xlsx"
    copy2(source_path, output_path)
    logger, log_path = setup_logger(log_dir)
    writer = None
    sap = None
    success_count = error_count = skipped_count = 0
    stopped = halted = False
    halt_reason = ""
    try:
        writer = InfoRecordStatusWriter(output_path)
        writer.save()
        logger.info("Start ME12 Info Record tolerance update. rows=%s", len(items))
        _notify(progress_callback, {"type": "start", "total": len(items), "format": INFO_RECORD_FORMAT})
        if stop_event is not None and stop_event.is_set():
            stopped = True
        else:
            _notify(progress_callback, {"type": "status", "message": "กำลัง Login SAP สำหรับ ME12..."})
            sap = SapGuiClient(config.sap, logger)
            sap.connect()
            runner = Me12InfoRecordRunner(sap, logger)
            _notify(progress_callback, {"type": "status", "message": "Login สำเร็จ · กำลังอัปเดต Info Record"})
            for item in items:
                if stop_event is not None and stop_event.is_set():
                    stopped = True
                    break
                if config.runtime.skip_success_rows and item.error.strip().upper() == "SUCCESS":
                    skipped_count += 1
                    logger.info("Row %s skipped: already marked Success", item.row_number)
                    _notify(progress_callback, {
                        "type": "progress", "row": item.row_number, "material": item.material,
                        "status": "Skipped - Already Success", "success": success_count,
                        "error": error_count, "skipped": skipped_count,
                    })
                    continue
                try:
                    item.error = "Processing"
                    _notify(progress_callback, {
                        "type": "status",
                        "message": f"ME12 แถว {item.row_number} · Info Rec. {item.info_record} · Material {item.material}"
                                   f" · Supplier {item.supplier} · POrg {item.purchasing_org} · Plnt {item.plant}",
                    })
                    message = runner.update_item(item)
                    item.error = "Success"
                    success_count += 1
                    logger.info("Row %s completed: %s", item.row_number, message.message)
                except Exception as exc:
                    item.error = f"Error - {exc}"
                    error_count += 1
                    logger.exception("ME12 row %s failed", item.row_number)
                    if config.runtime.screenshot_on_error:
                        sap.screenshot(log_dir / f"me12_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp")
                    if _is_fatal_sap_error(exc) or isinstance(exc, InfoRecordSaveUnconfirmedError):
                        halted = True
                        halt_reason = f"ME12 ต้องตรวจสอบก่อนทำต่อ: {exc}"
                    else:
                        try:
                            runner.reset_to_me12()
                        except Exception as reset_exc:
                            logger.exception("Could not reset ME12 after row %s", item.row_number)
                            halted = True
                            halt_reason = f"Reset ME12 ไม่สำเร็จ: {reset_exc}"
                finally:
                    # Update one cell in the existing workbook, then persist every row.
                    writer.set_item_status(item)
                    writer.save()
                    _notify(progress_callback, {
                        "type": "progress", "row": item.row_number, "material": item.material,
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
                logger.info("Finished ME12 tolerance update. success=%s error=%s skipped=%s",
                            success_count, error_count, skipped_count)
                close_logger(logger)
    return RunResult(output_path, log_path, success_count, error_count, skipped_count, False,
                     stopped, halted, halt_reason)
