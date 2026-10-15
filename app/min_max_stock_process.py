from __future__ import annotations

from datetime import datetime
from pathlib import Path
from shutil import copy2
from threading import Event

from app.characteristic_process import ProgressCallback, _is_fatal_sap_error, _notify, read_logon_config
from app.min_max_stock_reader import MIN_MAX_STOCK_FORMAT, MinMaxStockStatusWriter, load_min_max_stock
from app.mm02_min_max_stock_runner import PLANT, MinMaxStockSaveUnconfirmedError, Mm02MinMaxStockRunner
from app.models import RunResult
from app.runner import close_logger, setup_logger
from app.sap_gui import SapGuiClient


def run_min_max_stock_process(
    config_path: Path,
    source_path: Path,
    base_dir: Path,
    stop_event: Event | None = None,
    row_limit: int | None = None,
    progress_callback: ProgressCallback = None,
    artifact_dir: Path | None = None,
) -> RunResult:
    config = read_logon_config(config_path)
    items = load_min_max_stock(source_path, limit=row_limit)
    if not items:
        raise ValueError("Min-Max Stock: no data rows found")
    log_dir = artifact_dir / "logs" if artifact_dir is not None else base_dir / config.runtime.log_folder
    output_dir = artifact_dir / "outputs" if artifact_dir is not None else base_dir / config.runtime.output_folder
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{source_path.stem}_min_max_stock_result.xlsx"
    copy2(source_path, output_path)
    logger, log_path = setup_logger(log_dir)
    writer = None
    sap = None
    success_count = error_count = skipped_count = 0
    stopped = halted = False
    halt_reason = ""
    try:
        writer = MinMaxStockStatusWriter(output_path)
        writer.save()
        logger.info("Start Min-Max Stock update. plant=%s rows=%s", PLANT, len(items))
        _notify(progress_callback, {"type": "start", "total": len(items), "format": MIN_MAX_STOCK_FORMAT})
        if stop_event is not None and stop_event.is_set():
            stopped = True
        else:
            _notify(progress_callback, {"type": "status", "message": "กำลัง Login SAP สำหรับ Min-Max Stock..."})
            sap = SapGuiClient(config.sap, logger)
            sap.connect()
            runner = Mm02MinMaxStockRunner(sap, logger)
            _notify(progress_callback, {"type": "status", "message": "Login สำเร็จ · กำลังอัปเดต Min-Max Stock"})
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
                        "message": f"Min-Max Stock แถว {item.row_number} · Material {item.material}"
                                   f" · Plant {PLANT} · Min {item.minimum} · Max {item.maximum}",
                    })
                    message = runner.update_item(item)
                    item.error = "Success"
                    success_count += 1
                    logger.info("Row %s completed: %s", item.row_number, message.message)
                except Exception as exc:
                    item.error = f"Error - {exc}"
                    error_count += 1
                    logger.exception("Min-Max Stock row %s failed", item.row_number)
                    if config.runtime.screenshot_on_error:
                        sap.screenshot(log_dir / f"min_max_stock_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp")
                    if _is_fatal_sap_error(exc) or isinstance(exc, MinMaxStockSaveUnconfirmedError):
                        halted = True
                        halt_reason = f"Min-Max Stock ต้องตรวจสอบก่อนทำต่อ: {exc}"
                    else:
                        try:
                            runner.reset_to_mm02()
                        except Exception as reset_exc:
                            logger.exception("Could not reset MM02 after Min-Max Stock row %s", item.row_number)
                            halted = True
                            halt_reason = f"Reset MM02 สำหรับ Min-Max Stock ไม่สำเร็จ: {reset_exc}"
                finally:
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
                logger.info("Finished Min-Max Stock update. success=%s error=%s skipped=%s",
                            success_count, error_count, skipped_count)
                close_logger(logger)
    return RunResult(output_path, log_path, success_count, error_count, skipped_count, False,
                     stopped, halted, halt_reason)
