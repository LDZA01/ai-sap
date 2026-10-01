from __future__ import annotations

from threading import Event
from datetime import datetime
from pathlib import Path
from shutil import copy2
from typing import Callable

from openpyxl import load_workbook

from app.characteristic_reader import CharacteristicStatusWriter, load_characteristics
from app.mm02_characteristic_runner import (
    CharacteristicNotFoundError,
    ClassificationViewError,
    MaterialNotFoundError,
    Mm02CharacteristicRunner,
)
from app.models import AppConfig, EmailConfig, RunResult, RuntimeConfig, SapConfig
from app.runner import close_logger, setup_logger
from app.sap_gui import SapGuiClient

ProgressCallback = Callable[[dict], None] | None


def _notify(callback: ProgressCallback, data: dict) -> None:
    """Call the progress callback safely, ignoring any errors."""
    if callback is not None:
        try:
            callback(data)
        except Exception:
            pass


def read_logon_config(path: Path) -> AppConfig:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    params = {
        str(row[0]).strip().upper(): "" if row[1] is None else str(row[1]).strip()
        for row in sheet.iter_rows(min_row=1, max_col=2, values_only=True)
        if row and row[0] is not None
    }
    workbook.close()

    missing = [
        key
        for key in ["SAP_LOGON_PATH", "CONNECTION_NAME", "CLIENT", "USER", "PASSWORD"]
        if not params.get(key)
    ]
    if missing:
        raise ValueError(f"Missing config value: {', '.join(missing)}")

    sap = SapConfig(
        sap_logon_path=params["SAP_LOGON_PATH"],
        connection_name=params["CONNECTION_NAME"],
        client=params["CLIENT"],
        username=params["USER"],
        password=params["PASSWORD"],
        language=params.get("LANGUAGE", "EN") or "EN",
        multi_logon_option="continue_without_ending",
    )
    runtime = RuntimeConfig(
        skip_success_rows=True,
        stop_on_error=True,
        screenshot_on_error=False,
        dry_run=False,
        send_email=False,
        output_folder="outputs",
        log_folder="logs",
    )
    email = EmailConfig("", 587, "", "", [], "", "")
    return AppConfig(sap=sap, email=email, runtime=runtime)


def validate_characteristic_files(
    config_path: Path,
    characteristic_path: Path,
    format_name: str = "paper",
    row_limit: int | None = None,
) -> list[str]:
    errors: list[str] = []
    if row_limit is not None and row_limit < 1:
        errors.append("Characteristic: row limit must be at least 1")
    try:
        read_logon_config(config_path)
    except Exception as exc:
        errors.append(f"Config: {exc}")
    try:
        # Use limit=1 — validation only checks the file is readable and has data.
        # Loading all rows here would be slow for large files.
        items = load_characteristics(characteristic_path, limit=1, format_name=format_name)
        if not items:
            errors.append("Characteristic: no data rows found")
    except Exception as exc:
        errors.append(f"Characteristic: {exc}")
    return errors


def run_characteristic_process(
    config_path: Path,
    characteristic_path: Path,
    base_dir: Path,
    format_name: str = "paper",
    stop_event: Event | None = None,
    row_limit: int | None = None,
    progress_callback: ProgressCallback = None,
    artifact_dir: Path | None = None,
) -> RunResult:
    if row_limit is not None and row_limit < 1:
        raise ValueError("Row limit must be at least 1")

    config = read_logon_config(config_path)
    log_dir = artifact_dir / "logs" if artifact_dir is not None else base_dir / config.runtime.log_folder
    output_dir = artifact_dir / "outputs" if artifact_dir is not None else base_dir / config.runtime.output_folder
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{characteristic_path.stem}_mm02_result{characteristic_path.suffix}"
    copy2(characteristic_path, output_path)

    logger, log_path = setup_logger(log_dir)
    items = load_characteristics(output_path, limit=row_limit, format_name=format_name)
    logger.info("Start MM02 characteristic update. format=%s rows=%s", format_name, len(items))
    _notify(progress_callback, {"type": "start", "total": len(items), "format": format_name})

    sap = SapGuiClient(config.sap, logger)
    _notify(progress_callback, {"type": "status", "message": "กำลัง Login SAP..."})
    try:
        logger.info("Connecting to SAP GUI")
        sap.connect()
        logger.info("SAP GUI connected and verified")
    except Exception:
        logger.exception("Could not connect to or verify SAP GUI session")
        try:
            sap.close()
        finally:
            close_logger(logger)
        raise
    _notify(progress_callback, {"type": "status", "message": "Login สำเร็จ ✓ กำลังโหลดข้อมูล..."})
    runner = Mm02CharacteristicRunner(sap, log_dir, logger)
    status_writer: CharacteristicStatusWriter | None = None

    def save_statuses() -> None:
        nonlocal status_writer
        if status_writer is None:
            status_writer = CharacteristicStatusWriter(output_path, format_name=format_name)
        status_writer.set_items_status(items)
        status_writer.save()

    success_count = 0
    error_count = 0
    skipped_count = 0
    stopped = False
    halted = False
    halt_reason = ""

    try:
        for item in items:
            if stop_event is not None and stop_event.is_set():
                logger.info("MM02 characteristic update stopped by user before row %s", item.row_number)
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
                message = runner.update_item(item, format_name=format_name)
                if message.status in {"E", "A"}:
                    item.error = message.message or message.result or "SAP returned an error"
                    error_count += 1
                    logger.error("Row %s failed: %s", item.row_number, item.error)
                else:
                    item.error = "Success"
                    success_count += 1
                    logger.info("Row %s completed: %s", item.row_number, message.message)
            except MaterialNotFoundError as exc:
                item.error = "Not Found"
                error_count += 1
                logger.warning("Row %s material not found: %s", item.row_number, exc)
                try:
                    runner.reset_to_mm02()
                except Exception as reset_exc:
                    logger.warning("Could not reset MM02 after Not Found row %s: %s", item.row_number, reset_exc)
                _notify(progress_callback, {
                    "type": "progress",
                    "row": item.row_number,
                    "material": item.material,
                    "status": item.error,
                    "success": success_count,
                    "error": error_count,
                    "skipped": skipped_count,
                })
                continue
            except ClassificationViewError as exc:
                item.error = str(exc)
                error_count += 1
                logger.exception(
                    "Row %s failed while selecting View Classification",
                    item.row_number,
                )
                if config.runtime.screenshot_on_error:
                    screenshot_path = log_dir / f"mm02_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp"
                    sap.screenshot(screenshot_path)
                try:
                    runner.reset_to_mm02()
                except Exception as reset_exc:
                    logger.warning(
                        "Could not reset MM02 after Classification view error on row %s: %s",
                        item.row_number,
                        reset_exc,
                    )
                    halted = True
                    halt_reason = f"Classification error และ reset MM02 ไม่สำเร็จ: {reset_exc}"
                    _notify(progress_callback, {
                        "type": "progress",
                        "row": item.row_number,
                        "material": item.material,
                        "status": item.error,
                        "success": success_count,
                        "error": error_count,
                        "skipped": skipped_count,
                    })
                    break
                _notify(progress_callback, {
                    "type": "progress",
                    "row": item.row_number,
                    "material": item.material,
                    "status": item.error,
                    "success": success_count,
                    "error": error_count,
                    "skipped": skipped_count,
                })
                continue
            except CharacteristicNotFoundError as exc:
                item.error = "Skipped - Characteristic not found"
                skipped_count += 1

                logger.warning(
                    "Row %s skipped: %s",
                    item.row_number,
                    exc,
                )

                _notify(progress_callback, {
                    "type": "progress",
                    "row": item.row_number,
                    "material": item.material,
                    "status": item.error,
                    "success": success_count,
                    "error": error_count,
                    "skipped": skipped_count,
                })
                continue

            except Exception as exc:
                item.error = str(exc)
                error_count += 1
                logger.exception("Row %s failed", item.row_number)
                if _is_fatal_sap_error(exc):
                    halted = True
                    halt_reason = f"SAP GUI ไม่พร้อม: {exc}"
                    save_statuses()
                    logger.error("Fatal SAP GUI error detected. Stopping MM02 batch at row %s.", item.row_number)
                    _notify(progress_callback, {
                        "type": "progress",
                        "row": item.row_number,
                        "material": item.material,
                        "status": item.error,
                        "success": success_count,
                        "error": error_count,
                        "skipped": skipped_count,
                    })
                    break
                if config.runtime.screenshot_on_error:
                    screenshot_path = log_dir / f"mm02_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp"
                    sap.screenshot(screenshot_path)
                if config.runtime.stop_on_error:
                    try:
                        runner.reset_to_mm02()
                    except Exception as reset_exc:
                        logger.warning("Could not reset MM02 after row %s error: %s", item.row_number, reset_exc)
                        halted = True
                        halt_reason = f"Reset MM02 ไม่สำเร็จ: {reset_exc}"
                        _notify(progress_callback, {
                            "type": "progress",
                            "row": item.row_number,
                            "material": item.material,
                            "status": item.error,
                            "success": success_count,
                            "error": error_count,
                            "skipped": skipped_count,
                        })
                        break
                    _notify(progress_callback, {
                        "type": "progress",
                        "row": item.row_number,
                        "material": item.material,
                        "status": item.error,
                        "success": success_count,
                        "error": error_count,
                        "skipped": skipped_count,
                    })
                    continue
            finally:
                save_statuses()
            _notify(progress_callback, {
                "type": "progress",
                "row": item.row_number,
                "material": item.material,
                "status": item.error,
                "success": success_count,
                "error": error_count,
                "skipped": skipped_count,
            })
    finally:
        try:
            if status_writer is not None:
                status_writer.close()
        finally:
            try:
                sap.close()
            except Exception as exc:
                logger.warning("Could not close SAP connection: %s", exc)
            finally:
                logger.info("Finished MM02 characteristic update. success=%s error=%s skipped=%s",
                            success_count, error_count, skipped_count)
                close_logger(logger)
    return RunResult(output_path, log_path, success_count, error_count, skipped_count, False,
                     stopped, halted, halt_reason)


def _is_fatal_sap_error(exc: Exception) -> bool:
    text = str(exc).lower()
    fatal_markers = [
        "rpc server is unavailable",
        "remote procedure call failed",
        "sapfewdbg",
        "disconnected from its clients",   # COM 0x80010108 — SAP GUI session lost
        "the server threw an exception",
    ]
    return any(marker in text for marker in fatal_markers)
