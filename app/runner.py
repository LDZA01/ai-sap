from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from threading import Event
from typing import Callable

from app.bom_reader import load_bom
from app.config_reader import read_config
from app.cs01_runner import Cs01Runner, mark_group
from app.mailer import send_result_email
from app.models import RunResult
from app.result_writer import prepare_output_file, update_rows
from app.sap_gui import SapGuiClient


def setup_logger(log_dir: Path) -> tuple[logging.Logger, Path]:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f"run_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.log"
    logger = logging.Logger(f"sap_bom_{log_path.stem}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    return logger, log_path


def close_logger(logger) -> None:
    if isinstance(logger, logging.Logger):
        for handler in list(logger.handlers):
            handler.close()
            logger.removeHandler(handler)


def _notify(callback, data):
    if callback is not None:
        try:
            callback(data)
        except Exception:
            pass


def validate_files(config_path: Path, bom_path: Path) -> list[str]:
    errors: list[str] = []
    try:
        read_config(config_path)
    except Exception as exc:
        errors.append(f"Config: {exc}")
    try:
        _, bom_errors = load_bom(bom_path)
        errors.extend([f"BOM: {error}" for error in bom_errors])
    except Exception as exc:
        errors.append(f"BOM: {exc}")
    return errors


def run_process(
    config_path: Path, bom_path: Path, base_dir: Path,
    stop_event: Event | None = None,
    progress_callback: Callable[[dict], None] | None = None,
    artifact_dir: Path | None = None,
) -> RunResult:
    config = read_config(config_path)
    log_dir = artifact_dir / "logs" if artifact_dir is not None else base_dir / config.runtime.log_folder
    output_dir = artifact_dir / "outputs" if artifact_dir is not None else base_dir / config.runtime.output_folder
    logger, log_path = setup_logger(log_dir)
    sap = None
    try:
        output_path = prepare_output_file(bom_path, output_dir)
        groups, errors = load_bom(output_path)
        if errors:
            raise ValueError("; ".join(errors))
        logger.info("Start SAP BOM upload. dry_run=%s groups=%s", config.runtime.dry_run, len(groups))
        _notify(progress_callback, {"type": "start", "total": len(groups), "format": "bom"})
        cs01 = None
        if not config.runtime.dry_run:
            sap = SapGuiClient(config.sap, logger)
            _notify(progress_callback, {"type": "status", "message": "กำลัง Login SAP..."})
            sap.connect()
            cs01 = Cs01Runner(sap, log_dir, logger)

        success_count = error_count = skipped_count = 0
        stopped = halted = False
        halt_reason = ""
        all_items = [item for group in groups for item in group.items]
        for group in groups:
            # A BOM group is the unit of work; never stop between its components.
            if stop_event is not None and stop_event.is_set():
                stopped = True
                break
            if config.runtime.skip_success_rows and all(item.output_status.upper() == "SUCCESS" for item in group.items):
                mark_group(group, "SKIPPED", "Already marked as SUCCESS")
                skipped_count += 1
                update_rows(output_path, all_items)
            else:
                try:
                    if config.runtime.dry_run:
                        mark_group(group, "SUCCESS", "Dry run completed. SAP was not updated.", "DRY_RUN")
                    else:
                        message = cs01.create_bom(group)
                        if message.status == "W":
                            mark_group(group, "WARNING", message.message, message.result)
                        elif message.status in {"S", ""}:
                            mark_group(group, "SUCCESS", message.message, message.result)
                        else:
                            mark_group(group, "ERROR", message.message, message.result)
                    if group.items[0].output_status == "SUCCESS":
                        success_count += 1
                    elif group.items[0].output_status == "WARNING":
                        skipped_count += 1
                    else:
                        error_count += 1
                except Exception as exc:
                    error_count += 1
                    logger.exception("BOM group %s failed", group.key)
                    mark_group(group, "ERROR", str(exc))
                    if config.runtime.screenshot_on_error and sap is not None:
                        sap.screenshot(log_dir / f"error_{group.key}_{datetime.now().strftime('%H%M%S')}.bmp")
                    fatal = any(marker in str(exc).lower() for marker in (
                        "rpc server is unavailable", "remote procedure call failed", "sapfewdbg",
                        "disconnected from its clients", "the server threw an exception",
                    ))
                    if config.runtime.stop_on_error or fatal:
                        halted = True
                        halt_reason = f"BOM หยุดหลังข้อผิดพลาด: {exc}"
                finally:
                    update_rows(output_path, all_items)
            _notify(progress_callback, {
                "type": "progress", "row": group.items[0].row_number, "material": group.material,
                "status": f"{group.items[0].output_status} — {group.items[0].output_message}",
                "success": success_count, "error": error_count, "skipped": skipped_count,
            })
            if halted:
                break

        email_sent = False
        if config.runtime.send_email:
            try:
                email_sent = send_result_email(config.email, output_path)
                logger.info("Email sent=%s", email_sent)
            except Exception:
                logger.exception("Email sending failed")
        else:
            logger.info("Email sending is disabled by Runtime.send_email")
        logger.info("Finished. success=%s error=%s skipped=%s output=%s",
                    success_count, error_count, skipped_count, output_path)
        return RunResult(output_path, log_path, success_count, error_count, skipped_count,
                         email_sent, stopped, halted, halt_reason)
    finally:
        if sap is not None:
            try:
                sap.close()
            except Exception as exc:
                logger.warning("Could not close SAP connection: %s", exc)
        close_logger(logger)
