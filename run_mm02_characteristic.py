from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import load_characteristics, update_characteristic_errors
from app.mm02_characteristic_runner import Mm02CharacteristicRunner
from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig
from app.runner import setup_logger
from app.sap_gui import SapGuiClient


BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "Logon" / "config.xlsx"
EXCEL_PATH = BASE_DIR / "HPL" / "Migrate Characteristic.xlsx"
ROW_LIMIT = 5


def read_logon_config(path: Path) -> AppConfig:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    params = {
        str(row[0]).strip().upper(): "" if row[1] is None else str(row[1]).strip()
        for row in sheet.iter_rows(min_row=1, max_col=2, values_only=True)
        if row and row[0] is not None
    }

    sap = SapConfig(
        sap_logon_path=params.get("SAP_LOGON_PATH", ""),
        connection_name=params.get("CONNECTION_NAME", ""),
        client=params.get("CLIENT", ""),
        username=params.get("USER", ""),
        password=params.get("PASSWORD", ""),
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


def main() -> None:
    config = read_logon_config(CONFIG_PATH)
    log_dir = BASE_DIR / config.runtime.log_folder
    logger, log_path = setup_logger(log_dir)
    items = load_characteristics(EXCEL_PATH, limit=ROW_LIMIT)

    logger.info("Start MM02 characteristic update. rows=%s dry_run=%s", len(items), config.runtime.dry_run)
    sap = None
    runner = None

    if not config.runtime.dry_run:
        sap = SapGuiClient(config.sap, logger)
        sap.connect()
        runner = Mm02CharacteristicRunner(sap, log_dir, logger)

    success_count = 0
    error_count = 0
    skipped_count = 0

    for item in items:
        if config.runtime.skip_success_rows and item.error.strip().upper() == "SUCCESS":
            skipped_count += 1
            logger.info("Row %s skipped: already marked Success", item.row_number)
            continue

        try:
            item.error = "Processing"
            update_characteristic_errors(EXCEL_PATH, items)
            if config.runtime.dry_run:
                item.error = "Success"
                logger.info("Dry run row=%s material=%s value=%s", item.row_number, item.material, item.value)
            else:
                message = runner.update_item(item)
                if message.status in {"E", "A"}:
                    item.error = message.message or message.result or "SAP returned an error"
                    error_count += 1
                    logger.error("Row %s failed: %s", item.row_number, item.error)
                else:
                    item.error = "Success"
                    success_count += 1
                    logger.info("Row %s completed: %s", item.row_number, message.message)
        except Exception as exc:
            item.error = str(exc)
            error_count += 1
            logger.exception("Row %s failed", item.row_number)
            if _is_fatal_sap_error(exc):
                update_characteristic_errors(EXCEL_PATH, items)
                logger.error("Fatal SAP GUI error detected. Stopping MM02 batch at row %s.", item.row_number)
                break
            if config.runtime.screenshot_on_error and sap is not None:
                screenshot_path = log_dir / f"mm02_error_row_{item.row_number}_{datetime.now().strftime('%H%M%S')}.bmp"
                sap.screenshot(screenshot_path)
            if config.runtime.stop_on_error:
                update_characteristic_errors(EXCEL_PATH, items)
                break
        finally:
            update_characteristic_errors(EXCEL_PATH, items)

    logger.info(
        "Finished MM02 characteristic update. success=%s error=%s file=%s log=%s",
        success_count,
        error_count,
        EXCEL_PATH,
        log_path,
    )
    print(f"Finished. success={success_count} error={error_count} skipped={skipped_count}")
    print(f"Excel: {EXCEL_PATH}")
    print(f"Log: {log_path}")


def _is_fatal_sap_error(exc: Exception) -> bool:
    text = str(exc).lower()
    fatal_markers = [
        "rpc server is unavailable",
        "remote procedure call failed",
        "sap frontend server",
        "invalid argument",
        "sapfewdbg",
    ]
    return any(marker in text for marker in fatal_markers)


if __name__ == "__main__":
    main()
