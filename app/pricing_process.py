from __future__ import annotations

from pathlib import Path
from threading import Event

from app.characteristic_process import _is_fatal_sap_error, _notify, read_logon_config
from app.models import RunResult
from app.pricing_reader import PricingStatusWriter, load_pricing, PRICING_FORMAT, ZPD6_FORMAT
from app.runner import close_logger, setup_logger
from app.sap_gui import SapGuiClient
from app.vk11_pricing_runner import PricingBatchStopped, PricingSaveUnconfirmedError, Vk11PricingRunner


def run_pricing_process(config_path: Path, source_path: Path, base_dir: Path,
                        stop_event: Event | None = None, row_limit: int | None = None,
                        progress_callback=None, artifact_dir: Path | None = None,
                        format_name: str = PRICING_FORMAT) -> RunResult:
    config = read_logon_config(config_path)
    items = load_pricing(source_path, limit=row_limit, format_name=format_name)
    if not items:
        raise ValueError(f"{format_name.upper()}: no data rows found")
    directory = artifact_dir or base_dir
    log_dir = directory / "logs"
    output_dir = directory / "outputs"
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{format_name}_result.xlsx"
    logger, log_path = setup_logger(log_dir)
    writer = sap = None
    success = error = skipped = 0
    stopped = halted = False
    reason = ""
    try:
        writer = PricingStatusWriter(source_path, output_path, format_name=format_name)
        writer.save()
        _notify(progress_callback, {"type": "start", "total": len(items), "format": format_name})

        def identifier(item):
            return item.reference if format_name == ZPD6_FORMAT else item.material

        def publish(item, status):
            logger.info("VK11 row=%s identifier=%s result=%s", item.row_number, identifier(item), status)
            _notify(progress_callback, {"type": "progress", "row": item.row_number,
                "material": identifier(item), "status": status, "success": success, "error": error, "skipped": skipped})

        pending = []
        for item in items:
            if stop_event is not None and stop_event.is_set():
                stopped = True
                break
            if item.requires_review():
                error += 1
                item.upload_status = "Review Required"
                item.upload_message = "ตรวจผล SAP ก่อนล้าง Upload Status เพื่อรันใหม่: ผลเดิมไม่ชัดเจน หรือข้อมูล Success ถูกแก้"
                writer.set_item_status(item)
                writer.save()
                publish(item, "Review Required - " + item.upload_message)
            elif config.runtime.skip_success_rows and item.already_saved():
                skipped += 1
                publish(item, "Skipped - Already Success")
            else:
                pending.append(item)

        if pending and not stopped:
            runner = None
            outcome, detail = "", ""
            row_errors = set()

            def reject_material(item, message):
                nonlocal error
                if item.row_number in row_errors:
                    return
                item.upload_status, item.upload_message, item.saved_fingerprint = "Error", message, ""
                writer.set_item_status(item)
                writer.save()
                row_errors.add(item.row_number)
                error += 1
                publish(item, "Error - " + message)

            def preparing(item, index, total):
                item.upload_status = "Processing"
                item.upload_message = "Preparing batch; not saved yet"
                item.saved_fingerprint = ""
                # Persist before writing this entry. No row is successful before final Save.
                writer.set_item_status(item)
                writer.save()
                _notify(progress_callback, {"type": "status", "message":
                    f"VK11 เตรียมรายการ {index}/{total} · {identifier(item)} · รอ Save รวมหลังกรอกครบ"})

            try:
                _notify(progress_callback, {"type": "status", "message": "กำลัง Login SAP สำหรับ VK11..."})
                sap = SapGuiClient(config.sap, logger)
                sap.connect()
                runner = Vk11PricingRunner(sap, logger, format_name=format_name)
                message = runner.update_items(pending, stop_event=stop_event, on_preparing=preparing,
                                              on_row_error=reject_material)
                if message is None and len(row_errors) != len(pending):
                    raise PricingSaveUnconfirmedError("VK11 returned without save confirmation")
                outcome, detail = "Success", message.message if message else ""
                if stop_event is not None and stop_event.is_set():
                    stopped = True
            except PricingBatchStopped as exc:
                stopped = True
                outcome, detail = "Not Saved", str(exc)
                try:
                    runner.reset_to_vk11()
                except Exception as reset_exc:
                    logger.exception("Could not discard VK11 entries after stop")
                    halted, reason = True, f"Reset VK11 ไม่สำเร็จ: {reset_exc}"
            except Exception as exc:
                uncertain = isinstance(exc, PricingSaveUnconfirmedError)
                outcome = "Review Required" if uncertain else "Error"
                detail = str(exc) if uncertain else "Batch not saved: " + str(exc)
                logger.exception("VK11 task failed; affected rows=%s", len(pending) - len(row_errors))
                if sap is not None and config.runtime.screenshot_on_error:
                    sap.screenshot(log_dir / "vk11_batch_error.bmp")
                if uncertain or _is_fatal_sap_error(exc) or runner is None:
                    halted, reason = True, f"VK11 ต้องตรวจสอบก่อนทำต่อ: {exc}"
                else:
                    try:
                        runner.reset_to_vk11()
                    except Exception as reset_exc:
                        logger.exception("Could not discard VK11 entries after batch error")
                        halted, reason = True, f"Reset VK11 ไม่สำเร็จ: {reset_exc}"

            affected = [item for item in pending if item.row_number not in row_errors]
            for item in affected:
                item.upload_status, item.upload_message = outcome, detail
                item.saved_fingerprint = item.fingerprint() if outcome == "Success" else ""
                writer.set_item_status(item)
            # Persist all outcomes together, then publish confirmed per-row results.
            writer.save()
            for item in affected:
                if outcome == "Success":
                    success += 1
                elif outcome == "Not Saved":
                    skipped += 1
                else:
                    error += 1
                publish(item, ("Skipped - " if outcome == "Not Saved" else "") + outcome + " - " + detail)
    finally:
        try:
            if writer is not None:
                writer.close()
        finally:
            try:
                if sap is not None:
                    sap.close()
            except Exception:
                logger.exception("Could not close VK11 SAP connection")
            finally:
                logger.info("Finished VK11 %s. success=%s error=%s skipped=%s", format_name.upper(), success, error, skipped)
                close_logger(logger)
    return RunResult(output_path, log_path, success, error, skipped, False, stopped, halted, reason)
