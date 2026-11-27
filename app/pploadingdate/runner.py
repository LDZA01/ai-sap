from __future__ import annotations

import logging
import shutil
import zipfile
from pathlib import Path

from app.models import RunResult
from app.pploadingdate.credentials import read_password
from app.pploadingdate.files import fingerprint
from app.pploadingdate.sap_check import MAX_ZPP_INPUT_PATH_LENGTH, run_sap_check
from app.pploadingdate.webapp import WebappStopped, import_and_download, upload_processed_workbook
from app.miro.profiles import read_password as read_sap_password, validate_profile


def _append_log(path, message):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as stream:
        stream.write(message.rstrip() + "\n")


def _short_zpp_input_path(task_id):
    token = "".join(character for character in str(task_id)
                    if character.isascii() and character.isalnum())[:8]
    if not token:
        token = "task"
    project_root = Path(__file__).resolve().parents[2]
    path = project_root / "data" / "temp" / f"PP{token}" / "PPLOAD.xlsx"
    if len(str(path)) > MAX_ZPP_INPUT_PATH_LENGTH:
        raise ValueError(
            f"Path สำหรับ ZPPPN002 ยาว {len(str(path))} ตัวอักษร "
            f"(กำหนดไม่เกิน {MAX_ZPP_INPUT_PATH_LENGTH}); ย้าย Project ไป Folder ที่ Path สั้นลง"
        )
    return path


def _matching_source(job):
    source = Path(job["source_path"]).resolve(strict=True)
    folder = Path(job["source_folder"]).resolve(strict=True)
    if source.parent != folder or source.suffix.casefold() != ".xlsx" or not source.is_file():
        raise ValueError("ไฟล์ต้นทางไม่อยู่ใน Source Folder ที่บันทึกไว้")
    current = fingerprint(source)
    if current["size"] != job["source_size"] or current["sha256"] != job["source_sha256"]:
        raise ValueError("ไฟล์ต้นทางเปลี่ยนหลังเพิ่มเข้าคิว กรุณาตรวจไฟล์ก่อนเริ่มใหม่")
    return source


def _move_source_to_success(source, job):
    source = Path(source).resolve(strict=True)
    success_folder = Path(job["success_folder"]).expanduser().resolve(strict=False)
    source_folder = Path(job["source_folder"]).resolve(strict=True)
    if source.parent != source_folder:
        raise ValueError("ไฟล์ต้นทางไม่ได้อยู่ใน Source Folder ที่บันทึกไว้")
    success_folder.mkdir(parents=True, exist_ok=True)
    destination = success_folder / source.name
    if destination.exists():
        raise ValueError(f"ไฟล์ชื่อเดียวกันมีอยู่ใน Success Folder แล้ว: {destination.name}")
    before = fingerprint(source)
    if before["size"] != job["source_size"] or before["sha256"] != job["source_sha256"]:
        raise ValueError("ไฟล์ต้นทางเปลี่ยนก่อนย้ายเข้า Success Folder")
    # Path.rename is an atomic same-volume move on the configured OneDrive folders;
    # on Windows it fails if a same-named destination appeared meanwhile.
    source.rename(destination)
    moved = fingerprint(destination)
    if moved["size"] != job["source_size"] or moved["sha256"] != job["source_sha256"]:
        raise ValueError("ยืนยันไฟล์หลังย้ายเข้า Success Folder ไม่ตรงกับต้นฉบับ")
    return destination


def run_import_job(store, task, directory, stop_event, progress):
    outputs = directory / "outputs"
    logs = directory / "logs"
    downloads = directory / "webapp-downloads"
    inputs = directory / "inputs"
    snapshot_path = inputs / "source.xlsx"
    raw_output_path = outputs / "webapp_workbook.xlsx"
    output_path = outputs / "pploadingdate_result.xlsx"
    zpp_dir = outputs / "zpppn002"
    webapp_upload_dir = outputs / "webapp-upload"
    log_path = logs / "pploadingdate.log"
    outputs.mkdir(parents=True, exist_ok=True)
    logs.mkdir(parents=True, exist_ok=True)
    log_path.write_text("PPLoadingDate Webapp Import/Download + SAP Save + ZPPPN002 + BI upload\n", encoding="utf-8")
    success_count = 0
    error_count = 0
    skipped_count = 0

    if stop_event.is_set():
        return RunResult(output_path, log_path, 0, 0, 0, False, stopped=True)

    try:
        job = store.pploadingdate_job(task["id"])
        if not job:
            raise ValueError("ไม่พบข้อมูลไฟล์หรือ Config ของ PPLoadingDate")
        source = _matching_source(job)
        profile = store.miro_profile(job["sap_profile_id"])
        if profile is None or profile["revision"] != job["sap_profile_revision"]:
            raise ValueError("SAP Profile เปลี่ยนหลังเพิ่มงานเข้าคิว กรุณาตรวจ Config แล้วเพิ่มงานใหม่")
        if profile.get("credential_mode") != "windows_credential_manager":
            raise ValueError("SAP Profile ต้องใช้รหัสผ่านจาก Windows Credential Manager")
        validate_profile(profile)
        sap_password = read_sap_password(profile)
        sap_password = ""
        credentials_user = job["webapp_username"]
        password = read_password(credentials_user)
        webapp_settings = {"webapp_url": job["webapp_url"], "webapp_username": credentials_user}
        _append_log(log_path, f"Source: {source.name}")
        inputs.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, snapshot_path)
        snapshot = fingerprint(snapshot_path)
        if snapshot["size"] != job["source_size"] or snapshot["sha256"] != job["source_sha256"]:
            raise ValueError("สำเนาสำรองไม่ตรงกับไฟล์ต้นทาง จึงไม่เริ่ม Import")
        _append_log(log_path, "สำรองไฟล์ต้นทางในโฟลเดอร์งานแล้ว และกำลังเริ่ม Webapp")
        progress({"type": "start", "total": 1})
        progress({"type": "status", "message": "กำลังเตรียมไฟล์จาก Source"})
        import_result = import_and_download(
            snapshot_path, downloads, webapp_settings, password, stop_event, progress,
            plan_filename=source.name,
        )
        downloaded = import_result.downloaded_path
        selected_plan = import_result.selected_plan
        shutil.copy2(downloaded, raw_output_path)
        if stop_event.is_set():
            return RunResult(raw_output_path, log_path, 0, 0, 0, False, stopped=True)

        current = fingerprint(source)
        if current["size"] != job["source_size"] or current["sha256"] != job["source_sha256"]:
            raise ValueError("ไฟล์ต้นทางเปลี่ยนระหว่าง Import; ไฟล์ Webapp เก็บไว้สำหรับตรวจสอบ")
        if raw_output_path.stat().st_size <= 0 or not zipfile.is_zipfile(raw_output_path):
            raise ValueError("ไฟล์ที่ดาวน์โหลดจาก Webapp ไม่ใช่ Excel .xlsx ที่สมบูรณ์")

        shutil.copy2(raw_output_path, output_path)
        _append_log(log_path, f"ดาวน์โหลดไฟล์ทำงานสำเร็จ: {raw_output_path.name}")
        plan_filename = f"{selected_plan}.xlsx"
        if any(char in plan_filename for char in '<>:/\\|?*'):
            raise ValueError("ชื่อแผน Webapp ใช้ตั้งชื่อไฟล์ส่งกลับไม่ได้")
        zpp_path = zpp_dir / "PPLOAD.xlsx"
        zpp_sap_input_path = _short_zpp_input_path(task["id"])
        webapp_upload_path = webapp_upload_dir / plan_filename
        progress({"type": "status", "message": "ดาวน์โหลดไฟล์แล้ว · กำลังทำ CO02 และ Save ใน SAP"})
        success_count, error_count, skipped_count, stopped, halted, halt_reason = run_sap_check(
            store, job, output_path, zpp_path, zpp_sap_input_path,
            webapp_upload_path, stop_event, progress, log_path
        )
        if halted:
            _append_log(log_path, f"SAP check หยุดเพื่อให้ตรวจสอบ: {halt_reason}")
            return RunResult(output_path, log_path, success_count, error_count, skipped_count, False,
                             halted=True, halt_reason=halt_reason)
        if stopped:
            _append_log(log_path, "หยุดตามคำขอ; ไม่มีการส่งผลกลับ Webapp หรือย้ายไฟล์ต้นทาง")
            return RunResult(output_path, log_path, success_count, error_count, skipped_count, False, stopped=True)
        if stop_event.is_set():
            return RunResult(output_path, log_path, success_count, error_count, skipped_count, False, stopped=True)

        zpp_status = "ZPPPN002 เสร็จแล้ว" if success_count else "ไม่มีแถวผ่าน จึงข้าม ZPPPN002"
        progress({"type": "status", "message": f"SAP CO02 และ {zpp_status} · กำลังส่ง {plan_filename} กลับ Webapp"})
        upload_processed_workbook(webapp_upload_path, selected_plan, webapp_settings, password,
                                  stop_event, progress)
        password = ""
        current = fingerprint(source)
        if current["size"] != job["source_size"] or current["sha256"] != job["source_sha256"]:
            raise ValueError("ไฟล์ต้นทางเปลี่ยนระหว่างทำงานหลัง Import กลับ Webapp; จะเก็บ Source ไว้")
        moved_to = _move_source_to_success(source, job)
        _append_log(log_path, f"ส่งไฟล์ผลกลับ Webapp สำเร็จ · ย้าย Source ไป Success Folder: {moved_to}")
        progress({"type": "status", "message": "ส่งผลกลับ Webapp และย้ายไฟล์ Source เข้า Success แล้ว"})
        _append_log(log_path, f"จบงาน · ผ่าน {success_count} · Error {error_count} · Skip {skipped_count}")
        return RunResult(output_path, log_path, success_count, error_count, skipped_count, False)
    except WebappStopped as exc:
        _append_log(log_path, str(exc))
        artifact = output_path if output_path.is_file() else raw_output_path
        return RunResult(artifact, log_path, success_count, error_count, skipped_count,
                         False, stopped=True)
    except Exception as exc:
        message = str(exc)[:1800] or "PPLoadingDate Webapp Import/Download ไม่สำเร็จ"
        _append_log(log_path, f"ERROR: {message}")
        logging.getLogger(__name__).warning("PPLoadingDate Webapp stage failed for task %s (%s)",
                                            task["id"], type(exc).__name__)
        artifact = output_path if output_path.is_file() else raw_output_path
        return RunResult(artifact, log_path, success_count, error_count + 1, skipped_count,
                         False, halted=True, halt_reason=message)
    finally:
        password = ""

