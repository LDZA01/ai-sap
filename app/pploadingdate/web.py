from __future__ import annotations

import asyncio
from datetime import datetime
import logging
from pathlib import Path
import re
from uuid import uuid4

from fastapi import HTTPException, Request

from app.miro.web import require_miro_origin
from app.miro.web import result_origin
from app.miro.delivery import protect_webhook, validate_webhook
from app.miro.profiles import read_password as read_sap_password, validate_profile
from app.pploadingdate.credentials import clear_password, has_password, save_password
from app.pploadingdate.files import fingerprint, scan_source_files
from app.pploadingdate.schedule import BANGKOK, public_schedules, schedule_settings
from app.pploadingdate.settings import validate_settings


ID = re.compile(r"[a-f0-9]{32}")


def _public_sap_profiles(store):
    profiles = []
    for profile in store.miro_profiles():
        ready = False
        if profile.get("credential_mode") == "windows_credential_manager":
            try:
                validate_profile(profile)
                password = read_sap_password(profile)
                password = ""
                ready = True
            except Exception:
                pass
        profiles.append({
            "id": profile["id"],
            "revision": profile["revision"],
            "display_name": profile.get("display_name", "SAP Profile"),
            "environment": profile.get("environment", ""),
            "client": profile.get("client", ""),
            "ready": ready,
        })
    return profiles


def _usable_sap_profile(store, profile_id):
    profile = store.miro_profile(profile_id) if profile_id else None
    if profile is None:
        raise ValueError("เลือก SAP Profile ที่บันทึกไว้ใน MIRO Config")
    if profile.get("credential_mode") != "windows_credential_manager":
        raise ValueError("SAP Profile ต้องใช้รหัสผ่านจาก Windows Credential Manager")
    validate_profile(profile)
    password = read_sap_password(profile)
    password = ""
    return profile


def enqueue_source_files(queue, settings, web_origin, public_task=None):
    """Add stable source workbooks to the shared FIFO queue, oldest first."""
    settings = validate_settings(settings)
    settings["result_web_origin"] = web_origin
    profile = _usable_sap_profile(queue.store, settings["sap_profile_id"])
    settings["sap_profile_revision"] = profile["revision"]
    if not settings["webapp_username"] or not has_password(settings["webapp_username"]):
        raise ValueError("กรุณาบันทึก Webapp Username และรหัสผ่านใน PPLoadingDate Config ก่อนเริ่มงาน")

    found = scan_source_files(settings["source_folder"])
    if not found:
        raise ValueError("ไม่พบไฟล์ .xlsx ใน Source Folder")
    enqueued, already_queued, errors, task_ids = [], [], [], []
    for item in found:
        path = Path(item["path"])
        try:
            initial_size, initial_mtime = item["size"], item["mtime_ns"]
            version = fingerprint(path)
            current = path.stat()
            if (version["size"] != initial_size or version["mtime_ns"] != initial_mtime
                    or current.st_size != initial_size or current.st_mtime_ns != initial_mtime):
                errors.append({"filename": item["filename"], "message": "ไฟล์กำลังเปลี่ยนหรือซิงก์อยู่"})
                continue
            source = {**item, **version}
            task_id = uuid4().hex
            directory = queue.task_dir(task_id)
            directory.mkdir(parents=True, exist_ok=False)
            try:
                task, created = queue.enqueue_pploadingdate(task_id, source, settings)
            except Exception:
                if directory.exists() and not any(directory.iterdir()):
                    directory.rmdir()
                raise
            task_ids.append(task["id"])
            item_result = public_task(task, queue.store) if public_task else task
            if created:
                enqueued.append(item_result)
            else:
                if directory.exists() and not any(directory.iterdir()):
                    directory.rmdir()
                already_queued.append({"filename": item["filename"], "task": item_result})
        except Exception as exc:
            errors.append({"filename": item["filename"], "message": str(exc)[:300]})
    if not enqueued and not already_queued and errors:
        raise ValueError("ไม่มีไฟล์ที่พร้อมเข้าคิว: " + "; ".join(
            f"{item['filename']}: {item['message']}" for item in errors[:4]))
    return {"tasks": enqueued, "already_queued": already_queued, "errors": errors,
            "files_found": len(found), "task_ids": task_ids}


def _public_settings(settings, profiles):
    return {
        "source_folder": settings["source_folder"],
        "success_folder": settings["success_folder"],
        "webapp_url": settings["webapp_url"],
        "webapp_username": settings["webapp_username"],
        "sap_profile_id": settings["sap_profile_id"],
        "sap_profiles": profiles,
        "has_password": has_password(settings["webapp_username"]),
        "teams_configured": bool(settings.get("protected_webhook")),
    }


def register_pploadingdate_routes(application, queue, public_task):
    @application.get("/api/pploadingdate/config")
    async def get_pploadingdate_config():
        settings = await asyncio.to_thread(queue.store.pploadingdate_settings)
        if settings is None:
            raise HTTPException(503, "PPLoadingDate Config ยังไม่พร้อม")
        profiles = await asyncio.to_thread(_public_sap_profiles, queue.store)
        return _public_settings(settings, profiles)

    @application.put("/api/pploadingdate/config")
    async def put_pploadingdate_config(request: Request):
        require_miro_origin(request)
        try:
            value = await request.json()
            settings = validate_settings(value)
            if settings["sap_profile_id"]:
                await asyncio.to_thread(_usable_sap_profile, queue.store, settings["sap_profile_id"])
            webhook = value.get("webhook_url", "")
            clear_webhook = value.get("clear_webhook", False)
            if not isinstance(webhook, str) or type(clear_webhook) is not bool or (clear_webhook and webhook.strip()):
                raise ValueError("ระบุ Teams Webhook หรือล้างค่าเดิมอย่างใดอย่างหนึ่ง")
            protected_webhook = protect_webhook(validate_webhook(webhook.strip())) if webhook.strip() else None
            current_settings = await asyncio.to_thread(queue.store.pploadingdate_settings)
            has_webhook_after_save = bool(protected_webhook or (
                current_settings and current_settings.get("protected_webhook") and not clear_webhook
            ))
            web_origin = result_origin(request) if has_webhook_after_save else None
            password = value.get("password", "")
            clear_saved_password = value.get("clear_password") is True
            if not isinstance(password, str):
                raise ValueError("Webapp Password ไม่ถูกต้อง")
            if password and clear_saved_password:
                raise ValueError("เลือกระหว่างบันทึกรหัสผ่านใหม่หรือล้างรหัสผ่านเดิม")
            if password:
                save_password(settings["webapp_username"], password)
            elif clear_saved_password:
                clear_password()
            saved = await asyncio.to_thread(queue.store.save_pploadingdate_settings, settings,
                                            webhook=protected_webhook, clear_webhook=clear_webhook)
            if saved.get("protected_webhook"):
                await asyncio.to_thread(queue.prepare_pploadingdate_result_deliveries, web_origin)
            queue.changed()
            profiles = await asyncio.to_thread(_public_sap_profiles, queue.store)
            return _public_settings(saved, profiles)
        except ValueError as exc:
            raise HTTPException(422, str(exc)) from exc
        except Exception as exc:
            logging.getLogger(__name__).warning("PPLoadingDate Config save failed (%s)", type(exc).__name__)
            raise HTTPException(422, "บันทึก PPLoadingDate Config ไม่สำเร็จ") from None

    @application.get("/api/pploadingdate/files")
    async def pploadingdate_files():
        settings = await asyncio.to_thread(queue.store.pploadingdate_settings)
        if settings is None:
            raise HTTPException(503, "PPLoadingDate Config ยังไม่พร้อม")
        try:
            files = await asyncio.to_thread(scan_source_files, settings["source_folder"])
        except (OSError, ValueError) as exc:
            raise HTTPException(422, str(exc)) from exc
        return {"files": [{key: item[key] for key in ("filename", "size", "modified_at")} for item in files]}

    @application.post("/api/tasks/pploadingdate/import", status_code=201)
    async def enqueue_pploadingdate_import(request: Request):
        require_miro_origin(request)
        settings = await asyncio.to_thread(queue.store.pploadingdate_settings)
        if settings is None:
            raise HTTPException(503, "PPLoadingDate Config ยังไม่พร้อม")
        try:
            result = await asyncio.to_thread(enqueue_source_files, queue, settings, result_origin(request), public_task)
            return result
        except (OSError, ValueError) as exc:
            raise HTTPException(422, str(exc)) from exc

    @application.get("/api/pploadingdate/schedules")
    async def pploadingdate_schedules():
        return await asyncio.to_thread(public_schedules, queue.store)

    @application.put("/api/pploadingdate/schedules")
    async def save_pploadingdate_schedule(request: Request):
        require_miro_origin(request)
        try:
            value = await request.json()
            if not isinstance(value, dict):
                raise ValueError("ข้อมูล PPLoadingDate Job ไม่ถูกต้อง")
            schedule_id = value.get("id") or uuid4().hex
            if not isinstance(schedule_id, str) or not ID.fullmatch(schedule_id):
                raise ValueError("รหัส PPLoadingDate Job ไม่ถูกต้อง")
            current = await asyncio.to_thread(queue.store.pploadingdate_settings)
            if current is None:
                raise ValueError("บันทึก PPLoadingDate Config ก่อนตั้ง Job")
            current = validate_settings(current)
            if not current["webapp_username"] or not has_password(current["webapp_username"]):
                raise ValueError("บันทึก Webapp Username และรหัสผ่านใน PPLoadingDate Config ก่อนเปิด Job")
            profile = await asyncio.to_thread(_usable_sap_profile, queue.store, value.get("profile_id"))
            settings, enabled = schedule_settings(value, profile, result_origin(request))
            await asyncio.to_thread(queue.store.save_pploadingdate_schedule,
                                    schedule_id, settings, enabled, datetime.now(BANGKOK).timestamp())
            queue.changed()
            return {**await asyncio.to_thread(public_schedules, queue.store), "id": schedule_id}
        except (ValueError, OSError) as exc:
            raise HTTPException(422, str(exc)) from None

    @application.post("/api/pploadingdate/schedules/{schedule_id}/disable")
    async def disable_pploadingdate_schedule(schedule_id: str, request: Request):
        require_miro_origin(request)
        if (not ID.fullmatch(schedule_id)
                or not await asyncio.to_thread(queue.store.disable_pploadingdate_schedule, schedule_id)):
            raise HTTPException(404, "ไม่พบ PPLoadingDate Job ที่เปิดอยู่")
        queue.changed()
        return await asyncio.to_thread(public_schedules, queue.store)

    @application.post("/api/pploadingdate/tasks/{task_id}/teams")
    async def retry_pploadingdate_teams(task_id: str, request: Request):
        require_miro_origin(request)
        if not ID.fullmatch(task_id) or not await asyncio.to_thread(queue.retry_pploadingdate_delivery, task_id):
            raise HTTPException(409, "ยังส่งผลรอบนี้ซ้ำไม่ได้ กรุณาตรวจสถานะและ Teams Config")
        return {"ok": True}
