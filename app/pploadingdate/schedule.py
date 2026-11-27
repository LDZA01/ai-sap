"""Recurring PP Loading Date jobs using the shared SAP task queue."""

from datetime import datetime, time, timedelta, timezone
import logging
import re

from app.miro.schedule import profile_target
from app.pploadingdate.settings import validate_settings


BANGKOK = timezone(timedelta(hours=7), "Asia/Bangkok")
INPUT_GRACE = timedelta(minutes=15)
LOG = logging.getLogger(__name__)


def schedule_settings(value, profile, origin):
    name, at, days, enabled = (value.get(key) for key in ("name", "time", "days", "enabled"))
    if not isinstance(name, str) or not 1 <= len(name.strip()) <= 80 or any(ord(char) < 32 for char in name):
        raise ValueError("ระบุชื่อ PPLoadingDate Job ไม่เกิน 80 ตัวอักษร")
    if not isinstance(at, str) or not re.fullmatch(r"(?:[01][0-9]|2[0-3]):[0-5][0-9]", at):
        raise ValueError("ระบุเวลา Job ในรูปแบบ HH:MM")
    if (not isinstance(days, list) or not days or len(days) > 7
            or any(type(day) is not int or not 0 <= day <= 6 for day in days)):
        raise ValueError("เลือกอย่างน้อยหนึ่งวันสำหรับ PPLoadingDate Job")
    if type(enabled) is not bool:
        raise ValueError("สถานะเปิดใช้งาน Job ไม่ถูกต้อง")
    if profile is None or profile.get("credential_mode") != "windows_credential_manager":
        raise ValueError("PPLoadingDate Job ต้องใช้ SAP Profile ที่บันทึกรหัสผ่านใน Windows Credential Manager")
    return {"name": name.strip(), "time": at, "days": sorted(set(days)),
            "profile_id": profile["id"], "profile_target": profile_target(profile),
            "web_origin": origin}, enabled


def schedule_slot(settings, now, *, upcoming=False):
    now = now.astimezone(BANGKOK)
    hour, minute = map(int, settings["time"].split(":"))
    direction = 1 if upcoming else -1
    for offset in range(8):
        day = now.date() + timedelta(days=direction * offset)
        if day.weekday() in settings["days"]:
            slot = datetime.combine(day, time(hour, minute), BANGKOK)
            if (upcoming and slot > now) or (not upcoming and slot <= now):
                return slot
    raise ValueError("PPLoadingDate Job has no scheduled days")


def public_schedules(store):
    now = datetime.now(BANGKOK)
    profiles = {profile["id"]: profile["display_name"] for profile in store.miro_profiles()}
    jobs = []
    for schedule in store.pploadingdate_schedules():
        settings = schedule["settings"]
        task = store.get(schedule["last_task_id"]) if schedule["last_task_id"] else None
        jobs.append({"id": schedule["id"], "name": settings["name"], "time": settings["time"],
                     "days": settings["days"], "enabled": bool(schedule["enabled"]),
                     "profile_name": profiles.get(settings["profile_id"]),
                     "next_at": schedule_slot(settings, now, upcoming=True).timestamp()
                     if schedule["enabled"] else None,
                     "last_slot": schedule["last_slot"], "last_status": schedule["last_status"],
                     "last_detail": schedule["last_detail"], "last_task_seq": task["seq"] if task else None})
    return {"jobs": jobs}


def dispatch_due_schedules(store, queue, notify, stop, *, now=None):
    from app.pploadingdate.web import _usable_sap_profile, enqueue_source_files

    now = datetime.now(BANGKOK) if now is None else now.astimezone(BANGKOK)
    for schedule in store.pploadingdate_schedules(enabled_only=True):
        if stop.is_set():
            return
        job = schedule["settings"]
        due = schedule_slot(job, now)
        slot = due.timestamp()
        last_slot = schedule["last_slot"]
        if slot < schedule["armed_at"] or (last_slot is not None and
                (slot < last_slot or (slot == last_slot and schedule["last_status"] != "waiting"))):
            continue
        if now >= due + INPUT_GRACE:
            detail = schedule["last_detail"] if last_slot == slot else "เลยเวลาที่กำหนดสำหรับเพิ่มเข้าคิว"
            if store.record_pploadingdate_schedule_slot(schedule, slot, "missed", detail):
                notify(False)
            continue

        try:
            settings = store.pploadingdate_settings()
            if settings is None:
                raise ValueError("ยังไม่ได้บันทึก PPLoadingDate Config")
            settings = validate_settings(settings)
            profile = _usable_sap_profile(store, job.get("profile_id"))
            if profile_target(profile) != job["profile_target"]:
                raise ValueError("SAP Profile เปลี่ยน · บันทึก PPLoadingDate Job อีกครั้ง")
            settings["sap_profile_id"] = job["profile_id"]
            result = enqueue_source_files(queue, settings, job["web_origin"])
            task_id = result["task_ids"][0] if result["task_ids"] else None
            new_count = len(result["tasks"])
            detail = None
            if result["errors"]:
                detail = "เพิ่มบางไฟล์เข้าคิวแล้ว · " + "; ".join(
                    f"{item['filename']}: {item['message']}" for item in result["errors"][:3])
            elif new_count == 0:
                detail = "ไม่มีไฟล์ใหม่ · ไฟล์ใน Source เคยเข้าคิวแล้ว"
            elif new_count > 1:
                detail = f"เพิ่ม {new_count} ไฟล์เข้าคิวตาม Date modified · เก่าสุดก่อน"
        except (OSError, RuntimeError, ValueError) as exc:
            detail = str(exc)[:512]
            if not stop.is_set() and (last_slot != slot or schedule["last_detail"] != detail):
                if store.record_pploadingdate_schedule_slot(schedule, slot, "waiting", detail):
                    notify(False)
        else:
            if not stop.is_set() and store.record_pploadingdate_schedule_slot(
                    schedule, slot, "queued", detail, task_id=task_id):
                notify(bool(new_count))


def run_schedule_loop(store, queue, notify, stop):
    while not stop.is_set():
        try:
            dispatch_due_schedules(store, queue, notify, stop)
        except Exception as exc:
            LOG.error("PPLoadingDate scheduler could not check for due jobs (%s)", type(exc).__name__)
        stop.wait(10)
