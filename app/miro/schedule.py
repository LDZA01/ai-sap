"""Add recurring MIRO jobs to the existing queue at Bangkok local times."""

from datetime import datetime, time, timedelta, timezone
import logging
import re

from app.miro.workbook import workbook_problem


BANGKOK = timezone(timedelta(hours=7), 'Asia/Bangkok')
INPUT_GRACE = timedelta(minutes=15)
LOG = logging.getLogger(__name__)


def profile_target(profile):
    fields = ('environment', 'client', 'connection_name', 'username', 'sap_logon_path', 'credential_mode')
    return {key: profile[key] for key in fields}


def schedule_settings(value, options, profile, origin):
    name, at, days, enabled = (value.get(k) for k in ('name', 'time', 'days', 'enabled'))
    if not isinstance(name, str) or not 1 <= len(name.strip()) <= 80 or any(ord(char) < 32 for char in name):
        raise ValueError('ระบุชื่อ MIRO Job ไม่เกิน 80 ตัวอักษร')
    if not isinstance(at, str) or not re.fullmatch(r'(?:[01][0-9]|2[0-3]):[0-5][0-9]', at):
        raise ValueError('ระบุเวลา MIRO Job ในรูปแบบ HH:MM')
    if (not isinstance(days, list) or not days or len(days) > 7 or
            any(type(day) is not int or not 0 <= day <= 6 for day in days)):
        raise ValueError('เลือกอย่างน้อยหนึ่งวันสำหรับ MIRO Job')
    if type(enabled) is not bool:
        raise ValueError('สถานะเปิดใช้งาน MIRO Job ไม่ถูกต้อง')
    if profile is None or profile['credential_mode'] != 'windows_credential_manager':
        raise ValueError('MIRO Job ต้องใช้ SAP Profile ที่บันทึกรหัสผ่านใน Windows Credential Manager')
    if enabled and options['mode'] == 'miro_post' and value.get('post_confirmed') is not True:
        raise ValueError('ยืนยันก่อนเปิด MIRO Job ที่จะ Post เอกสารจริง')
    return {'name': name.strip(), 'time': at, 'days': sorted(set(days)), 'options': options,
            'profile_target': profile_target(profile), 'web_origin': origin}, enabled


def schedule_slot(settings, now, *, upcoming=False):
    now = now.astimezone(BANGKOK)
    hour, minute = map(int, settings['time'].split(':'))
    direction = 1 if upcoming else -1
    for offset in range(8):
        day = now.date() + timedelta(days=direction * offset)
        if day.weekday() in settings['days']:
            slot = datetime.combine(day, time(hour, minute), BANGKOK)
            if (upcoming and slot > now) or (not upcoming and slot <= now):
                return slot
    raise ValueError('MIRO Job has no scheduled days')


def dispatch_due_schedules(store, notify, stop, *, now=None):
    now = datetime.now(BANGKOK) if now is None else now.astimezone(BANGKOK)
    for schedule in store.miro_schedules(enabled_only=True):
        if stop.is_set():
            return
        settings = schedule['settings']
        due = schedule_slot(settings, now)
        slot = due.timestamp()
        last_slot = schedule['last_slot']
        if slot < schedule['armed_at'] or (last_slot is not None and
                (slot < last_slot or (slot == last_slot and schedule['last_status'] != 'waiting'))):
            continue
        if now >= due + INPUT_GRACE:
            detail = schedule['last_detail'] if last_slot == slot else 'เลยเวลาที่กำหนดสำหรับเพิ่มเข้าคิว'
            if store.record_miro_schedule_slot(schedule, slot, 'missed', detail):
                notify(False)
            continue

        try:
            from app.miro.job import prepare_miro_intent

            options = settings['options']
            profile = store.miro_profile(options['profile_id'])
            if profile is None or profile_target(profile) != settings['profile_target']:
                raise ValueError('SAP Profile เปลี่ยน · ตรวจและบันทึก MIRO Job อีกครั้ง')
            intent, total = prepare_miro_intent(store, options, settings['web_origin'])
            if intent['profile_revision'] != profile['revision']:
                raise ValueError('SAP Profile กำลังถูกอัปเดต')
            intent['schedule_name'] = settings['name']
        except (ValueError, OSError, RuntimeError) as exc:
            detail = workbook_problem(exc)[:512]
            if (not stop.is_set() and (last_slot != slot or schedule['last_detail'] != detail)
                    and store.record_miro_schedule_slot(schedule, slot, 'waiting', detail)):
                notify(False)
        else:
            if not stop.is_set() and store.record_miro_schedule_slot(schedule, slot, 'queued', intent=intent, total=total):
                notify(True)


def run_schedule_loop(store, notify, stop):
    while not stop.is_set():
        try:
            dispatch_due_schedules(store, notify, stop)
        except Exception as exc:
            LOG.error('MIRO scheduler could not check for due jobs (%s)', type(exc).__name__)
        stop.wait(10)
