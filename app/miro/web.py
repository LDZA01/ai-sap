"""MIRO controls on the SAP queue's web application."""

import asyncio
from ipaddress import ip_address
import os
from uuid import uuid4
import re

from fastapi import HTTPException, Request

from app.miro.delivery import protect_webhook, validate_webhook, validate_web_origin
from app.miro.profiles import save_password, validate_profile
from app.miro.workbook import validate_folders, workbook_problem


ID = re.compile(r'[a-f0-9]{32}')


def is_miro_operator(request):
    if not request.client or request.url.hostname not in ('127.0.0.1', 'localhost', '::1'):
        return False
    try:
        return ip_address(request.client.host).is_loopback
    except ValueError:
        return False


def require_miro_operator(request):
    if not is_miro_operator(request):
        raise HTTPException(403, 'เปิด SAP Task Console บนเครื่อง Windows ที่รัน Worker เพื่อจัดการ MIRO')
    if request.method in ('POST', 'PUT', 'DELETE'):
        expected = f'{request.url.scheme}://{request.url.netloc}'
        if request.headers.get('origin') != expected:
            raise HTTPException(403, 'กรุณาส่งคำขอจากหน้า SAP Task Console เดียวกัน')


def result_origin(request):
    configured = os.environ.get('SAP_CONSOLE_PUBLIC_ORIGIN')
    if configured:
        return validate_web_origin(configured)
    port = request.url.port or (443 if request.url.scheme == 'https' else 80)
    if request.url.scheme == 'https':
        return validate_web_origin(f'https://{request.url.netloc}')
    return validate_web_origin(f'http://127.0.0.1:{port}')


async def miro_form(request):
    require_miro_operator(request)
    try:
        body = await request.body()
        if len(body) > 16384:
            raise ValueError
        value = await request.json()
        if not isinstance(value, dict):
            raise ValueError
        return value
    except ValueError:
        raise HTTPException(422, 'ข้อมูล MIRO ไม่ถูกต้อง') from None


def public_settings(store):
    saved = store.miro_settings() or {}
    return {'source_folder': saved.get('source_folder', ''), 'destination_folder': saved.get('destination_folder', ''),
            'teams_configured': bool(saved.get('protected_webhook'))}


def register_miro_routes(application, queue, public_task):
    store = queue.store

    @application.get('/api/miro/config')
    async def settings(request: Request):
        require_miro_operator(request)
        return {'settings': await asyncio.to_thread(public_settings, store),
                'profiles': await asyncio.to_thread(store.miro_profiles)}

    @application.put('/api/miro/config')
    async def save_settings(request: Request):
        value = await miro_form(request)

        def save():
            if not {'source_folder', 'destination_folder'} <= value.keys():
                raise ValueError('ระบุ Source Folder และ Destination Folder')
            source, destination = validate_folders(value)
            webhook = value.get('webhook_url', '')
            clear = value.get('clear_webhook', False)
            if not isinstance(webhook, str) or type(clear) is not bool or (clear and webhook):
                raise ValueError('ระบุ Teams Webhook หรือล้างค่าเดิมอย่างใดอย่างหนึ่ง')
            secret = protect_webhook(validate_webhook(webhook.strip())) if webhook.strip() else None
            store.save_miro_settings(str(source), str(destination), webhook=secret, clear_webhook=clear)
            return public_settings(store)

        try:
            return await asyncio.to_thread(save)
        except (ValueError, OSError) as exc:
            raise HTTPException(422, str(exc)) from None

    @application.put('/api/miro/profile')
    async def save_profile(request: Request):
        value = await miro_form(request)

        def save():
            profile_id = value.get('id') or uuid4().hex
            if not isinstance(profile_id, str) or not ID.fullmatch(profile_id):
                raise ValueError('SAP Profile ไม่ถูกต้อง')
            profile = validate_profile(value)
            before = store.miro_profile(profile_id)
            if profile['credential_mode'] == 'windows_credential_manager':
                password = value.get('password', '')
                if password:
                    save_password({**profile, 'id': profile_id}, password)
                elif (before is None or any(before[field] != profile[field]
                        for field in ('credential_mode', 'username', 'environment'))):
                    raise ValueError('กรอกรหัสผ่าน SAP เพื่อบันทึกใน Windows Credential Manager')
            return store.save_miro_profile(profile_id, profile)

        try:
            return await asyncio.to_thread(save)
        except (ValueError, OSError) as exc:
            raise HTTPException(422, str(exc)) from None

    @application.post('/api/tasks/miro', status_code=201)
    async def enqueue_miro(request: Request):
        from app.miro.job import prepare_miro_intent

        value = await miro_form(request)
        profile_id, request_key = value.get('profile_id'), value.get('request_key')
        mode, row_limit = value.get('mode'), value.get('row_limit')
        if (not isinstance(profile_id, str) or not ID.fullmatch(profile_id)
                or not isinstance(request_key, str) or not ID.fullmatch(request_key)
                or mode not in ('miro_simulate', 'miro_post') or type(row_limit) is not int
                or not 1 <= row_limit <= 1048575 or (mode == 'miro_post' and value.get('post_confirmed') is not True)):
            raise HTTPException(422, 'เลือก SAP Profile โหมด และจำนวนใบ พร้อมยืนยันก่อน Post')
        options = {'profile_id': profile_id, 'mode': mode, 'row_limit': row_limit}

        def submit():
            existing = store.miro_job(request_key=request_key)
            if existing is not None:
                if existing['intent']['options'] != options:
                    raise ValueError('รหัสคำขอนี้ถูกใช้กับการตั้งค่างานอื่นแล้ว')
                return store.get(existing['task_id'])
            intent, total = prepare_miro_intent(store, options, result_origin(request))
            return queue.enqueue_miro(uuid4().hex, request_key, intent, total)

        try:
            task = await asyncio.to_thread(submit)
            return {'task': public_task(task, store), 'job_id': task['id']}
        except (ValueError, OSError, RuntimeError) as exc:
            raise HTTPException(422, workbook_problem(exc) or 'ตรวจการตั้งค่า URL ของ SAP Task Console') from None

    @application.post('/api/miro/tasks/{task_id}/teams')
    async def retry_teams(task_id: str, request: Request):
        require_miro_operator(request)
        if not ID.fullmatch(task_id) or not await asyncio.to_thread(queue.retry_miro_delivery, task_id):
            raise HTTPException(409, 'ยังส่งผลรอบนี้ซ้ำไม่ได้ กรุณาตรวจสถานะและ Teams Config')
        return {'ok': True}
