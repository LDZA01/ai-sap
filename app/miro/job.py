"""Run and publish a MIRO job claimed by the shared SAP queue."""

from dataclasses import dataclass, replace
from hashlib import sha256
from io import BytesIO
import logging
import os
from typing import Callable
from zipfile import BadZipFile

from app.models import RunResult
from app.miro.posting import MiroPosting
from app.miro.profiles import sap_config, verify_target
from app.miro.runner import MiroRunner, require_miro_dev_simulation_batch
from app.miro.session import MiroSapClient, SapGuiLoginError, SapGuiMultipleLogonError
from app.miro.workbook import (LiveMiroBlocked, _read_configured_workbook, _safe_workbook, parse_workbook,
                               source_path, validate_folders, workbook_problem, write_miro_blocked)


LOG = logging.getLogger(__name__)


@dataclass(frozen=True)
class MiroResult(RunResult):
    message: str = ''
    digest: str = ''
    notify: bool = False
    remove_source: Callable[[], None] | None = None
    pause_queue: bool = True


class JobStopped(RuntimeError):
    pass


def prepare_miro_intent(store, options, origin):
    profile = store.miro_profile(options['profile_id'])
    if profile is None:
        raise ValueError('เลือก SAP Profile ที่บันทึกไว้ใน MIRO Config')
    require_miro_dev_simulation_batch((profile['environment'], profile['client']))
    saved = store.miro_settings()
    if saved is None:
        raise ValueError('บันทึก Source Folder และ Destination Folder ใน MIRO Config ก่อน')
    source, destination = validate_folders(saved)
    payload = _read_configured_workbook(source_path(source))
    invoices = MiroRunner.select_invoices(BytesIO(payload), limit=options['row_limit'], prepared=False)
    return {'options': options, 'profile_revision': profile['revision'], 'source_folder': str(source),
            'destination_folder': str(destination), 'source_sha256': sha256(payload).hexdigest(),
            'sharepoint_output_url': saved.get('sharepoint_output_url', ''),
            'web_origin': origin}, len(invoices)


def run_miro_job(store, task, directory, stop, progress):
    def check():
        if stop.is_set():
            raise JobStopped('หยุดงานตามคำสั่ง')

    job = store.miro_job(task['id'])
    intent = job['intent']
    options = intent['options']
    is_post = options['mode'] == 'miro_post'
    published = directory / 'outputs' / 'STOInvoice.xlsx'
    log = directory / 'logs' / 'miro.log'
    if stop.is_set():
        return MiroResult(published, log, 0, 0, 0, False, stopped=True)
    profile = store.miro_profile(options['profile_id'])
    if profile is None or profile['revision'] != intent['profile_revision']:
        return MiroResult(published, log, 0, 0, 0, False, halted=True, pause_queue=False,
                          halt_reason='SAP Profile ถูกแก้ไขหลังเพิ่มเข้าคิว กรุณาเพิ่มงานใหม่')

    runner = MiroRunner()
    try:
        source, destination = validate_folders(intent)
        output_folder = destination / task['id']
        working = runner.copy_workbook(intent['source_sha256'], output_folder, source_folder=source)
        invoices = runner.select_invoices(working, limit=options['row_limit'])
    except (LiveMiroBlocked, ValueError, OSError, BadZipFile) as exc:
        return MiroResult(published, log, 0, 0, 0, False, halted=True, pause_queue=False,
                          halt_reason=workbook_problem(exc))
    target = (profile['environment'], profile['client'])
    progress({'type': 'start', 'total': len(invoices)})

    client = None
    closed = completed = stopped = halted = False
    message = ''
    try:
        check()
        client = MiroSapClient(sap_config(profile), LOG, check, lambda session: verify_target(session, profile))
        try:
            client.connect()
        finally:
            client.config = replace(client.config, password='')

        def report_start(index, count):
            progress({'type': 'status', 'message': f'MIRO กำลังทำใบที่ {index} จาก {count} ใบ'})

        posting = MiroPosting(store, task['id']) if is_post else None
        _, _, _, closed, completed = runner.run_batch(client, working, invoices, check, directory=output_folder,
                                                        target=target, on_invoice_start=report_start, posting=posting)
    except (SapGuiLoginError, SapGuiMultipleLogonError, ValueError) as exc:
        if client is not None and isinstance(exc, ValueError):
            LOG.exception('MIRO result processing failed for %s', task['id'])
            halted, message = True, 'บันทึกผล MIRO ไม่สำเร็จ กรุณาตรวจ Excel และผลใน SAP'
        else:
            message = ('SAP แจ้งว่ารหัสผ่านหมดอายุหรือต้องเปลี่ยนรหัสผ่าน'
                       if getattr(exc, 'password_change_required', False)
                       else 'เข้าสู่ SAP ไม่สำเร็จ กรุณาตรวจ SAP Profile และสถานะเข้าสู่ระบบ')
            write_miro_blocked(working, (invoice['Billing Document'] for invoice in invoices), message)
    except JobStopped:
        stopped = True
    except Exception as exc:
        LOG.warning('MIRO requires operator review (%s) for %s', type(exc).__name__, task['id'])
        halted, message = True, f'หยุด MIRO เพื่อให้ตรวจผลใน SAP ({type(exc).__name__})'
    finally:
        if client is not None:
            client.close()

    result = _read_configured_workbook(_safe_workbook(working, approved_root=output_folder))
    published.parent.mkdir(parents=True, exist_ok=True)
    staged = published.with_suffix('.part')
    with staged.open('xb') as output:
        output.write(result)
        output.flush()
        os.fsync(output.fileno())
    staged.replace(published)

    selected = {invoice['Billing Document'] for invoice in invoices}
    success = skipped = 0
    for row_number, invoice in enumerate(parse_workbook(BytesIO(result), include_existing_status=True), 1):
        document, status = invoice['Billing Document'], invoice['Processing Status']
        if document not in selected or status not in ('Pass', 'SKIPPED'):
            continue
        success += status == 'Pass'
        skipped += status == 'SKIPPED'
        detail = invoice['Error Message'] or invoice['Document Number']
        progress({'type': 'progress', 'row': row_number, 'material': document, 'success': success,
                  'error': 0, 'skipped': skipped, 'status': f'{status} · {detail}' if detail else status})

    remove_source = None
    if is_post and completed and closed and not stop.is_set() and runner.has_complete_results(result, invoices):
        def remove_source():
            runner.remove_completed_source(source, intent['source_sha256'])
    elif is_post and not message:
        message = 'เก็บไฟล์ต้นทางไว้ เพราะยังยืนยันผลของรอบนี้ไม่ครบ'
    if not message and not closed:
        message = 'ยังยืนยันการปิด SAP ของรอบนี้ไม่ได้'
    scheduled_report_ready = bool(intent.get('schedule_name')) and success + skipped == len(invoices)
    return MiroResult(published, log, success, 0, skipped, False, stopped=stopped or stop.is_set(),
                      halted=halted, halt_reason=message if halted else '', message=message,
                      digest=sha256(result).hexdigest(),
                      notify=(closed or scheduled_report_ready) and not stopped and not halted,
                      remove_source=remove_source)
