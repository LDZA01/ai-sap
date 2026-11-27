"""Read finalized MIRO results and post download links to Teams Workflows."""

import json
import re
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, quote, unquote, urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

def _web_url(value):
    if not isinstance(value, str) or len(value) > 4096 or re.search(r'[\x00-\x20\x7f\\]', value):
        raise ValueError
    url = urlsplit(value)
    if not url.hostname or url.username is not None or '#' in value or url.port == 0:
        raise ValueError
    return url


def validate_webhook(value):
    try:
        url = _web_url(value)
        domains = ('.api.powerplatform.com', '.logic.azure.com', '.webhook.office.com')
        if url.scheme != 'https' or not any(url.hostname.endswith(domain) for domain in domains) or url.port not in (None, 443):
            raise ValueError
        if url.path in ('', '/'):
            raise ValueError
    except ValueError:
        raise ValueError('กรอก HTTPS Webhook URL จาก Microsoft Teams Workflows') from None
    return value


def protect_webhook(value):
    import pywintypes
    import win32crypt

    try:
        return win32crypt.CryptProtectData(value.encode('utf-8'), 'MIRO Teams Workflow', None, None, None, 1)
    except (OSError, pywintypes.error):
        raise ValueError('Windows บันทึก Teams Webhook สำหรับบัญชี Worker ไม่ได้') from None


def unprotect_webhook(blob):
    import pywintypes
    import win32crypt

    try:
        return win32crypt.CryptUnprotectData(blob, None, None, None, 1)[1].decode('utf-8')
    except (OSError, UnicodeError, pywintypes.error):
        raise ValueError('Teams Webhook unavailable for the current Windows account') from None


def validate_web_origin(value):
    try:
        url = _web_url(value)
        if url.scheme not in ('http', 'https') or '?' in value or url.path not in ('', '/'):
            raise ValueError
    except ValueError:
        raise ValueError('Invalid SAP Task Console origin') from None
    return f'{url.scheme}://{url.netloc}'


def result_url(request_id, share_key):
    return f'/api/tasks/{request_id}/download/result?key={share_key}'


def validate_sharepoint_output(value):
    try:
        url = _web_url(value)
        if (url.scheme != 'https' or url.port not in (None, 443)
                or not re.fullmatch(r'[a-z0-9][a-z0-9-]*\.sharepoint\.com', url.hostname)):
            raise ValueError
        path = unquote(url.path, errors='strict')
        if path.lower().endswith('/forms/allitems.aspx'):
            folders = parse_qs(url.query, errors='strict').get('id', [])
            if len(folders) != 1:
                raise ValueError
            path = folders[0]
        elif path.startswith('/:f:/r/'):
            path = path.removeprefix('/:f:/r')
        path = path.rstrip('/')
        parts = path[1:].split('/')
        if (not path.startswith('/') or path.startswith('/:') or len(parts) < 2
                or any(part in ('', '.', '..') for part in parts)
                or any(part.lower() == '_layouts' for part in parts)
                or re.search(r'[\x00-\x1f\x7f\\]', path)
                or path.lower().endswith(('.aspx', '.xlsx'))):
            raise ValueError
    except ValueError:
        raise ValueError('ใช้ URL HTTPS ของโฟลเดอร์ Output บน SharePoint จากแถบที่อยู่ของเบราว์เซอร์') from None
    return f'https://{url.hostname}/{"/".join(quote(part, safe="") for part in parts)}'


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, *_args, **_kwargs):
        return None


def send_result(run):
    try:
        webhook = validate_webhook(unprotect_webhook(run['protected_webhook']))
    except ValueError:
        return 'failed', 'TEAMS_CONFIG_INVALID'
    folder = Path(run.get('copy_directory') or run['request_id']).name
    sharepoint = run.get('intent', {}).get('sharepoint_output_url')
    try:
        if sharepoint:
            download_url = f'{validate_sharepoint_output(sharepoint)}/{quote(folder, safe="")}/STOInvoice.xlsx?web=1'
            link_label = 'ลิงก์ไฟล์บน SharePoint'
            button_title = 'เปิด STOInvoice.xlsx บน SharePoint'
        else:
            download_url = validate_web_origin(run['result_web_origin']) + result_url(run['request_id'], run['share_key'])
            link_label = 'ลิงก์ดาวน์โหลดโดยตรง'
            button_title = 'ดาวน์โหลด STOInvoice.xlsx'
    except ValueError:
        return 'failed', 'TEAMS_WEB_ORIGIN_INVALID'
    title = 'MIRO · สรุปผล Post' if run.get('post_requested') else 'MIRO Dev · สรุปผลการทดสอบ'
    payload = {
        'type': 'message',
        'attachments': [{
            'contentType': 'application/vnd.microsoft.card.adaptive',
            'contentUrl': None,
            'content': {
                '$schema': 'http://adaptivecards.io/schemas/adaptive-card.json',
                'type': 'AdaptiveCard',
                'version': '1.2',
                'body': [
                    {'type': 'TextBlock', 'text': title, 'weight': 'Bolder'},
                    {'type': 'TextBlock', 'text': f'Pass {run["passed"]} | Error {run["errors"]} | Skip {run["skipped"]}',
                     'wrap': True},
                    {'type': 'TextBlock', 'text': f'โฟลเดอร์ผลลัพธ์ {folder}', 'wrap': True},
                    {'type': 'TextBlock', 'text': link_label, 'weight': 'Bolder', 'wrap': True},
                    {'type': 'TextBlock', 'text': download_url, 'wrap': True, 'spacing': 'Small', 'size': 'Small'},
                ],
                'actions': [{'type': 'Action.OpenUrl', 'title': button_title, 'url': download_url}],
            },
        }],
    }
    request = Request(webhook, json.dumps(payload, ensure_ascii=False).encode('utf-8'),
                      {'Content-Type': 'application/json'}, method='POST')
    try:
        with build_opener(NoRedirect()).open(request, timeout=15) as response:
            if 200 <= response.status < 300:
                return 'sent', 'TEAMS_ACCEPTED'
            return 'failed', 'TEAMS_REJECTED'
    except HTTPError as error:
        try:
            if error.code == 429:
                return 'failed', 'TEAMS_THROTTLED'
            if error.code < 500:
                return 'failed', 'TEAMS_REJECTED'
            return 'unconfirmed', 'TEAMS_SUBMISSION_UNCONFIRMED'
        finally:
            error.close()
    except (URLError, OSError):
        return 'unconfirmed', 'TEAMS_SUBMISSION_UNCONFIRMED'
