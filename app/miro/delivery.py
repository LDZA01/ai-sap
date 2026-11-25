"""Read finalized MIRO results and post download links to Teams Workflows."""

import json
import re
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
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


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, *_args, **_kwargs):
        return None


def send_result(run):
    try:
        webhook = validate_webhook(unprotect_webhook(run['protected_webhook']))
    except ValueError:
        return 'failed', 'TEAMS_CONFIG_INVALID'
    try:
        download_url = validate_web_origin(run['result_web_origin']) + result_url(run['request_id'], run['share_key'])
    except ValueError:
        return 'failed', 'TEAMS_WEB_ORIGIN_INVALID'
    title = 'MIRO · สรุปผล Post' if run.get('post_requested') else 'MIRO Dev · สรุปผลการทดสอบ'
    folder = Path(run.get('copy_directory') or run['request_id']).name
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
                    {'type': 'TextBlock', 'text': 'ลิงก์ดาวน์โหลดโดยตรง', 'weight': 'Bolder', 'wrap': True},
                    {'type': 'TextBlock', 'text': download_url, 'wrap': True, 'spacing': 'Small', 'size': 'Small'},
                ],
                'actions': [{'type': 'Action.OpenUrl', 'title': 'ดาวน์โหลด STOInvoice.xlsx', 'url': download_url}],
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
