"""Send finalized PPLoadingDate results to Teams Workflows."""

import json
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, build_opener

from app.miro.delivery import NoRedirect, result_url, unprotect_webhook, validate_web_origin, validate_webhook


def send_result(run):
    try:
        webhook = validate_webhook(unprotect_webhook(run['protected_webhook']))
    except ValueError:
        return 'failed', 'TEAMS_CONFIG_INVALID'
    try:
        download_url = validate_web_origin(run['result_web_origin']) + result_url(run['task_id'], run['share_key'])
    except ValueError:
        return 'failed', 'TEAMS_WEB_ORIGIN_INVALID'

    filename = Path(run['filename']).name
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
                    {'type': 'TextBlock', 'text': 'PP Loading Date · สรุปผล', 'weight': 'Bolder'},
                    {'type': 'TextBlock', 'text': filename, 'wrap': True},
                    {'type': 'TextBlock',
                     'text': f"ผ่าน {run['passed']} | Error {run['errors']} | Skip {run['skipped']}",
                     'wrap': True},
                ],
                'actions': [{'type': 'Action.OpenUrl', 'title': 'ดาวน์โหลด Excel ผลลัพธ์', 'url': download_url}],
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
