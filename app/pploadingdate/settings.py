from __future__ import annotations

from pathlib import Path
from urllib.parse import urlsplit


DEFAULT_SOURCE_FOLDER = (
    r"D:\OneDrive - Mitr Phol Sugar Corp., Ltd\Shared Documents - PNPHO"
    r"\RPA\PPLoadingDate\Input"
)
DEFAULT_SUCCESS_FOLDER = (
    r"D:\OneDrive - Mitr Phol Sugar Corp., Ltd\Shared Documents - PNPHO"
    r"\RPA\PPLoadingDate\success"
)
DEFAULT_WEBAPP_URL = "https://app.panelplus.com/bi_service/#/login"
WEBAPP_HOST = "app.panelplus.com"


def _folder(value, label):
    if not isinstance(value, str) or not value.strip() or len(value) > 1024:
        raise ValueError(f"กรุณาระบุ {label}")
    path = Path(value.strip()).expanduser()
    if not path.is_absolute():
        raise ValueError(f"{label} ต้องเป็น Path แบบเต็ม")
    return str(path)


def validate_settings(value):
    if not isinstance(value, dict):
        raise ValueError("ข้อมูล PPLoadingDate Config ไม่ถูกต้อง")
    source_folder = _folder(value.get("source_folder"), "Source Folder")
    success_folder = _folder(value.get("success_folder"), "Success Folder")
    if (Path(source_folder).resolve(strict=False).as_posix().casefold()
            == Path(success_folder).resolve(strict=False).as_posix().casefold()):
        raise ValueError("Source Folder และ Success Folder ต้องเป็นคนละโฟลเดอร์")

    webapp_url = value.get("webapp_url", DEFAULT_WEBAPP_URL)
    if not isinstance(webapp_url, str) or len(webapp_url) > 512:
        raise ValueError("Webapp URL ไม่ถูกต้อง")
    parts = urlsplit(webapp_url.strip())
    if (parts.scheme != "https" or parts.hostname != WEBAPP_HOST
            or not parts.path.startswith("/bi_service")):
        raise ValueError("Webapp URL ต้องเป็น BI Service ที่กำหนดไว้")

    username = value.get("webapp_username", "")
    if not isinstance(username, str):
        raise ValueError("Webapp Username ไม่ถูกต้อง")
    username = username.strip()
    if len(username) > 160 or any(ord(char) < 32 for char in username):
        raise ValueError("Webapp Username ไม่ถูกต้อง")
    sap_profile_id = value.get("sap_profile_id", "")
    if not isinstance(sap_profile_id, str) or len(sap_profile_id) > 64:
        raise ValueError("SAP Profile ไม่ถูกต้อง")
    sap_profile_id = sap_profile_id.strip()
    if not sap_profile_id:
        raise ValueError("เลือก SAP Profile จาก MIRO Config ก่อนบันทึก")
    return {
        "source_folder": source_folder,
        "success_folder": success_folder,
        "webapp_url": webapp_url.strip(),
        "webapp_username": username,
        "sap_profile_id": sap_profile_id,
    }

