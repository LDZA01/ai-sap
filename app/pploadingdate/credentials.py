from __future__ import annotations

import logging


CREDENTIAL_TARGET = "SAP-RPA/PPLoadingDate/WEBAPP/v1"


def has_password(username):
    if not username:
        return False
    try:
        import win32cred
        saved = win32cred.CredRead(CREDENTIAL_TARGET, win32cred.CRED_TYPE_GENERIC)
        return saved.get("UserName", "").casefold() == username.casefold() and bool(saved.get("CredentialBlob"))
    except Exception:
        return False


def read_password(username):
    if not username:
        raise ValueError("กรุณาบันทึก Webapp Username และรหัสผ่านใน PPLoadingDate Config")
    try:
        import win32cred
        saved = win32cred.CredRead(CREDENTIAL_TARGET, win32cred.CRED_TYPE_GENERIC)
        if saved.get("UserName", "").casefold() != username.casefold():
            raise ValueError
        value = saved["CredentialBlob"]
        password = value if isinstance(value, str) else value.decode("utf-16-le")
        if not password:
            raise ValueError
        return password
    except Exception:
        raise ValueError("ไม่พบรหัสผ่าน Webapp ของ Username นี้ใน Windows Credential Manager") from None


def save_password(username, password):
    if not isinstance(username, str) or not username.strip():
        raise ValueError("กรุณาระบุ Webapp Username ก่อนบันทึกรหัสผ่าน")
    if not isinstance(password, str) or not password or len(password) > 255 or "\x00" in password:
        raise ValueError("รหัสผ่าน Webapp ไม่ถูกต้อง")
    try:
        import win32cred
        win32cred.CredWrite({
            "Type": win32cred.CRED_TYPE_GENERIC,
            "TargetName": CREDENTIAL_TARGET,
            "UserName": username.strip(),
            "CredentialBlob": password,
            "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE,
            "Flags": 0,
        })
    except Exception as exc:
        logging.getLogger(__name__).warning("PPLoadingDate credential save failed (%s)", type(exc).__name__)
        raise ValueError("Windows Credential Manager บันทึกรหัสผ่าน Webapp ไม่สำเร็จ") from None


def clear_password():
    try:
        import win32cred
        win32cred.CredDelete(CREDENTIAL_TARGET, win32cred.CRED_TYPE_GENERIC, 0)
    except Exception:
        pass

