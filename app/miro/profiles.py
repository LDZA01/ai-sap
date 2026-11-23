"""SAP profiles for MIRO using the Worker account's Windows credential vault."""

from getpass import getpass, GetPassWarning
import logging
from pathlib import Path
import re
import sys
import warnings

from app.models import SapConfig


def validate_profile(profile):
    from app.miro.runner import supported_target

    fields = ('display_name', 'sap_logon_path', 'connection_name', 'environment', 'client', 'username',
              'language', 'credential_mode')
    if not all(isinstance(profile.get(field), str) for field in fields):
        raise ValueError('กรุณากรอก SAP Profile ให้ครบ')
    values = {field: profile[field].strip() for field in fields}
    if any(not value or len(value) > 260 or any(ord(char) < 32 for char in value) for value in values.values()):
        raise ValueError('ข้อมูล SAP Profile ไม่ถูกต้อง')
    values['environment'] = values['environment'].upper()
    values['username'] = values['username'].upper()
    values['language'] = values['language'].upper()
    if not supported_target(values['environment'], values['client']):
        raise ValueError('เลือก PRD หรือ QAS/240 ตาม SAP Profile')
    path = Path(values['sap_logon_path'])
    if (not path.is_absolute() or path.name.casefold() not in {'saplogon.exe', 'saplgpad.exe'}
            or not path.is_file()):
        raise ValueError('ระบุ Path ไปยัง SAP Logon บนเครื่อง Worker')
    if not re.fullmatch(r'[A-Z]{2}', values['language']):
        raise ValueError('ระบุ SAP language เป็นรหัสสองตัวอักษร เช่น EN')
    if values['credential_mode'] not in ('windows_credential_manager', 'prompt_each_run'):
        raise ValueError('วิธีใส่รหัสผ่าน SAP ไม่ถูกต้อง')
    return values


def credential_name(profile):
    return f"SAP-RPA/MIRO-QUEUE/v1/{profile['environment']}/{profile['id']}"


def read_password(profile):
    if profile['credential_mode'] == 'prompt_each_run':
        if not sys.stdin.isatty():
            raise ValueError('เปิด Worker จาก PowerShell เพื่อใส่รหัสผ่าน SAP')
        with warnings.catch_warnings():
            warnings.simplefilter('error', GetPassWarning)
            password = getpass('SAP password for this MIRO run (input is hidden): ')
        if password:
            return password
        raise ValueError('ยังไม่ได้ใส่รหัสผ่าน SAP')

    import win32cred
    try:
        saved = win32cred.CredRead(credential_name(profile), win32cred.CRED_TYPE_GENERIC)
        if saved['UserName'].upper() != profile['username']:
            raise ValueError
        value = saved['CredentialBlob']
        password = value if isinstance(value, str) else value.decode('utf-16-le')
        if not password:
            raise ValueError
        return password
    except Exception:
        raise ValueError('บันทึกรหัสผ่านสำหรับ SAP Profile นี้ใน MIRO Config ก่อนเริ่มงาน') from None


def save_password(profile, password):
    import win32cred

    if not isinstance(password, str) or not password or len(password) > 255 or '\x00' in password:
        raise ValueError('รหัสผ่าน SAP ไม่ถูกต้อง')
    try:
        win32cred.CredWrite({'Type': win32cred.CRED_TYPE_GENERIC, 'TargetName': credential_name(profile),
                            'UserName': profile['username'], 'CredentialBlob': password,
                            'Persist': win32cred.CRED_PERSIST_LOCAL_MACHINE, 'Flags': 0})
    except Exception as exc:
        logging.getLogger(__name__).warning('MIRO credential save failed (%s, WinError=%s)',
                                            type(exc).__name__, getattr(exc, 'winerror', None))
        raise ValueError('Windows Credential Manager บันทึกรหัสผ่านไม่สำเร็จ') from None


def sap_config(profile):
    return SapConfig(profile['sap_logon_path'], profile['connection_name'], profile['client'],
                     profile['username'], read_password(profile), profile['language'])


def verify_target(session, profile):
    try:
        info = session.Info
        if str(info.SystemName).strip().upper() != profile['environment']:
            return False
        login_client = session.findById('wnd[0]/usr/txtRSYST-MANDT', False)
        if login_client is not None:
            return str(login_client.Text).strip() in ('', profile['client'])
        return str(info.Client).strip() == profile['client'] and str(info.User).strip().upper() == profile['username']
    except Exception:
        return False
