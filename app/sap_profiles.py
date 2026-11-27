from __future__ import annotations

import asyncio
import re
from uuid import uuid4

from fastapi import HTTPException, Request

from app.miro.profiles import read_password, save_password, validate_profile
from app.miro.web import require_miro_origin


PROFILE_ID = re.compile(r"[a-f0-9]{32}")


def _profile_with_readiness(profile):
    ready = False
    if profile.get("credential_mode") == "windows_credential_manager":
        try:
            validate_profile(profile)
            password = read_password(profile)
            ready = bool(password)
            password = ""
        except Exception:
            pass
    return {**profile, "ready": ready}


def register_sap_profile_routes(application, store):
    @application.get("/api/sap/profiles")
    async def get_sap_profiles():
        profiles = await asyncio.to_thread(store.sap_profiles)
        return {"profiles": [_profile_with_readiness(profile) for profile in profiles]}

    @application.put("/api/sap/profiles")
    async def put_sap_profile(request: Request):
        require_miro_origin(request)
        try:
            body = await request.body()
            if len(body) > 16384:
                raise ValueError
            value = await request.json()
            if not isinstance(value, dict):
                raise ValueError
        except ValueError:
            raise HTTPException(422, "ข้อมูล SAP Profile ไม่ถูกต้อง") from None

        def save():
            profile_id = value.get("id") or uuid4().hex
            if not isinstance(profile_id, str) or not PROFILE_ID.fullmatch(profile_id):
                raise ValueError("SAP Profile ไม่ถูกต้อง")
            metadata = validate_profile(value)
            before = store.miro_profile(profile_id)
            if metadata["credential_mode"] == "windows_credential_manager":
                password = value.get("password", "")
                if password:
                    save_password({**metadata, "id": profile_id}, password)
                elif (before is None or any(before[field] != metadata[field]
                        for field in ("credential_mode", "username", "environment"))):
                    raise ValueError("กรอกรหัสผ่าน SAP เพื่อบันทึกใน Windows Credential Manager")
            store.save_miro_profile(profile_id, metadata)
            saved = store.sap_profile(profile_id)
            return _profile_with_readiness(saved)

        try:
            return await asyncio.to_thread(save)
        except (ValueError, OSError) as exc:
            raise HTTPException(422, str(exc)) from None
