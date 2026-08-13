from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig


def _ensure_xlsx(path: Path) -> None:
    header = path.read_bytes()[:8]
    if header.startswith(b"\xd0\xcf\x11\xe0"):
        raise ValueError(
            "File is Excel 97-2003/OLE format, not real .xlsx. "
            "Open it in Excel and use Save As > Excel Workbook (*.xlsx)."
        )
    if not header.startswith(b"PK"):
        raise ValueError("File is not a valid .xlsx workbook.")


def _sheet_params(workbook, sheet_name: str) -> dict[str, str]:
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"Missing sheet: {sheet_name}")
    sheet = workbook[sheet_name]
    params: dict[str, str] = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        key = str(row[0]).strip() if row and row[0] is not None else ""
        value = "" if not row or row[1] is None else str(row[1]).strip()
        if key:
            params[key] = value
    return params


def _bool(value: str, default: bool = False) -> bool:
    if value == "":
        return default
    return value.strip().upper() in {"Y", "YES", "TRUE", "1", "ON"}


def _required(params: dict[str, str], key: str, sheet_name: str) -> str:
    value = params.get(key, "").strip()
    if not value:
        raise ValueError(f"Missing required parameter '{key}' in sheet '{sheet_name}'")
    return value


def read_config(path: Path) -> AppConfig:
    _ensure_xlsx(path)
    workbook = load_workbook(path, data_only=True)
    sap_params = _sheet_params(workbook, "SAP")
    email_params = _sheet_params(workbook, "Email")
    runtime_params = _sheet_params(workbook, "Runtime")

    recipients = [
        item.strip()
        for item in email_params.get("recipients", "").replace(",", ";").split(";")
        if item.strip()
    ]

    sap = SapConfig(
        sap_logon_path=_required(sap_params, "sap_logon_path", "SAP"),
        connection_name=_required(sap_params, "connection_name", "SAP"),
        client=_required(sap_params, "client", "SAP"),
        username=_required(sap_params, "username", "SAP"),
        password=_required(sap_params, "password", "SAP"),
        language=sap_params.get("language", "EN").upper() or "EN",
        multi_logon_option=sap_params.get("multi_logon_option", "continue_without_ending"),
    )

    email = EmailConfig(
        smtp_host=email_params.get("smtp_host", "smtp.office365.com"),
        smtp_port=int(email_params.get("smtp_port", "587") or "587"),
        sender_email=email_params.get("sender_email", ""),
        sender_password=email_params.get("sender_password", ""),
        recipients=recipients,
        subject=email_params.get("subject", "SAP BOM Upload Result"),
        body=email_params.get("body", "Please find attached result file."),
    )

    runtime = RuntimeConfig(
        skip_success_rows=_bool(runtime_params.get("skip_success_rows", "Y"), True),
        stop_on_error=_bool(runtime_params.get("stop_on_error", "N"), False),
        screenshot_on_error=_bool(runtime_params.get("screenshot_on_error", "Y"), True),
        dry_run=_bool(runtime_params.get("dry_run", "Y"), True),
        send_email=_bool(runtime_params.get("send_email", "N"), False),
        output_folder=runtime_params.get("output_folder", "outputs") or "outputs",
        log_folder=runtime_params.get("log_folder", "logs") or "logs",
    )

    return AppConfig(sap=sap, email=email, runtime=runtime)
