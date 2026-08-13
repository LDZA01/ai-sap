from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent.parent
EXAMPLES_DIR = BASE_DIR / "examples"


def style_header(sheet) -> None:
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
    for column_cells in sheet.columns:
        width = max(len(str(cell.value or "")) for cell in column_cells) + 2
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(width, 14), 48)


def create_config_template(overwrite: bool = False) -> None:
    output_path = EXAMPLES_DIR / "SAP_Configure_Template.xlsx"
    if output_path.exists() and not overwrite:
        return
    workbook = Workbook()
    sap = workbook.active
    sap.title = "SAP"
    sap.append(["Parameter", "Value", "Remark"])
    sap_rows = [
        ["sap_logon_path", r"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe", "Path to SAP Logon"],
        ["connection_name", "QAS", "SAP Logon connection name"],
        ["client", "800", "SAP client"],
        ["username", "USER01", "SAP user"],
        ["password", "password", "SAP password"],
        ["language", "EN", "EN or TH"],
        ["multi_logon_option", "continue_without_ending", "terminate_other_logons / continue_without_ending / cancel"],
    ]
    for row in sap_rows:
        sap.append(row)
    style_header(sap)

    email = workbook.create_sheet("Email")
    email.append(["Parameter", "Value", "Remark"])
    email_rows = [
        ["smtp_host", "smtp.office365.com", "Microsoft 365 SMTP host"],
        ["smtp_port", "587", "TLS port"],
        ["sender_email", "user@company.com", "Sender email"],
        ["sender_password", "password-or-app-password", "Password or app password"],
        ["recipients", "receiver1@company.com;receiver2@company.com", "Separate multiple recipients with semicolon"],
        ["subject", "SAP BOM Upload Result", "Email subject"],
        ["body", "Please find attached result file.", "Email body"],
    ]
    for row in email_rows:
        email.append(row)
    style_header(email)

    runtime = workbook.create_sheet("Runtime")
    runtime.append(["Parameter", "Value", "Remark"])
    runtime_rows = [
        ["skip_success_rows", "Y", "Skip BOM groups already marked SUCCESS"],
        ["stop_on_error", "N", "Continue with next group when error occurs"],
        ["screenshot_on_error", "Y", "Save SAP screenshot on error"],
        ["dry_run", "Y", "Y = validate flow only, N = update SAP"],
        ["send_email", "N", "Y = send Microsoft 365 email after processing"],
        ["output_folder", "outputs", "Output folder"],
        ["log_folder", "logs", "Log folder"],
    ]
    for row in runtime_rows:
        runtime.append(row)
    style_header(runtime)

    workbook.save(output_path)


def create_bom_template() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "BOM_Data"
    headers = [
        "Material",
        "Plant",
        "BOM_Usage",
        "Valid_From",
        "Item_Category",
        "Component",
        "Quantity",
        "UoM",
        "Output_Status",
        "Output_Message",
        "SAP_Result",
        "Processed_At",
    ]
    sheet.append(headers)
    rows = [
        ["FG-10001", "1000", "1", "01.03.2024", "L", "RM-0001", 2, "KG", "", "", "", ""],
        ["FG-10001", "1000", "1", "01.03.2024", "L", "RM-0002", 5, "KG", "", "", "", ""],
        ["FG-10002", "1000", "1", "01.03.2024", "L", "PK-0001", 1, "PC", "", "", "", ""],
    ]
    for row in rows:
        sheet.append(row)
    style_header(sheet)
    workbook.save(EXAMPLES_DIR / "BOM_Data_Template.xlsx")


if __name__ == "__main__":
    EXAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    create_config_template()
    create_bom_template()
