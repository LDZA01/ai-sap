from __future__ import annotations

from datetime import date, datetime
from copy import copy
import logging
import ntpath
from pathlib import Path
import re
import shutil
import time

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from app.miro.profiles import sap_config, validate_profile, verify_target
from app.miro.session import MiroSapClient


ORDER_FIELD = "wnd[0]/usr/ctxtCAUFVD-AUFNR"
OPENED_ORDER_FIELD = "wnd[0]/usr/txtPSFC_DISP-AUFNR"
PRODUCTION_DATE_TAB = "wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE"
PRODUCTION_DATE_FIELD = (
    "wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE/ssubSUBSCR_0115:SAPLCOKO1:0120/"
    "ctxtCAUFVD-GSTRP"
)
LOADING_DATE_TAB = "wnd[0]/usr/tabsTABSTRIP_0115/tabp+COI"
LOADING_DATE_FIELD = (
    "wnd[0]/usr/tabsTABSTRIP_0115/tabp+COI/ssubSUBSCR_0115:SAPLCOKO1:0900/"
    "subSSCR115:SAPLXCO1:0100/ctxtYPPMPSCST_PROD_HEAD_ADDI-ZPPLOAD_DT"
)
MAX_PRODUCTION_DATE_WARNINGS = 5
MAX_ZPP_INPUT_PATH_LENGTH = 100


class SapCheckError(RuntimeError):
    pass


class RowCheckError(ValueError):
    pass


class RowSkip(RowCheckError):
    pass


def _cell_text(value):
    return "" if value is None else str(value).strip()


def _header_key(value):
    return re.sub(r"\s+", "_", _cell_text(value)).casefold()


def _columns(sheet):
    result = {}
    for column in range(1, sheet.max_column + 1):
        key = _header_key(sheet.cell(1, column).value)
        if key:
            if key in result:
                raise SapCheckError(f"พบชื่อคอลัมน์ซ้ำใน Sheet1: {key}")
            result[key] = column
    required = ("number_range", "prod_date", "load_date", "status", "rpa")
    missing = [name for name in required if name not in result]
    if missing:
        raise SapCheckError("ไฟล์จาก Webapp ไม่มีคอลัมน์ที่ UiPath ใช้: " + ", ".join(missing))
    return result


def _ensure_massage_column(sheet):
    matches = [column for column in range(1, sheet.max_column + 1)
               if _header_key(sheet.cell(1, column).value) == "massage"]
    if len(matches) > 1:
        raise SapCheckError("พบชื่อคอลัมน์ Massage ซ้ำใน Sheet1")
    if matches and matches[0] != 7:
        raise SapCheckError("คอลัมน์ Massage ต้องอยู่หลัง Column F (Column G)")
    if not matches:
        sheet.insert_cols(7)
        for row_number in range(1, max(sheet.max_row, 1) + 1):
            source = sheet.cell(row_number, 6)
            target = sheet.cell(row_number, 7)
            if source.has_style:
                target._style = copy(source._style)
            if source.number_format:
                target.number_format = source.number_format
        sheet.cell(1, 7).value = "Massage"
    dimension = sheet.column_dimensions["G"]
    dimension.width = max(dimension.width or 0, 70)
    for row_number in range(1, max(sheet.max_row, 1) + 1):
        cell = sheet.cell(row_number, 7)
        alignment = copy(cell.alignment)
        alignment.wrap_text = True
        alignment.vertical = "top"
        cell.alignment = alignment


def _data_rows(sheet):
    return [row for row in range(2, sheet.max_row + 1)
            if any(sheet.cell(row, column).value is not None
                   for column in range(1, sheet.max_column + 1))]


def _order_key(value):
    if value is None or isinstance(value, bool):
        raise RowCheckError("ไม่มี Production Order ใน number_range")
    if isinstance(value, (int, float)):
        if not float(value).is_integer():
            raise RowCheckError("number_range ต้องเป็นเลข Production Order จำนวนเต็ม")
        value = str(int(value))
    text = str(value).strip()
    if not text:
        raise RowCheckError("ไม่มี Production Order ใน number_range")
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        digits = text.split(".", 1)[0].lstrip("0")
        return digits or "0"
    return re.sub(r"\s+", "", text).upper()


def _sap_order_input(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool) and float(value).is_integer():
        return str(int(value))
    return str(value).strip()


def _format_date(value, epoch):
    parsed = value
    if isinstance(parsed, bool) or parsed is None or parsed == "":
        raise RowCheckError("ไม่มีวันที่ใน prod_date หรือ load_date")
    if isinstance(parsed, (int, float)):
        try:
            parsed = from_excel(parsed, epoch)
        except Exception as exc:
            raise RowCheckError("รูปแบบวันที่ในไฟล์ไม่ถูกต้อง") from exc
    if isinstance(parsed, datetime):
        parsed = parsed.date()
    if isinstance(parsed, date):
        return parsed.strftime("%d.%m.%Y")
    text = str(parsed).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date().strftime("%d.%m.%Y")
    except ValueError as exc:
        raise RowCheckError(f"รูปแบบวันที่ไม่ถูกต้อง: {text[:80]}") from exc


def _find(session, control_id):
    try:
        return session.findById(control_id, False)
    except Exception:
        return None


def _wait_control(session, control_id, timeout=15):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        control = _find(session, control_id)
        if control is not None:
            return control
        time.sleep(0.25)
    raise SapCheckError(f"ไม่พบช่อง SAP ที่ UiPath อ้างอิง: {control_id}")


def _wait_idle(session, timeout=20):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            if session.Busy in (False, 0):
                return
        except Exception:
            pass
        time.sleep(0.2)
    raise SapCheckError("SAP ยังประมวลผลไม่เสร็จ")


def _popup_text(popup):
    parts = [str(getattr(popup, "Text", "") or "")]
    for control_id in ("usr/txtSPOP-DIAGNOSE1", "usr/txtSPOP-TEXTLINE1",
                       "usr/txtSPOP-TEXTLINE2", "usr/txtSPOP-TEXTLINE3"):
        control = _find(popup, control_id)
        if control is not None:
            parts.append(str(getattr(control, "Text", "") or ""))
    return " ".join(parts).casefold()


def _discard_unsaved_if_confirmed(session):
    popup = _find(session, "wnd[1]")
    if popup is None:
        return False
    text = _popup_text(popup)
    save_prompt = any(term in text for term in ("save", "changed", "data was changed", "data has been changed"))
    no_button = _find(session, "wnd[1]/usr/btnSPOP-OPTION2")
    yes_button = _find(session, "wnd[1]/usr/btnSPOP-OPTION1")
    if (not save_prompt or no_button is None or yes_button is None
            or "no" not in str(getattr(no_button, "Text", "") or "").casefold()):
        raise SapCheckError("SAP เปิดหน้าต่างที่ไม่ใช่คำถามยืนยันละทิ้งข้อมูล จึงหยุดเพื่อให้ตรวจสอบ")
    no_button.Press()
    deadline = time.monotonic() + 8
    while time.monotonic() < deadline:
        if _find(session, "wnd[1]") is None:
            return True
        time.sleep(0.2)
    raise SapCheckError("ปิดหน้าต่างยืนยันละทิ้งข้อมูลไม่สำเร็จ")


def _start_co02(session):
    _discard_unsaved_if_confirmed(session)
    session.StartTransaction("CO02")
    time.sleep(0.3)
    _wait_idle(session)
    _discard_unsaved_if_confirmed(session)
    if _find(session, "wnd[1]") is not None:
        raise SapCheckError("SAP ยังมีหน้าต่างเปิดค้างหลังเริ่ม CO02")
    _wait_control(session, "wnd[0]/tbar[0]/okcd")


def _status(session):
    bar = _find(session, "wnd[0]/sbar")
    if bar is None:
        raise SapCheckError("อ่าน SAP Status Bar ไม่ได้")
    return str(getattr(bar, "MessageType", "") or "").upper(), str(getattr(bar, "Text", "") or "").strip()


def _check_status(session):
    if _find(session, "wnd[1]") is not None:
        raise SapCheckError("SAP เปิดหน้าต่างหลังตรวจข้อมูล จึงหยุดเพื่อให้ตรวจสอบ")
    kind, message = _status(session)
    if kind in {"E", "A"}:
        raise RowCheckError(message or "SAP แจ้งข้อผิดพลาด")


def _accept_production_date_warnings(session, log_path, order_value):
    """Follow UiPath: press Enter while SAP reports a warning after Production Date."""
    for attempt in range(MAX_PRODUCTION_DATE_WARNINGS):
        kind, message = _status(session)
        if "start date must not be later than finish date" in message.casefold():
            raise RowSkip(message or "Start date must not be later than finish date")
        if kind in {"E", "A"}:
            raise RowCheckError(message or "SAP แจ้งข้อผิดพลาด")
        if kind != "W":
            break
        _append_log(
            log_path,
            f"Order {str(order_value).strip()}: SAP Warning after Production Date "
            f"({attempt + 1}/{MAX_PRODUCTION_DATE_WARNINGS}) · {message}; กด Enter ตาม UiPath",
        )
        session.findById("wnd[0]").sendVKey(0)
        _wait_idle(session)
    else:
        kind, message = _status(session)
        if kind == "W":
            raise SapCheckError(
                f"SAP Warning หลังกรอก Production Date ยังไม่หายหลัง Enter "
                f"{MAX_PRODUCTION_DATE_WARNINGS} ครั้ง: {message}"
            )

    kind, message = _status(session)
    if "start date must not be later than finish date" in message.casefold():
        raise RowSkip(message or "Start date must not be later than finish date")
    if kind in {"E", "A"}:
        raise RowCheckError(message or "SAP แจ้งข้อผิดพลาด")


def _confirm_save_prompts(session):
    """Confirm only the two SAP prompts accepted by the source UiPath flow."""
    for _ in range(3):
        popup = _find(session, "wnd[1]")
        if popup is None:
            return
        text = _popup_text(popup)
        known_prompt = ("warnings during scheduling" in text
                        or "error calculating costs" in text)
        yes_button = _find(session, "wnd[1]/usr/btnSPOP-OPTION1")
        yes_text = str(getattr(yes_button, "Text", "") or "").replace("&", "").strip().casefold()
        if not known_prompt or yes_button is None or yes_text != "yes":
            raise SapCheckError("SAP เปิดหน้าต่างที่ UiPath ไม่ได้ยืนยันไว้ จึงหยุดหลัง Save")
        yes_button.Press()
        _wait_idle(session)
    if _find(session, "wnd[1]") is not None:
        raise SapCheckError("SAP ยังมีหน้าต่างยืนยันค้างหลัง Save")


def _status_contains_order(message, order_value):
    expected = _order_key(order_value)
    if expected.isdigit():
        return expected in re.sub(r"\D", "", message)
    return expected.casefold() in message.casefold()


def _save_order(session, order_value):
    session.findById("wnd[0]").sendVKey(11)
    _wait_idle(session)
    _confirm_save_prompts(session)
    kind, message = _status(session)
    if kind in {"E", "A"}:
        raise RowCheckError("SAP Save ไม่ผ่าน: " + (message or "SAP แจ้ง Error"))
    if kind != "S" or not message or not _status_contains_order(message, order_value):
        raise SapCheckError("SAP ไม่ยืนยันผล Save ของ Order นี้ใน Status Bar")
    return message


def _remove_massage_column(sheet):
    massage_columns = [column for column in range(1, sheet.max_column + 1)
                       if _header_key(sheet.cell(1, column).value) == "massage"]
    if len(massage_columns) > 1:
        raise SapCheckError("พบชื่อคอลัมน์ Massage ซ้ำในไฟล์ส่งออก")
    if massage_columns:
        if massage_columns[0] != 7:
            raise SapCheckError("คอลัมน์ Massage อยู่ผิดตำแหน่งในไฟล์ส่งออก")
        sheet.delete_cols(7)
    if any(_header_key(sheet.cell(1, column).value) == "massage"
           for column in range(1, sheet.max_column + 1)):
        raise SapCheckError("นำคอลัมน์ Massage ออกจากไฟล์ส่งออกไม่สำเร็จ")


def _save_export_workbook(workbook, path, description):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.stem + ".saving.xlsx")
    try:
        workbook.save(temporary)
        temporary.replace(path)
    finally:
        if temporary.exists():
            temporary.unlink()
    if path.stat().st_size <= 0:
        raise SapCheckError(f"ไฟล์{description}ว่างเปล่า")


def _create_webapp_upload_copy(report_path, upload_path):
    """Preserve every row and the Webapp template, omitting review-only Massage."""
    workbook = load_workbook(report_path)
    try:
        if "Sheet1" not in workbook.sheetnames:
            raise SapCheckError("ไฟล์ผลไม่มี Sheet1 สำหรับส่งกลับ Webapp")
        _remove_massage_column(workbook["Sheet1"])
        _save_export_workbook(workbook, upload_path, "ส่งกลับ Webapp")
    finally:
        workbook.close()


def _create_zpppn002_copy(report_path, zpp_path):
    """Keep only SAP-confirmed PASS rows for the ZPPPN002 input file."""
    workbook = load_workbook(report_path)
    included = 0
    excluded = 0
    try:
        if "Sheet1" not in workbook.sheetnames:
            raise SapCheckError("ไฟล์ผลไม่มี Sheet1 สำหรับ ZPPPN002")
        sheet = workbook["Sheet1"]
        _remove_massage_column(sheet)
        columns = _columns(sheet)
        for row_number in reversed(_data_rows(sheet)):
            status = _cell_text(sheet.cell(row_number, columns["status"]).value).upper()
            rpa = _cell_text(sheet.cell(row_number, columns["rpa"]).value).upper()
            if status == "Y" and rpa == "Y":
                included += 1
            else:
                sheet.delete_rows(row_number, 1)
                excluded += 1
        _save_export_workbook(workbook, zpp_path, "สำหรับ ZPPPN002")
    finally:
        workbook.close()
    return included, excluded


def _dismiss_excel_no_prompt(timeout=3):
    """Mirror UiPath's exact Microsoft Excel '&No' confirmation when present."""
    try:
        import win32con
        import win32gui
    except ImportError:
        return False

    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        dialog = None

        def find_dialog(hwnd, _):
            nonlocal dialog
            if (win32gui.IsWindowVisible(hwnd)
                    and win32gui.GetClassName(hwnd) == "#32770"
                    and win32gui.GetWindowText(hwnd).strip() == "Microsoft Excel"):
                dialog = hwnd

        win32gui.EnumWindows(find_dialog, None)
        if dialog is not None:
            buttons = []

            def find_no_button(hwnd, _):
                if win32gui.GetClassName(hwnd).casefold() == "button":
                    text = win32gui.GetWindowText(hwnd).replace("&", "").strip().casefold()
                    if text == "no":
                        buttons.append(hwnd)

            win32gui.EnumChildWindows(dialog, find_no_button, None)
            if len(buttons) != 1:
                raise SapCheckError("หน้าต่าง Microsoft Excel ไม่ตรงกับปุ่ม No ที่ UiPath คาดไว้")
            win32gui.SendMessage(buttons[0], win32con.BM_CLICK, 0, 0)
            return True
        time.sleep(0.2)
    return False


def _paste_clipboard_text(control, value):
    """Use the same Unicode clipboard paste as the UiPath ZPPPN002 step."""
    try:
        import win32api
        import win32clipboard
        import win32con
    except ImportError as exc:
        raise SapCheckError("ไม่พบ Windows Clipboard API สำหรับป้อน Path ให้ ZPPPN002") from exc

    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, str(value))
    finally:
        win32clipboard.CloseClipboard()

    control.SetFocus()
    time.sleep(0.1)

    def press_ctrl_shortcut(key):
        ctrl_down = False
        try:
            win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
            ctrl_down = True
            win32api.keybd_event(key, 0, 0, 0)
            win32api.keybd_event(key, 0, win32con.KEYEVENTF_KEYUP, 0)
        finally:
            if ctrl_down:
                win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)

    # SAP may retain the prior task's P_INFILE value. Replace it before pasting
    # so the new path cannot be concatenated with a previous one.
    press_ctrl_shortcut(ord("A"))
    time.sleep(0.1)
    press_ctrl_shortcut(ord("V"))


def _same_windows_path(expected, actual):
    def normalize(value):
        value = str(value or "").strip().strip('"')
        return ntpath.normcase(ntpath.normpath(value)) if value else ""

    return bool(normalize(expected)) and normalize(expected) == normalize(actual)


def _set_zpppn002_path(input_file, upload_path, log_path):
    expected_path = str(upload_path)
    direct_error = ""
    try:
        # UiPath targets the SAP field directly and clears it before typing.
        input_file.SetFocus()
        input_file.Text = ""
        input_file.Text = expected_path
    except Exception as exc:
        direct_error = type(exc).__name__
        _append_log(log_path, f"SAP GUI direct field entry failed ({direct_error}); trying clipboard")

    actual_path = str(getattr(input_file, "Text", "") or "")
    deadline = time.monotonic() + 1
    while time.monotonic() < deadline and not _same_windows_path(expected_path, actual_path):
        time.sleep(0.1)
        actual_path = str(getattr(input_file, "Text", "") or "")
    if _same_windows_path(expected_path, actual_path):
        _append_log(log_path, "SAP GUI อ่าน Path ใน P_INFILE กลับมาตรงกับไฟล์")
        return

    _append_log(log_path, f"P_INFILE direct-entry readback mismatch · actual={actual_path!r}")
    try:
        _paste_clipboard_text(input_file, expected_path)
    except Exception as exc:
        _append_log(log_path, f"SAP GUI clipboard fallback failed ({type(exc).__name__})")

    deadline = time.monotonic() + 3
    while time.monotonic() < deadline:
        actual_path = str(getattr(input_file, "Text", "") or "")
        if _same_windows_path(expected_path, actual_path):
            _append_log(log_path, "SAP GUI อ่าน Path ใน P_INFILE กลับมาตรงหลัง Clipboard fallback")
            return
        time.sleep(0.1)

    _append_log(log_path,
                f"P_INFILE Path ไม่ตรงหลังวาง · expected={expected_path!r} · "
                f"actual={actual_path!r} · actual length={len(actual_path)}")
    raise SapCheckError("SAP อ่าน Path ของไฟล์สำหรับ ZPPPN002 กลับมาไม่ตรง กรุณาตรวจ Log")


def _run_zpppn002(session, upload_path, log_path):
    upload_path = Path(upload_path).resolve(strict=True)
    if not upload_path.is_file() or upload_path.suffix.casefold() != ".xlsx":
        raise SapCheckError("ไม่พบไฟล์แผน .xlsx สำหรับ ZPPPN002")
    if upload_path.name.casefold() != "ppload.xlsx":
        raise SapCheckError("ไฟล์ที่ส่งเข้า ZPPPN002 ต้องใช้ชื่อสั้น PPLOAD.xlsx")
    if len(str(upload_path)) > MAX_ZPP_INPUT_PATH_LENGTH:
        raise SapCheckError(
            f"Path สำหรับ ZPPPN002 ยาว {len(str(upload_path))} ตัวอักษร "
            f"(กำหนดไม่เกิน {MAX_ZPP_INPUT_PATH_LENGTH}); ยกเลิกก่อนป้อน Path เข้า SAP"
        )
    _append_log(log_path, f"ZPPPN002 ใช้ไฟล์ {upload_path.name} · Path {len(str(upload_path))} ตัวอักษร")
    _append_log(log_path, "ZPPPN002 stage 1/6: กลับหน้า CO02 ก่อนเปิด Transaction")
    _start_co02(session)
    _append_log(log_path, "ZPPPN002 stage 2/6: เปิด Transaction")
    session.StartTransaction("ZPPPN002")
    _wait_idle(session)
    _append_log(log_path, "ZPPPN002 stage 3/6: รอช่อง P_INFILE")
    input_file = _wait_control(session, "wnd[0]/usr/ctxtP_INFILE")
    _append_log(log_path, "ZPPPN002 stage 4/6: ป้อน Path ใน P_INFILE ด้วย SAP GUI field")
    _set_zpppn002_path(input_file, upload_path, log_path)
    _append_log(log_path, "ZPPPN002 stage 5/6: ตรวจ Path และปุ่ม Execute")
    execute = _wait_control(session, "wnd[0]/tbar[1]/btn[8]")
    execute_text = str(getattr(execute, "Text", "") or "").replace("&", "").strip().casefold()
    if execute_text and "execute" not in execute_text:
        raise SapCheckError("ปุ่ม SAP ตำแหน่ง tbar[1]/btn[8] ไม่ใช่ Execute")
    _append_log(log_path, "ZPPPN002 stage 6/6: กด Execute")
    execute.Press()
    _wait_idle(session)
    _dismiss_excel_no_prompt()
    kind, message = _status(session)
    if kind in {"E", "A"}:
        raise SapCheckError("ZPPPN002 แจ้ง Error: " + (message or "SAP แจ้ง Error"))
    _append_log(log_path, "ZPPPN002 Execute แล้ว · " + (message or "ไม่มีข้อความใน Status Bar"))


def _write_mark(sheet, columns, row_number, result):
    sheet.cell(row_number, columns["status"]).value = result
    sheet.cell(row_number, columns["rpa"]).value = result


def _save_workbook(workbook, path):
    temporary = path.with_name(path.stem + ".saving.xlsx")
    try:
        workbook.save(temporary)
        temporary.replace(path)
    finally:
        if temporary.exists():
            temporary.unlink()


def _append_log(path, message):
    with Path(path).open("a", encoding="utf-8") as stream:
        stream.write(message.rstrip() + "\n")


def _validate_profile_for_job(store, job):
    profile = store.miro_profile(job["sap_profile_id"])
    if profile is None or profile["revision"] != job["sap_profile_revision"]:
        raise SapCheckError("SAP Profile เปลี่ยนหลังเพิ่มงานเข้าคิว กรุณาตรวจ Config แล้วเพิ่มงานใหม่")
    if profile.get("credential_mode") != "windows_credential_manager":
        raise SapCheckError("SAP Profile ต้องใช้รหัสผ่านจาก Windows Credential Manager")
    try:
        validate_profile(profile)
    except ValueError as exc:
        raise SapCheckError(str(exc)) from exc
    return profile


def run_sap_check(store, job, workbook_path, zpp_workbook_path, zpp_sap_input_path,
                  webapp_workbook_path, stop_event, progress, log_path):
    workbook_path = Path(workbook_path)
    zpp_sap_input_path = Path(zpp_sap_input_path)
    try:
        workbook = load_workbook(workbook_path)
    except Exception as exc:
        raise SapCheckError("เปิดไฟล์ทำงานจาก Webapp ไม่ได้") from exc
    if "Sheet1" not in workbook.sheetnames:
        workbook.close()
        raise SapCheckError("ไฟล์ทำงานไม่มี Sheet1 ตามที่ UiPath ใช้")
    sheet = workbook["Sheet1"]
    _ensure_massage_column(sheet)
    columns = _columns(sheet)
    rows = _data_rows(sheet)
    if not rows:
        workbook.close()
        raise SapCheckError("Sheet1 ไม่มีรายการ Production Order")

    success_count = 0
    error_count = 0
    skipped_count = 0
    halted = False
    stopped = False
    halt_reason = ""
    logger = logging.getLogger(__name__)
    progress({"type": "start", "total": len(rows)})
    profile = _validate_profile_for_job(store, job)

    def authorize_profile():
        current = store.miro_profile(profile["id"])
        if current is None or current["revision"] != job["sap_profile_revision"]:
            raise SapCheckError("SAP Profile เปลี่ยนระหว่างทำงาน จึงหยุดก่อนส่งคำสั่ง SAP")
        return True

    client = None
    try:
        if stop_event.is_set():
            stopped = True
            return success_count, error_count, skipped_count, stopped, halted, halt_reason
        authorize_profile()
        client = MiroSapClient(
            sap_config(profile), logger, authorize_profile,
            lambda session: verify_target(session, profile),
        )
        progress({"type": "status", "message": "กำลังเชื่อมต่อ SAP ตาม Profile ที่เลือก"})
        client.connect()
        session = client.session

        for row_number in rows:
            if stop_event.is_set():
                stopped = True
                break
            order_value = sheet.cell(row_number, columns["number_range"]).value
            try:
                expected_order = _order_key(order_value)
                production_date = _format_date(sheet.cell(row_number, columns["prod_date"]).value, workbook.epoch)
                loading_date = _format_date(sheet.cell(row_number, columns["load_date"]).value, workbook.epoch)
                _start_co02(session)
                _wait_control(session, ORDER_FIELD).Text = _sap_order_input(order_value)
                session.findById("wnd[0]").sendVKey(0)
                _wait_idle(session)
                _check_status(session)

                try:
                    opened_order = _wait_control(session, OPENED_ORDER_FIELD).Text
                except SapCheckError as exc:
                    raise RowCheckError("SAP ไม่แสดงเลข Order ที่เปิดเพื่อตรวจสอบ") from exc
                if _order_key(opened_order) != expected_order:
                    raise RowCheckError(f"SAP เปิด Order {str(opened_order).strip()} ไม่ตรงกับ {str(order_value).strip()}")

                _wait_control(session, PRODUCTION_DATE_TAB).Select()
                production_field = _wait_control(session, PRODUCTION_DATE_FIELD)
                production_field.Text = production_date
                session.findById("wnd[0]").sendVKey(0)
                _wait_idle(session)
                _accept_production_date_warnings(session, log_path, order_value)
                if _format_date(_wait_control(session, PRODUCTION_DATE_FIELD).Text, workbook.epoch) != production_date:
                    raise RowCheckError("SAP อ่าน Production Date กลับมาไม่ตรงกับไฟล์")

                _wait_control(session, LOADING_DATE_TAB).Select()
                loading_field = _wait_control(session, LOADING_DATE_FIELD)
                loading_field.Text = loading_date
                session.findById("wnd[0]").sendVKey(0)
                _wait_idle(session)
                _check_status(session)
                loading_field = _wait_control(session, LOADING_DATE_FIELD)
                if _format_date(loading_field.Text, workbook.epoch) != loading_date:
                    raise RowCheckError("SAP อ่าน Loading Date กลับมาไม่ตรงกับไฟล์")
                _check_status(session)
                save_message = _save_order(session, order_value)
                _write_mark(sheet, columns, row_number, "Y")
                sheet.cell(row_number, columns["massage"]).value = ""
                success_count += 1
                row_status = "ผ่าน · Save SAP แล้ว"
                _append_log(log_path, f"Sheet1 row {row_number}, Order {str(order_value).strip()}: PASS (status/rpa=Y; saved) · {save_message}")
                logger.info("PPLoadingDate row %s, order=%s: PASS (saved)", row_number, str(order_value).strip())
            except RowSkip as exc:
                message = str(exc)[:1200] or "ข้ามรายการตามเงื่อนไข SAP"
                _write_mark(sheet, columns, row_number, "N")
                sheet.cell(row_number, columns["massage"]).value = "SKIP: " + message
                skipped_count += 1
                row_status = "ข้าม · " + message
                _append_log(log_path, f"Sheet1 row {row_number}, Order {str(order_value).strip() if order_value is not None else ''}: SKIP (status/rpa=N) · {message}")
                logger.info("PPLoadingDate row %s, order=%s: SKIP: %s",
                            row_number, str(order_value).strip() if order_value is not None else "", message)
            except RowCheckError as exc:
                message = str(exc)[:1200] or "SAP ตรวจรายการไม่ผ่าน"
                _write_mark(sheet, columns, row_number, "N")
                sheet.cell(row_number, columns["massage"]).value = "ERROR: " + message
                error_count += 1
                row_status = "ERROR · " + message
                _append_log(log_path, f"Sheet1 row {row_number}, Order {str(order_value).strip() if order_value is not None else ''}: ERROR (status/rpa=N) · {message}")
                logger.info("PPLoadingDate row %s, order=%s: ERROR: %s",
                            row_number, str(order_value).strip() if order_value is not None else "", message)
            except Exception as exc:
                message = str(exc)[:1200] or "ตรวจสถานะ SAP ไม่ได้"
                _write_mark(sheet, columns, row_number, "N")
                sheet.cell(row_number, columns["massage"]).value = "ERROR: " + message
                error_count += 1
                row_status = "ERROR · " + message
                halted = True
                halt_reason = "SAP ตรวจหน้าจอหรือสถานะงานต่อไม่ได้ กรุณาตรวจ Log และ SAP ก่อนเริ่มคิวใหม่"
                _append_log(log_path, f"Sheet1 row {row_number}, Order {str(order_value).strip() if order_value is not None else ''}: ERROR (status/rpa=N) · {message}")
                logger.warning("PPLoadingDate SAP check halted at row %s (%s)", row_number, type(exc).__name__)

            _save_workbook(workbook, workbook_path)
            progress({"type": "progress", "row": row_number, "material": str(order_value or "")[:256],
                      "status": row_status, "success": success_count, "error": error_count,
                      "skipped": skipped_count})
            if halted:
                break

        if not halted and not stopped:
            if stop_event.is_set():
                stopped = True
            else:
                _save_workbook(workbook, workbook_path)
                zpp_included, zpp_excluded = _create_zpppn002_copy(workbook_path, zpp_workbook_path)
                _create_webapp_upload_copy(workbook_path, webapp_workbook_path)
                _append_log(log_path,
                            f"ไฟล์ ZPPPN002: ผ่าน {zpp_included} แถว · ตัด Skip/Error/ไม่ยืนยัน {zpp_excluded} แถว")
                _append_log(log_path, f"ไฟล์ตรวจสอบ ZPPPN002 เก็บไว้ที่ {zpp_workbook_path}")
                _append_log(log_path, "ไฟล์ Webapp: เก็บทุกแถวและเอาคอลัมน์ Massage ออก")
                authorize_profile()
                if zpp_included:
                    progress({"type": "status", "message": f"กำลังรัน ZPPPN002 เฉพาะ {zpp_included} แถวที่ผ่าน"})
                    if len(str(zpp_sap_input_path)) > MAX_ZPP_INPUT_PATH_LENGTH:
                        raise SapCheckError(
                            f"Path สำหรับ ZPPPN002 ยาว {len(str(zpp_sap_input_path))} ตัวอักษร "
                            f"(กำหนดไม่เกิน {MAX_ZPP_INPUT_PATH_LENGTH}); ตรวจสอบ Project Folder"
                        )
                    zpp_sap_input_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(zpp_workbook_path, zpp_sap_input_path)
                    _append_log(log_path,
                                f"คัดลอกไฟล์ ZPPPN002 ไปชื่อสั้นใน data/temp: {zpp_sap_input_path} "
                                f"({len(str(zpp_sap_input_path))} ตัวอักษร)")
                    _run_zpppn002(session, zpp_sap_input_path, log_path)
                    try:
                        zpp_sap_input_path.unlink()
                    except OSError as exc:
                        _append_log(log_path, f"ลบไฟล์ชั่วคราว ZPPPN002 ไม่สำเร็จ: {exc}")
                else:
                    _append_log(log_path, "ไม่มีแถวที่ผ่าน · ข้าม ZPPPN002 และเตรียมส่งเฉพาะผล Y/N กลับ Webapp")
                    progress({"type": "status", "message": "ไม่มีแถวที่ผ่าน · ข้าม ZPPPN002 แล้วส่งผลกลับ Webapp"})
                    _start_co02(session)

    except Exception as exc:
        halted = True
        halt_reason = str(exc)[:1800] or "เริ่มตรวจ SAP ไม่สำเร็จ"
        logger.warning("PPLoadingDate SAP connection/check failed (%s)", type(exc).__name__)
    finally:
        if client is not None:
            closed = False
            if not halted:
                try:
                    closed = client.close_opened_session()
                except Exception:
                    closed = False
            if not closed:
                client.close()
                if not halted:
                    halted = True
                    halt_reason = "ยืนยันการปิด SAP session ของงานไม่ได้ กรุณาตรวจ SAP ก่อนเริ่มคิวใหม่"
            else:
                client.close()
        _save_workbook(workbook, workbook_path)
        workbook.close()

    if stopped:
        progress({"type": "status", "message": "หยุดแล้ว · งานที่ Save สำเร็จแล้วคงอยู่ใน SAP"})
    elif halted:
        progress({"type": "status", "message": halt_reason})
    return success_count, error_count, skipped_count, stopped, halted, halt_reason
