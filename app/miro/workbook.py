"""Prepare and verify the input, result, and source removal for MIRO."""

from __future__ import annotations

import ctypes
import hashlib
import os
import re
import stat
from ctypes import wintypes
from decimal import Decimal
from pathlib import Path
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText


MAX_DEV_WORKBOOK_BYTES = 16 * 1024 * 1024
HEADERS = ('Billing Document', 'Billing Type', 'Sales Organization', 'Distribution Channel',
           'Billing Date', 'Fiscal Year', 'Net Value', 'Tax Amount', 'Amount THB',
           'Payer Company', 'Baseline Payment Dte', 'Reference Document', 'Document Number',
           'CoCode', 'Fisc Year', 'Error Message')
EXTRA = ('Processing Status', 'AP Invoice Number', 'AP Invoice Year')
EXPORT_HEADERS = (*HEADERS[:13], 'Company Code', 'Fiscal Year', 'Invoicing Party')
EXPORT_OUTPUT_HEADERS = ('Error Message', 'Processing Status')
BAD_ATTRIBUTES = 0x400 | 0x1000 | 0x40000 | 0x400000


def workbook_layout(book, *, prepared=False):
    """Identify the result-column layout from the header row."""
    names = {name.casefold(): name for name in book.sheetnames}
    name = names.get('sheet1') or names.get('data')
    if name is None:
        raise ValueError('Expected sheet1 or Data')
    sheet = book[name]
    headers = next(sheet.iter_rows(min_row=1, max_row=1, min_col=1, max_col=19,
                                   values_only=True), (None,) * 19)
    # Older Data exports include Invoicing Party in P and use two spellings
    # for the company code and AP invoice year.
    legacy_export = (*EXPORT_HEADERS[:13], *HEADERS[13:15], EXPORT_HEADERS[15])
    exported = name.casefold() == 'data' and headers[:16] in (EXPORT_HEADERS, legacy_export)
    if not exported and headers[:16] != HEADERS:
        raise ValueError('Invalid A–P headers')
    outputs = EXPORT_OUTPUT_HEADERS if exported else EXTRA
    if any(actual not in (None, expected) for actual, expected in zip(headers[16:], outputs)):
        raise ValueError('Unexpected MIRO output header')
    if exported:
        if headers[18] is not None:
            raise ValueError('Unexpected column after Processing Status')
        if prepared and headers[16:18] != outputs:
            raise ValueError('Missing Error Message or Processing Status header')
    elif prepared and headers[16] != EXTRA[0]:
        raise ValueError('Missing Processing Status header in Q')
    return sheet, exported


def _write_staged_workbook(book, sheet, staged):
    # openpyxl normally reopens explicit empty strings as None after saving.
    for row in sheet.iter_rows(min_row=2, max_col=len(EXPORT_HEADERS)):
        for cell in row:
            if cell.data_type == 's' and cell.value == '':
                cell.value = CellRichText([''])
    with staged.open('xb') as output:
        book.save(output)
        output.flush()
        os.fsync(output.fileno())


def write_miro_dev_skip(working, reason, *, billing_document, balance=None, expected_hash=None):
    messages = {
        'DELIVERY_NOTE_ITEMS_MISSING': 'ไม่พบรายการของ Delivery Note ใน SAP MIRO',
        'VBRP_NO_MATCH': 'จับคู่ Line Item ระหว่าง VBRP กับ MIRO ไม่ได้ (Sales Doc. + Item)',
        'VBRP_AMBIGUOUS_MATCH': 'พบหลายคู่สำหรับ Line Item ระหว่าง VBRP กับ MIRO (Sales Doc. + Item)',
        'VBRP_LOOKUP_FAILED': 'อ่านรายการ VBRP จาก SE16 ไม่สำเร็จ',
        'VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED': 'ยืนยัน Billing Document หรือสกุลเงิน THB ของ VBRP ไม่ได้',
        'MIRO_PO_REFERENCE_UNVERIFIED': 'อ่าน Purchase Order หรือ Item บน MIRO ไม่ได้สำหรับเทียบกับ VBRP',
        'MIRO_ITEM_ROWS_UNVERIFIED': 'อ่านแถวรายการในตาราง PO Reference ของ MIRO ไม่ได้ครบ',
        'MIRO_LINE_AMOUNT_UNREADABLE': 'อ่านยอด Amount ของรายการใน MIRO ไม่ได้สำหรับเทียบกับ VBRP',
        'MIRO_LINE_AMOUNT_READBACK_MISMATCH': 'ยอดรายการที่อ่านกลับจาก MIRO ไม่ตรงกับ VBRP',
    }
    balance_messages = {
        'MIRO_AMOUNT_NOT_EDITABLE': 'Cannot edit amount and balance = {balance:,.2f} THB',
        'MIRO_AMOUNT_EDITABILITY_UNVERIFIED': 'Cannot verify Amount is editable and balance = {balance:,.2f} THB',
        'MIRO_BALANCE_NONZERO_AFTER_VBRP': 'Balance remains {balance:,.2f} THB after VBRP adjustment',
        'MIRO_BALANCE_NONZERO_VBRP_MATCH': 'Balance remains {balance:,.2f} THB with MIRO amounts matching VBRP',
    }
    if reason in balance_messages:
        if not isinstance(balance, Decimal) or not balance.is_finite() or balance.is_zero():
            raise ValueError('MIRO skip reason requires a verified nonzero balance')
        message = balance_messages[reason].format(balance=balance)
    else:
        message = messages[reason]
    _write_miro_dev_result(working, billing_document, 'SKIPPED', message, expected_hash=expected_hash)
    return message


def write_miro_dev_simulation_pass(working, *, billing_document):
    _write_miro_dev_result(working, billing_document, 'Pass', None)


def write_miro_blocked(working, billing_documents, message):
    _write_miro_dev_result(working, tuple(billing_documents), 'SKIPPED', message)


UNCONFIRMED_POST_MESSAGE = 'อาจ Post แล้ว กรุณาตรวจเลข AP ใน SAP ก่อนทำรายการนี้อีกครั้ง'


def write_miro_posted(working, *, billing_document, document_number, company_code, fiscal_year, recovery_hash=None):
    if (not re.fullmatch(r'[0-9]{10}', document_number) or not re.fullmatch(r'[A-Za-z0-9]{4}', company_code)
            or not re.fullmatch(r'[0-9]{4}', fiscal_year)):
        raise ValueError('Invalid SAP accounting document number, company code or fiscal year')
    _write_miro_dev_result(working, billing_document, 'Pass', None,
                           expected_hash=recovery_hash, posted=(document_number, company_code, fiscal_year))


def _write_miro_dev_result(working, billing_document, status, message, *, expected_hash=None, posted=None):
    """Write the result only to the selected invoice in the working copy."""
    documents = (billing_document,) if isinstance(billing_document, str) else billing_document
    if not documents or not all(isinstance(key, str) and key.strip() for key in documents):
        raise ValueError('MIRO result requires a Billing Document')
    if expected_hash is not None and _hash(working) != expected_hash:
        raise ValueError('MIRO Dev working copy changed before saving')
    view = load_workbook(working, read_only=True, keep_links=False)
    try:
        sheet, exported = workbook_layout(view, prepared=True)
        title = sheet.title
    finally:
        view.close()
    error_col, status_col = (17, 18) if exported else (16, 17)
    staged = working.with_name(f'working.result.{uuid4().hex}.xlsx')
    try:
        book = load_workbook(working, rich_text=True)
        try:
            sheet = book[title]
            columns = (13, 14, 15, error_col, status_col) if exported else range(13, min(sheet.max_column, 19) + 1)
            wanted = set(documents)
            rows = [(number, key) for number, (key,) in enumerate(
                sheet.iter_rows(min_row=2, max_col=1, values_only=True), start=2) if key in wanted]
            if len(rows) != len(documents) or {key for _, key in rows} != wanted:
                raise ValueError('MIRO result requires one unprocessed matching row per invoice')
            for row, _ in rows:
                other_results = [sheet.cell(row, col).value for col in columns if col not in (error_col, status_col)]
                current_result = sheet.cell(row, error_col).value, sheet.cell(row, status_col).value
                if (expected_hash is not None and current_result == (message, status)
                        and posted is None and all(value in ('', None) for value in other_results)):
                    return
                recovering_post = expected_hash is not None and posted is not None
                if (any(value not in ('', None) for value in other_results)
                        or (recovering_post and current_result != (UNCONFIRMED_POST_MESSAGE, 'SKIPPED'))
                        or (not recovering_post and any(value not in ('', None) for value in current_result))):
                    raise ValueError('MIRO result requires an unprocessed matching invoice')
                if posted is not None:
                    for column, value in enumerate(posted, start=13):
                        sheet.cell(row, column, value)
                if message is not None or recovering_post:
                    sheet.cell(row, error_col).value = message
                sheet.cell(row, status_col, status)
            _write_staged_workbook(book, sheet, staged)
        finally:
            book.close()
        saved = load_workbook(staged, read_only=True, keep_links=False)
        try:
            sheet, _ = workbook_layout(saved, prepared=True)
            verified = set()
            for values in sheet.iter_rows(min_row=2, max_col=status_col, values_only=True):
                if values[0] not in wanted:
                    continue
                saved_error = values[error_col - 1]
                error_matches = saved_error in ('', None) if message is None else saved_error == message
                if (not error_matches or values[status_col - 1] != status
                        or (posted is not None and values[12:15] != posted)):
                    raise ValueError('MIRO result could not be verified')
                verified.add(values[0])
            if verified != wanted:
                raise ValueError('MIRO result is missing after saving')
        finally:
            saved.close()
        if expected_hash is not None and _hash(working) != expected_hash:
            raise ValueError('MIRO Dev working copy changed before saving')
        staged.replace(working)
    finally:
        staged.unlink(missing_ok=True)


WORKBOOK_ATTRIBUTE_REASONS = (
    (0x400, 'REPARSE_POINT'),
    (0x1000, 'OFFLINE'),
    (0x40000, 'RECALL_ON_OPEN'),
    (0x400000, 'RECALL_ON_DATA_ACCESS'),
)


class LiveMiroBlocked(RuntimeError):
    """Sanitized, fail-closed live-run blocker; never includes invoice values."""


def workbook_problem(exc):
    code, _, detail = str(exc).partition(':')
    if code == 'WORKBOOK_PATH_UNSAFE_OR_NOT_LOCAL' and detail.rsplit(':', 1)[-1] in (
            'OFFLINE', 'RECALL_ON_OPEN', 'RECALL_ON_DATA_ACCESS'):
        return 'OneDrive ยังดาวน์โหลดไฟล์ต้นทางไม่ครบ · ตรวจ Always keep on this device ที่โฟลเดอร์ Input'
    return {
        'WORKBOOK_UNAVAILABLE': 'ไม่พบ STOInvoice.xlsx ใน Source Folder หรือเปิดไฟล์ไม่ได้',
        'MIRO_DEV_WORKBOOK_CHANGED_OR_UNAVAILABLE': 'STOInvoice.xlsx เปลี่ยนหลังเพิ่มเข้าคิวหรือถูกล็อก · ตรวจไฟล์แล้วเพิ่มงานใหม่',
        'WORKBOOK_SCHEMA_OR_CONTENT_INVALID': 'หัวคอลัมน์หรือ Billing Document ใน STOInvoice.xlsx ไม่ถูกต้อง',
        'MIRO_DEV_EXISTING_OUTCOME_REQUIRES_REVIEW': 'ไม่พบใบที่ยังไม่มีผลใน STOInvoice.xlsx',
    }.get(code, str(exc))


def parse_workbook(path, *, include_existing_status=False, prepared=True):
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet, exported = workbook_layout(book, prepared=prepared)
        status_index = 17 if exported else 16
        rows, seen = [], set()
        width = max(sheet.max_column or 0, status_index + 1)
        for values in sheet.iter_rows(min_row=2, max_col=width, values_only=True):
            if not any(v is not None for v in values):
                continue
            key = values[0]
            if not isinstance(key, str) or not key.strip() or key != key.strip() or key in seen:
                raise ValueError('Blank, non-text or duplicate Billing Document')
            seen.add(key)
            status = values[status_index]
            if not include_existing_status and status not in (None, ''):
                # Existing outcomes need reconciliation; never infer from M–P.
                raise ValueError('Existing processing status requires review')
            if exported:
                if any(value is not None for value in values[18:]):
                    raise ValueError('Unexpected data after Processing Status')
                # The export has two Fiscal Year headers. F is the source
                # year and O (mapped here to Fisc Year) is the AP invoice year.
                row = dict(zip(HEADERS[:15], values[:15]))
                row['Invoicing Party'] = values[15]
                row['Error Message'] = values[16]
            else:
                row = dict(zip(HEADERS, values[:16]))
            if include_existing_status:
                row['Processing Status'] = status
                if not exported:
                    row.update(zip(EXTRA[1:], values[17:19]))
            rows.append(row)
        if not rows:
            raise ValueError('No invoice rows')
        return rows
    finally:
        book.close()


def _directory(value, roots):
    if os.name != 'nt' or not isinstance(value, str) or not value or '\x00' in value:
        raise ValueError('A supported absolute Windows folder is required')
    # Do not normalize traversal away or accept UNC, device, drive-relative,
    # alternate-stream or Win32 ambiguous trailing-dot/space paths.
    value = value.replace('/', '\\')
    if not re.match(r'^[A-Za-z]:\\', value) or value.startswith('\\\\'):
        raise ValueError('A local absolute Windows folder is required')
    parts = value[3:].split('\\')
    if any(p in ('.', '..') or ':' in p or p.endswith((' ', '.')) for p in parts if p):
        raise ValueError('Unsafe folder path')
    path = Path(value)
    def under(root):
        return os.path.commonpath((os.path.normcase(str(root)), os.path.normcase(str(path)))) == os.path.normcase(str(root))
    try:
        if not any(under(root) for root in roots):
            raise ValueError('Folder is outside approved roots')
    except ValueError:
        raise ValueError('Folder is outside approved roots') from None
    # Reject junctions and all reparse points at every existing path component.
    try:
        for component in reversed((path, *path.parents)):
            st = component.lstat()
            if component.is_symlink() or not hasattr(st, 'st_file_attributes') or st.st_file_attributes & BAD_ATTRIBUTES:
                raise ValueError('Folder contains an unsafe or unavailable component')
            if not component.is_dir():
                raise ValueError('Folder does not exist')
    except OSError:
        raise ValueError('Folder does not exist or is unavailable') from None
    return path

def _hash(path):
    digest = hashlib.sha256()
    with path.open('rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()

def _validate(path, *, prepared=False):
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        try:
            sheet, exported = workbook_layout(book, prepared=prepared)
        except ValueError:
            return False
        missing_outputs = tuple(i for i in (16, 17) if sheet.cell(1, i + 1).value is None) if exported else ()
        seen = set()
        width = max(sheet.max_column or 0, 18) if exported else sheet.max_column
        for row in sheet.iter_rows(min_row=2, max_col=width, values_only=True):
            if not any(v is not None for v in row):
                continue
            if exported and (any(row[i] not in (None, '') for i in missing_outputs)
                             or any(v is not None for v in row[18:])):
                return False
            key = row[0]
            if not isinstance(key, str) or not key.strip() or key in seen:
                return False
            seen.add(key)
        return bool(seen)
    finally:
        book.close()

def prepare_working_output_headers(working):
    """Add missing output headers to the working copy only."""
    book = load_workbook(working, read_only=True, data_only=False, keep_links=False)
    try:
        sheet, exported = workbook_layout(book)
        headers = EXPORT_OUTPUT_HEADERS if exported else EXTRA[:1]
        missing = [(column, header) for column, header in enumerate(headers, 17)
                   if sheet.cell(1, column).value is None]
        if not exported and missing and any(
            status not in (None, '') for (status,) in sheet.iter_rows(min_row=2, min_col=17, max_col=17,
                                                                    values_only=True)
        ):
            raise ValueError('Processing status column already contains data without its header')
        title = sheet.title
    finally:
        book.close()
    if not missing:
        return None

    # Write a separate file first so an interrupted save cannot truncate the copy.
    staged = working.with_name('working.preparing.xlsx')
    book = load_workbook(working, rich_text=True)
    try:
        sheet = book[title]
        for column, header in missing:
            sheet.cell(1, column, header)
        _write_staged_workbook(book, sheet, staged)
    finally:
        book.close()
    if not _validate(staged, prepared=True):
        raise ValueError('Prepared working copy could not be validated')
    evidence = _hash(staged), staged.stat().st_size
    staged.replace(working)
    return evidence

def _mark_source_for_deletion(handle):
    disposition = wintypes.BOOL(True)
    fn = ctypes.windll.kernel32.SetFileInformationByHandle
    fn.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
    fn.restype = wintypes.BOOL
    if not fn(int(handle), 4, ctypes.byref(disposition), ctypes.sizeof(disposition)):
        code = ctypes.windll.kernel32.GetLastError()
        error = OSError('Source removal failed')
        error.winerror = code
        raise error

def _check_workbook_attributes(info, component: str) -> None:
    if stat.S_ISLNK(info.st_mode):
        raise LiveMiroBlocked(f'WORKBOOK_PATH_UNSAFE_OR_NOT_LOCAL:{component}:SYMLINK')
    unsafe = getattr(info, 'st_file_attributes', 0) & BAD_ATTRIBUTES
    if unsafe:
        reason = next((name for flag, name in WORKBOOK_ATTRIBUTE_REASONS if unsafe & flag), 'UNSAFE_ATTRIBUTES')
        raise LiveMiroBlocked(f'WORKBOOK_PATH_UNSAFE_OR_NOT_LOCAL:{component}:{reason}')


def _safe_workbook(path: str | Path, *, approved_root) -> Path:
    root = approved_root
    candidate = Path(path)
    if not candidate.is_absolute():
        candidate = root / candidate
    if '..' in candidate.parts:
        raise LiveMiroBlocked('WORKBOOK_PATH_UNSAFE_OR_NOT_LOCAL:PATH:PARENT_TRAVERSAL')
    if not candidate.is_relative_to(root):
        raise LiveMiroBlocked('WORKBOOK_OUTSIDE_APPROVED_PROJECT')
    try:
        # Reject unsafe ancestors before probing children through them.
        folders = {candidate.parent: 'SOURCE_FOLDER'}
        for part in reversed(candidate.parents):
            _check_workbook_attributes(part.lstat(), folders.get(part, 'PARENT_FOLDER'))
        _check_workbook_attributes(candidate.lstat(), 'SOURCE_FILE')
        resolved = candidate.resolve(strict=True)
        if (not resolved.is_relative_to(root) or not resolved.is_file()
                or resolved.name.casefold() != 'stoinvoice.xlsx'):
            raise LiveMiroBlocked('WORKBOOK_OUTSIDE_APPROVED_PROJECT')
        if resolved.lstat().st_nlink != 1:
            raise LiveMiroBlocked('WORKBOOK_LINK_COUNT_INVALID')
        return resolved
    except LiveMiroBlocked:
        raise
    except (OSError, RuntimeError, ValueError):
        raise LiveMiroBlocked('WORKBOOK_UNAVAILABLE') from None


def _folder(value, approved_root):
    import win32con
    import win32file

    if not isinstance(value, str) or not value:
        raise ValueError('Enter both Source Folder and Destination Folder')
    entered = Path(value)
    if (not re.fullmatch(r'[A-Za-z]:\\', entered.anchor) or entered == Path(entered.anchor)
            or win32file.GetDriveType(entered.anchor) != win32con.DRIVE_FIXED):
        raise ValueError('Enter an existing folder on a local fixed drive')
    root = approved_root if approved_root is not None else entered
    checked = _directory(value, (root,))
    resolved = checked.resolve(strict=True)
    if resolved != checked or not resolved.is_relative_to(root):
        raise ValueError('Folder does not resolve to the entered path')
    return resolved

def validate_folders(saved):
    if saved is None:
        raise LiveMiroBlocked('MIRO_DEV_COPY_FOLDERS_NOT_CONFIGURED')
    source = _folder(saved['source_folder'], None)
    destination = _folder(saved['destination_folder'], None)
    if source.is_relative_to(destination) or destination.is_relative_to(source):
        raise ValueError('Source and destination must not overlap')
    return source, destination


def source_path(source_folder):
    folder = Path(source_folder)
    return _safe_workbook(folder / 'STOInvoice.xlsx', approved_root=folder)


def _read_configured_workbook(path, *, with_identity=False, remove_if=None):
    import win32con
    import win32file

    try:
        flags = 0x200000 | 0x100000  # OPEN_REPARSE_POINT | OPEN_NO_RECALL
        access, share = win32con.GENERIC_READ, win32con.FILE_SHARE_READ
        if remove_if is not None:
            access |= win32con.DELETE
            share = 0  # Keep the checked file protected from writers and renames until deletion.
        handle = win32file.CreateFile(str(path), access, share, None,
                                      win32con.OPEN_EXISTING, flags, None)
        try:
            before = win32file.GetFileInformationByHandle(handle)
            size = (before[5] << 32) | before[6]
            opened = win32file.GetFinalPathNameByHandle(handle, 0).removeprefix('\\\\?\\')
            if (before[0] & BAD_ATTRIBUTES or before[7] != 1 or not 0 < size <= MAX_DEV_WORKBOOK_BYTES
                    or Path(opened) != path):
                raise LiveMiroBlocked('WORKBOOK_PATH_UNSAFE_OR_NOT_LOCAL:SOURCE_FILE:HANDLE_MISMATCH')
            result, payload = win32file.ReadFile(handle, size)
            after = win32file.GetFileInformationByHandle(handle)
            if result != 0 or len(payload) != size or before[3:] != after[3:] or after[0] & BAD_ATTRIBUTES:
                raise LiveMiroBlocked('MIRO_DEV_WORKBOOK_CHANGED_OR_UNAVAILABLE')
            # Exclude access time, which may change after a read.
            identity = after[1:2] + after[3:]
            if remove_if is not None:
                if (identity, hashlib.sha256(payload).hexdigest()) != remove_if:
                    raise LiveMiroBlocked('MIRO_SOURCE_CHANGED_DURING_RUN')
                _mark_source_for_deletion(handle)
            return (payload, identity) if with_identity else payload
        finally:
            handle.Close()
    except (OSError, win32file.error):
        raise LiveMiroBlocked('MIRO_DEV_WORKBOOK_CHANGED_OR_UNAVAILABLE') from None
