from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import _ensure_xlsx, _text


INFO_RECORD_FORMAT = "info_record_tolerance"
REQUIRED_HEADERS = (
    "Info Rec.", "Material", "Supplier", "POrg", "Plnt",
    "New Overdel. Tol.", "New Underdel. Tol.",
)


@dataclass
class InfoRecordItem:
    row_number: int
    info_record: str
    material: str
    supplier: str
    purchasing_org: str
    plant: str
    overdelivery: str
    underdelivery: str
    error: str = ""
    tax_code: str = ""


@dataclass(frozen=True)
class InfoRecordColumns:
    row: int
    columns: dict[str, int]
    status_column: int


def _resolve_columns(sheet) -> InfoRecordColumns:
    # Stream the header once instead of reparsing a read-only sheet for every cell.
    for row_number, row in enumerate(sheet.iter_rows(max_row=min(sheet.max_row, 10), values_only=True), 1):
        headers: dict[str, int] = {}
        duplicates = set()
        for column, value in enumerate(row, 1):
            name = _text(value)
            if name in headers:
                duplicates.add(name)
            if name:
                headers[name] = column
        if all(name in headers for name in REQUIRED_HEADERS):
            ambiguous = duplicates.intersection((*REQUIRED_HEADERS, "Tax Code", "Status"))
            if ambiguous:
                raise ValueError("Duplicate Info Record headers: " + ", ".join(sorted(ambiguous)))
            return InfoRecordColumns(row_number, headers, headers.get("Status") or sheet.max_column + 1)
    raise ValueError("Info Record - Tolerance requires headers: " + ", ".join(REQUIRED_HEADERS))


def _identifier(cell) -> str:
    value = cell.value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = Decimal(str(value))
        if number.is_finite() and number == number.to_integral_value():
            text = format(number.to_integral_value(), "f")
            if re.fullmatch(r"0+", cell.number_format or "") and number >= 0:
                text = text.zfill(len(cell.number_format))
            return text
    return _text(value)


def _tolerance(cell, header: str, row_number: int) -> str:
    value = cell.value
    text = _text(value)
    if not text or isinstance(value, bool):
        raise ValueError(f"Row {row_number}: {header} must contain a number (0 is allowed)")
    explicit_percent = text.endswith("%")
    try:
        number = Decimal(text[:-1].strip() if explicit_percent else text)
    except InvalidOperation as exc:
        raise ValueError(f"Row {row_number}: {header} is not a number: {text}") from exc
    if not number.is_finite() or number < 0:
        raise ValueError(f"Row {row_number}: {header} must be a finite, non-negative number")
    # A numeric Excel cell displayed as 5% contains 0.05; SAP expects 5.
    if isinstance(value, (int, float)) and "%" in (cell.number_format or ""):
        number *= 100
    result = format(number, "f")
    return result.rstrip("0").rstrip(".") if "." in result else result


def load_info_records(path: Path, limit: int | None = None) -> list[InfoRecordItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header = _resolve_columns(sheet)
        items = []
        max_column = max(header.columns[name] for name in REQUIRED_HEADERS)
        tax_code_column = header.columns.get("Tax Code")
        if tax_code_column is not None:
            max_column = max(max_column, tax_code_column)
        if "Status" in header.columns:
            max_column = max(max_column, header.status_column)
        for row_number, row in enumerate(sheet.iter_rows(min_row=header.row + 1, max_col=max_column), header.row + 1):
            cells = {name: row[header.columns[name] - 1] for name in REQUIRED_HEADERS}
            tax_code = _identifier(row[tax_code_column - 1]) if tax_code_column is not None else ""
            if all(not _text(cell.value) for cell in cells.values()) and not tax_code:
                continue
            identifiers = {name: _identifier(cells[name]) for name in REQUIRED_HEADERS[:5]}
            missing = [name for name, value in identifiers.items() if name != "Plnt" and not value]
            if missing:
                raise ValueError(f"Row {row_number}: missing " + ", ".join(missing))
            items.append(InfoRecordItem(
                row_number, identifiers["Info Rec."], identifiers["Material"],
                identifiers["Supplier"], identifiers["POrg"], identifiers["Plnt"],
                _tolerance(cells["New Overdel. Tol."], "New Overdel. Tol.", row_number),
                _tolerance(cells["New Underdel. Tol."], "New Underdel. Tol.", row_number),
                _text(row[header.status_column - 1].value) if "Status" in header.columns else "",
                tax_code=tax_code,
            ))
            if limit is not None and len(items) >= limit:
                break
        return items
    finally:
        workbook.close()


class InfoRecordStatusWriter:
    def __init__(self, path: Path, *, resolve_columns=_resolve_columns):
        self.path = path
        self.workbook = load_workbook(path)
        try:
            self.sheet = self.workbook.active
            header = resolve_columns(self.sheet)
            self.status_column = header.status_column
            self.sheet.cell(header.row, self.status_column, "Status")
        except Exception:
            self.workbook.close()
            raise

    def set_item_status(self, item: InfoRecordItem) -> None:
        self.sheet.cell(item.row_number, self.status_column, item.error)

    def save(self) -> None:
        self.workbook.save(self.path)

    def close(self) -> None:
        self.workbook.close()
