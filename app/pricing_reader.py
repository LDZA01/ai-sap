"""ZP02 data only: never execute workbook macros or use SAP's Status column."""
from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import _ensure_xlsx, _text
from app.info_record_reader import _identifier

PRICING_FORMAT = "zp02"
SHEET_NAME = "ZP02_Upload"
INPUT_HEADERS = ("Material", "Amount", "Currency", "Per", "UoM", "Valid From", "Valid To")
OUTPUT_HEADERS = ("Upload Status", "Upload Message", "Upload Fingerprint")


@dataclass
class PricingItem:
    row_number: int
    customer: str
    reference: str
    material: str
    amount: str
    currency: str
    per: str
    uom: str
    valid_from: str
    valid_to: str
    upload_status: str = ""
    upload_message: str = ""
    saved_fingerprint: str = ""

    def fingerprint(self) -> str:
        values = [getattr(self, key) for key in (
            "customer", "reference", "material", "amount", "currency", "per", "uom", "valid_from", "valid_to"
        )]
        return hashlib.sha256(json.dumps(values, ensure_ascii=False).encode("utf-8")).hexdigest()

    def already_saved(self) -> bool:
        return self.upload_status.casefold() == "success" and self.saved_fingerprint == self.fingerprint()

    def requires_review(self) -> bool:
        status = self.upload_status.casefold()
        return status in {"processing", "review required"} or (
            status == "success" and not self.already_saved()
        )


def _sheet(workbook):
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"ZP02 requires sheet: {SHEET_NAME}")
    return workbook[SHEET_NAME]


def _columns(sheet):
    columns = {}
    for cell in next(sheet.iter_rows(min_row=3, max_row=3)):
        name = _text(cell.value)
        if name in (*INPUT_HEADERS, *OUTPUT_HEADERS):
            if name in columns:
                raise ValueError(f"Duplicate ZP02 header: {name}")
            columns[name] = cell.column
    missing = [name for name in INPUT_HEADERS if name not in columns]
    if missing:
        raise ValueError("ZP02 row 3 requires headers: " + ", ".join(missing))
    return columns


def _number(cell, name, row_number, *, positive_integer=False):
    try:
        if cell.data_type == "e" or isinstance(cell.value, bool):
            raise ValueError()
        number = Decimal(_text(cell.value))
        if not number.is_finite() or number < 0:
            raise ValueError()
        if positive_integer and (number <= 0 or number != number.to_integral_value()):
            raise ValueError()
    except (InvalidOperation, ValueError):
        rule = "a positive integer" if positive_integer else "a finite number >= 0"
        raise ValueError(f"Row {row_number}: {name} must be {rule}") from None
    result = format(number, "f")
    return result.rstrip("0").rstrip(".") if "." in result else result


def _date(cell, name, row_number):
    value = cell.value
    if isinstance(value, (datetime, date)):
        return value.date() if isinstance(value, datetime) else value
    for pattern in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(_text(value), pattern).date()
        except ValueError:
            pass
    raise ValueError(f"Row {row_number}: {name} must be an Excel date or DD.MM.YYYY")


def load_pricing(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = _sheet(workbook)
        # Fixed header cells are part of the supplied ZP02 layout.
        header_rows = list(sheet.iter_rows(max_row=2, max_col=2))
        if [_text(row[0].value).casefold() for row in header_rows] != ["customer", "reference"]:
            raise ValueError("ZP02 requires Customer in A1 and Reference in A2")
        if any(row[1].data_type in {"e", "f"} or isinstance(row[1].value, bool) for row in header_rows):
            raise ValueError("ZP02 Customer/Reference must be values, not formulas or Excel errors; use Paste Values")
        customer, reference = (_identifier(row[1]) for row in header_rows)
        if not customer or not reference:
            raise ValueError("ZP02 requires Customer in B1 and Reference in B2")
        columns = _columns(sheet)
        items = []
        periods = {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=4, max_col=max(columns.values())), 4):
            cells = {name: row[index - 1] for name, index in columns.items()}
            if not any(_text(cells[name].value) for name in INPUT_HEADERS):
                continue
            for name in INPUT_HEADERS:
                if cells[name].data_type == "f":
                    raise ValueError(f"Row {row_number}: {name} must be a value, not a formula; use Paste Values")
                if cells[name].data_type == "e" or isinstance(cells[name].value, bool) or not _text(cells[name].value):
                    raise ValueError(f"Row {row_number}: missing/invalid {name}")
            start, end = (_date(cells[name], name, row_number) for name in ("Valid From", "Valid To"))
            if start > end:
                raise ValueError(f"Row {row_number}: Valid From must not be after Valid To")
            material = _identifier(cells["Material"])
            periods.setdefault(material.casefold(), []).append((start, end, row_number))
            output = lambda name: _text(cells[name].value) if name in cells else ""
            items.append(PricingItem(
                row_number, customer, reference, material,
                _number(cells["Amount"], "Amount", row_number),
                _identifier(cells["Currency"]).upper(),
                _number(cells["Per"], "Per", row_number, positive_integer=True),
                _identifier(cells["UoM"]).upper(),
                f"{start.day:02}.{start.month:02}.{start.year:04}",
                f"{end.day:02}.{end.month:02}.{end.year:04}",
                output("Upload Status"), output("Upload Message"), output("Upload Fingerprint"),
            ))
            if limit is not None and len(items) >= limit:
                break
        for material, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZP02 validity for {material}")
        return items
    finally:
        workbook.close()


class PricingStatusWriter:
    def __init__(self, source: Path, output: Path):
        # Export data/styles as .xlsx. VBA, embedded buttons and external links are not executed or retained.
        self.workbook = load_workbook(source, keep_vba=False, keep_links=False)
        self.path = output
        try:
            self.sheet = _sheet(self.workbook)
            self.columns = _columns(self.sheet)
            for name in OUTPUT_HEADERS:
                if name not in self.columns:
                    self.columns[name] = self.sheet.max_column + 1
                    self.sheet.cell(3, self.columns[name], name)
            self.workbook.active = self.workbook.sheetnames.index(SHEET_NAME)
        except Exception:
            self.workbook.close()
            raise

    def set_item_status(self, item: PricingItem):
        for name, value in zip(OUTPUT_HEADERS, (item.upload_status, item.upload_message, item.saved_fingerprint)):
            self.sheet.cell(item.row_number, self.columns[name], value)

    def save(self):
        self.workbook.save(self.path)

    def close(self):
        self.workbook.close()
