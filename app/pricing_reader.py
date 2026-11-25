"""VK11 data only: never execute workbook macros or use SAP's Status column."""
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
ZPD6_FORMAT = "zpd6"
ZPDI_FORMAT = "zpdi"
ZPDA_FORMAT = "zpda"
ZPDI_KEYS = ("price_group", "customer_group", "product_type", "product_category", "emission", "color_group")
ZPL1_FORMAT = "zpl1"
ZPL1_MFB_FORMAT = "zpl1_mfb"
ZPL3_FORMAT = "zpl3"
ZPL3_MFB_FORMAT = "zpl3_mfb"
ZPL3_MATERIAL_FORMAT = "zpl3_material"
MFB_KEYS = ("product_type", "product_category", "emission", "thickness", "width", "length", "color_group", "special")
MFB_FORMATS = frozenset({ZPL1_MFB_FORMAT, ZPL3_MFB_FORMAT})
HPL_FORMATS = frozenset({ZPL1_FORMAT, ZPL3_FORMAT})
ZPL1_KEYS = ("product_type", "hpl_plate", "hpl_thickness", "hpl_width", "hpl_length", "hpl_color_group")
ZPL3_HPL_KEYS = ("product_type", "hpl_pf_grade", "hpl_plate", "hpl_thickness", "hpl_width", "hpl_length", "hpl_color_group", "special")
COMPOSITE_FORMATS = HPL_FORMATS | MFB_FORMATS | {ZPDI_FORMAT}
SHEET_NAME = "ZP02_Upload"
ZPD6_SHEET = "ZPD6 - Cust - Ref"
PRICING_SHEETS = {PRICING_FORMAT: SHEET_NAME, ZPD6_FORMAT: ZPD6_SHEET, ZPL1_FORMAT: "ZPL1", ZPL3_FORMAT: "adjust HPL", ZPL3_MFB_FORMAT: "adjust MFB"}
PRICING_SHEETS[ZPL1_MFB_FORMAT] = "ZPL1"
PRICING_SHEETS[ZPDI_FORMAT] = "ZPDI"
PRICING_SHEETS[ZPDA_FORMAT] = "ZPDA"
PRICING_SHEETS[ZPL3_MATERIAL_FORMAT] = "ZPL3-material"
HEADER_ROWS = {PRICING_FORMAT: 3, ZPD6_FORMAT: 3, ZPL1_FORMAT: 10, ZPL3_FORMAT: 3, ZPL3_MFB_FORMAT: 3}
HEADER_ROWS[ZPL1_MFB_FORMAT] = 10
HEADER_ROWS[ZPDI_FORMAT] = 10
HEADER_ROWS[ZPDA_FORMAT] = 10
HEADER_ROWS[ZPL3_MATERIAL_FORMAT] = 1
INPUT_HEADERS = ("Material", "Amount", "Currency", "Per", "UoM", "Valid From", "Valid To")
PRICING_HEADERS = {
    ZPL3_MATERIAL_FORMAT: ("Material", "Amount", "Valid From", "Valid To"),
    ZPDA_FORMAT: ("Material", "Amount", "Valid From", "Valid To"),
    ZPDI_FORMAT: ("Price_G", "Cust_G", "Pro_Type", "Pro_Cat", "Emission", "Color_G", "Amount", "Valid_From", "Valid_To"),
    ZPL1_MFB_FORMAT: ("PROD_TYPE", "PROD_CAT", "EMISSION", "THICKNESS", "WIDTH_FT", "LENGTH_FT", "COLORGRP", "AMOUNT", "Valid_From", "Valid_To"),
    PRICING_FORMAT: INPUT_HEADERS, ZPD6_FORMAT: ("Ref.", "amount", "valid from", "valid to"),
    ZPL1_FORMAT: ("Product Type", "HPL Plate", "HPL Thickness", "HPL Width (Ft.)", "HPL Length (Ft.)",
                  "HPL Color Grp", "Condition Amount", "Condition currency", "Valid From", "Valid To"),
}
OPTIONAL_HEADERS = {ZPD6_FORMAT: ("Proc. Stat", "unit")}
PRICING_FORMATS = frozenset(PRICING_SHEETS)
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
    format_name: str = PRICING_FORMAT
    processing_status: str = ""
    unit: str = ""
    product_type: str = ""
    hpl_plate: str = ""
    hpl_thickness: str = ""
    hpl_width: str = ""
    hpl_length: str = ""
    hpl_color_group: str = ""
    calculation_type: str = ""
    product_category: str = ""
    emission: str = ""
    thickness: str = ""
    width: str = ""
    length: str = ""
    color_group: str = ""
    special: str = ""
    price_group: str = ""
    customer_group: str = ""
    agent: str = ""
    hpl_pf_grade: str = ""

    @property
    def display_identifier(self):
        if self.format_name == ZPDI_FORMAT:
            return " / ".join(getattr(self, name) for name in ZPDI_KEYS)
        if self.format_name in MFB_FORMATS:
            fields = MFB_KEYS if self.format_name == ZPL3_MFB_FORMAT else MFB_KEYS[:-1]
            return " / ".join(getattr(self, name) for name in fields if getattr(self, name))
        if self.format_name in HPL_FORMATS:
            fields = ZPL3_HPL_KEYS if self.format_name == ZPL3_FORMAT else ZPL1_KEYS
            return " / ".join(getattr(self, name) for name in fields if getattr(self, name))
        return self.reference if self.format_name == ZPD6_FORMAT else self.material

    def fingerprint(self) -> str:
        values = [getattr(self, key) for key in (
            "customer", "reference", "material", "amount", "currency", "per", "uom", "valid_from", "valid_to"
        )]
        # Preserve fingerprints of existing ZP02 results; other conditions are separate.
        if self.format_name != PRICING_FORMAT:
            values = [self.format_name, self.processing_status, self.unit, *values]
        if self.format_name in HPL_FORMATS:
            values.extend(getattr(self, name) for name in ZPL1_KEYS)
        if self.format_name == ZPL3_FORMAT:
            values.extend(["HPL-Cust/Your Ref./Prd.Type/Plate/Thick/W/L/ColGrp/SPC",
                           self.hpl_pf_grade, self.special, self.calculation_type])
        if self.format_name == ZPL3_MFB_FORMAT:
            values.extend([*(getattr(self, name) for name in MFB_KEYS), self.calculation_type])
        if self.format_name == ZPL1_MFB_FORMAT:
            values.extend(getattr(self, name) for name in MFB_KEYS[:-1])
        if self.format_name == ZPDI_FORMAT:
            values.extend([*(getattr(self, name) for name in ZPDI_KEYS), self.calculation_type])
        if self.format_name == ZPDA_FORMAT:
            # Bind results to the new access key; old Agent-based Success files
            # must be reviewed instead of being treated as the same condition.
            values.extend(["Customer/Material", self.calculation_type])
        return hashlib.sha256(json.dumps(values, ensure_ascii=False).encode("utf-8")).hexdigest()

    def already_saved(self) -> bool:
        return self.upload_status.casefold() == "success" and self.saved_fingerprint == self.fingerprint()

    def requires_review(self) -> bool:
        status = self.upload_status.casefold()
        return status in {"processing", "review required"} or (
            status == "success" and not self.already_saved()
        )


def _sheet(workbook, format_name=PRICING_FORMAT):
    if format_name == ZPL3_MATERIAL_FORMAT:
        from app.zpl3_material_reader import material_sheet
        return material_sheet(workbook)
    name = PRICING_SHEETS[format_name]
    if name not in workbook.sheetnames:
        raise ValueError(f"{format_name.upper()} requires sheet: {name}")
    return workbook[name]


def _columns(sheet, format_name=PRICING_FORMAT):
    if format_name == ZPL3_MATERIAL_FORMAT:
        from app.zpl3_material_reader import material_columns
        return material_columns(sheet)
    if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
        from app.zpl3_pricing_reader import zpl3_columns
        return zpl3_columns(sheet, format_name)
    required = PRICING_HEADERS[format_name]
    names = {name.casefold(): name for name in (*required, *OPTIONAL_HEADERS.get(format_name, ()), *OUTPUT_HEADERS)}
    columns = {}
    header_row = HEADER_ROWS[format_name]
    for cell in next(sheet.iter_rows(min_row=header_row, max_row=header_row)):
        name = names.get(_text(cell.value).casefold())
        if name is not None:
            if name in columns:
                raise ValueError(f"Duplicate {format_name.upper()} header: {name}")
            columns[name] = cell.column
    missing = [name for name in required if name not in columns]
    if missing:
        raise ValueError(f"{format_name.upper()} row {header_row} requires headers: " + ", ".join(missing))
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


def load_pricing(path: Path, limit: int | None = None, *, format_name=PRICING_FORMAT) -> list[PricingItem]:
    if format_name == ZPL3_MATERIAL_FORMAT:
        from app.zpl3_material_reader import load_zpl3_material
        return load_zpl3_material(path, limit=limit)
    if format_name == ZPDA_FORMAT:
        from app.zpda_pricing_reader import load_zpda
        return load_zpda(path, limit=limit)
    if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
        from app.zpl3_pricing_reader import load_zpl3
        return load_zpl3(path, limit=limit, format_name=format_name)
    if format_name in {ZPL1_FORMAT, ZPL1_MFB_FORMAT, ZPDI_FORMAT}:
        from app.zpl1_pricing_reader import load_zpl1
        return load_zpl1(path, limit=limit, format_name=format_name)
    if format_name == ZPD6_FORMAT:
        from app.zpd6_pricing_reader import load_zpd6
        return load_zpd6(path, limit=limit)
    if format_name != PRICING_FORMAT:
        raise ValueError("Sales Pricing format ไม่ถูกต้อง")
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
    def __init__(self, source: Path, output: Path, *, format_name=PRICING_FORMAT):
        # Export data/styles as .xlsx. VBA, embedded buttons and external links are not executed or retained.
        self.workbook = load_workbook(source, keep_vba=False, keep_links=False)
        self.path = output
        try:
            self.sheet = _sheet(self.workbook, format_name)
            self.columns = _columns(self.sheet, format_name)
            if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
                from app.zpl3_pricing_reader import freeze_zpl3_inputs
                freeze_zpl3_inputs(source, self.sheet, format_name)
            for name in OUTPUT_HEADERS:
                if name not in self.columns:
                    self.columns[name] = self.sheet.max_column + 1
                    self.sheet.cell(HEADER_ROWS[format_name], self.columns[name], name)
            self.workbook.active = self.workbook.sheetnames.index(self.sheet.title)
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
