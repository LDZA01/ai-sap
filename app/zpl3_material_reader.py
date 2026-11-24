"""ZPL3 Material fast-entry input, with no Customer or Reference header."""
import re
from pathlib import Path

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    OUTPUT_HEADERS, PRICING_HEADERS, PricingItem, ZPL3_MATERIAL_FORMAT,
    _date, _ensure_xlsx, _number, _text,
)


def material_sheet(book):
    matches = [name for name in book.sheetnames
               if re.fullmatch(r"zpl3[- ]material(?: \(\d+\))?", name.strip(), re.IGNORECASE)]
    if len(matches) != 1:
        raise ValueError("ZPL3 Material requires exactly one sheet named ZPL3-material (an Excel copy suffix is allowed)")
    return book[matches[0]]


def material_columns(sheet):
    required = PRICING_HEADERS[ZPL3_MATERIAL_FORMAT]
    names = {name.casefold(): name for name in (*required, "Unit", "Per", "UoM", "proc.stat", "calculate", "scale", *OUTPUT_HEADERS)}
    names["currency"] = "Unit"
    columns = {}
    for cell in next(sheet.iter_rows(min_row=1, max_row=1)):
        name = names.get(_text(cell.value).casefold())
        if name:
            if name in columns:
                raise ValueError(f"Duplicate ZPL3 Material header: {name}")
            columns[name] = cell.column
    missing = [name for name in required if name not in columns]
    if missing:
        raise ValueError("ZPL3 Material row 1 requires headers: " + ", ".join(missing))
    return columns


def load_zpl3_material(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = material_sheet(book)
        columns = material_columns(sheet)
        required = PRICING_HEADERS[ZPL3_MATERIAL_FORMAT]
        inputs = [name for name in columns if name not in OUTPUT_HEADERS]
        items, periods = [], {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=2, max_col=max(columns.values())), 2):
            cells = {name: row[col-1] for name, col in columns.items()}
            if not any(_text(cells[name].value) for name in inputs):
                continue
            for name in inputs:
                cell = cells[name]
                if cell.data_type in {"e", "f"} or isinstance(cell.value, bool):
                    raise ValueError(f"Row {row_number}: invalid {name}; use Paste Values, not formulas or Excel errors")
                if name in required and not _text(cell.value):
                    raise ValueError(f"Row {row_number}: missing {name}")
            def value(name):
                return _identifier(cells[name]) if name in cells else ""
            for name in ("proc.stat", "scale"):
                if value(name):
                    raise ValueError(f"Row {row_number}: {name} is not supported by this Material upload; leave blank")
            currency, uom = value("Unit").upper() or "THB", value("UoM").upper() or "PC"
            per = _number(cells["Per"], "Per", row_number, positive_integer=True) if value("Per") else "1"
            if (currency, per, uom) != ("THB", "1", "PC") or value("calculate").upper() not in {"", "C"}:
                raise ValueError(f"Row {row_number}: ZPL3 Material requires THB / 1 PC and calculation C or blank")
            start, end = (_date(cells[name], name, row_number) for name in ("Valid From", "Valid To"))
            if start > end:
                raise ValueError(f"Row {row_number}: Valid From must not be after Valid To")
            material = value("Material")
            key = material.casefold()
            if key.isdecimal():
                key = key.lstrip("0") or "0"
            periods.setdefault(key, []).append((start, end, row_number))
            items.append(PricingItem(
                row_number=row_number, customer="", reference="", material=material,
                amount=_number(cells["Amount"], "Amount", row_number), currency=currency, per=per, uom=uom,
                valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                format_name=ZPL3_MATERIAL_FORMAT,
                upload_status=value("Upload Status"), upload_message=value("Upload Message"),
                saved_fingerprint=value("Upload Fingerprint"),
            ))
            if limit is not None and len(items) >= limit:
                break
        for key, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZPL3 Material validity for {key}")
            if len(ordered) > 1:
                raise ValueError(f"Rows {', '.join(str(p[2]) for p in ordered)}: same ZPL3 Material key appears more than once; use separate tasks")
        return items
    finally:
        book.close()
