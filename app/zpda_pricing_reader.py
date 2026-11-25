"""ZPDA Customer/Material data; workbook macros are never executed."""
from pathlib import Path

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    PricingItem, ZPDA_FORMAT, PRICING_HEADERS, _columns, _date, _ensure_xlsx,
    _number, _sheet, _text,
)


def load_zpda(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = _sheet(book, ZPDA_FORMAT)
        for row, label, allowed in ((2, "Tcode", {"vk11", "/nvk11"}),
                                    (3, "Condition Type", {"zpda"})):
            if (_text(sheet.cell(row, 1).value).casefold() != label.casefold()
                    or _text(sheet.cell(row, 2).value).casefold() not in allowed):
                raise ValueError(f"ZPDA requires {label} in A{row} and {'VK11' if row == 2 else 'ZPDA'} in B{row}")
        headers = {}
        # Old Agent cells are not part of Customer/Material and are not consumed.
        for row, label, field in ((4, "Customer No.", "customer"),):
            cell = sheet.cell(row, 2)
            if (_text(sheet.cell(row, 1).value).casefold() != label.casefold()
                    or cell.data_type in {"e", "f"} or isinstance(cell.value, bool)
                    or not _identifier(cell)):
                raise ValueError(f"ZPDA requires {label} in A{row} and a valid value in B{row}; use Paste Values")
            headers[field] = _identifier(cell)
        columns = _columns(sheet, ZPDA_FORMAT)
        required = PRICING_HEADERS[ZPDA_FORMAT]
        items, periods = [], {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=11, max_col=max(columns.values())), 11):
            cells = {name: row[column-1] for name, column in columns.items()}
            if not any(_text(cells[name].value) for name in required):
                continue
            for name in required:
                cell = cells[name]
                if cell.data_type in {"e", "f"} or isinstance(cell.value, bool) or not _text(cell.value):
                    raise ValueError(f"Row {row_number}: missing/invalid {name}; use values, not formulas")
            start, end = (_date(cells[name], name, row_number) for name in ("Valid From", "Valid To"))
            if start > end:
                raise ValueError(f"Row {row_number}: Valid From must not be after Valid To")
            material = _identifier(cells["Material"])
            key = material.casefold()
            if key.isdecimal():
                key = key.lstrip("0") or "0"
            periods.setdefault(key, []).append((start, end, row_number))
            def output(name):
                return _text(cells[name].value) if name in cells else ""
            items.append(PricingItem(
                row_number=row_number, reference="", material=material,
                amount=_number(cells["Amount"], "Amount", row_number), currency="", per="", uom="",
                unit="%", calculation_type="A", format_name=ZPDA_FORMAT,
                valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                upload_status=output("Upload Status"), upload_message=output("Upload Message"),
                saved_fingerprint=output("Upload Fingerprint"), **headers,
            ))
            if limit is not None and len(items) >= limit:
                break
        for key, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZPDA validity for {key}")
            if len(ordered) > 1:
                raise ValueError(f"Rows {', '.join(str(period[2]) for period in ordered)}: same ZPDA key appears more than once; SAP locks this key even for separate validity periods. Use separate tasks")
        return items
    finally:
        book.close()
