"""Read row-10 VK11 layouts as data; never execute macros or workbook Tcode."""
from pathlib import Path
from decimal import Decimal

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    PricingItem, ZPL1_FORMAT, ZPL1_MFB_FORMAT, ZPDI_FORMAT, ZPDI_KEYS, ZPL1_KEYS, MFB_KEYS, PRICING_HEADERS, _columns, _date,
    _ensure_xlsx, _number, _sheet, _text,
)


def load_zpl1(path: Path, limit: int | None = None, *, format_name=ZPL1_FORMAT) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        mfb = format_name == ZPL1_MFB_FORMAT
        zpdi = format_name == ZPDI_FORMAT
        condition = "ZPDI" if zpdi else "ZPL1"
        key_fields = ZPDI_KEYS if zpdi else MFB_KEYS[:-1] if mfb else ZPL1_KEYS
        sheet = _sheet(book, format_name)
        header = list(sheet.iter_rows(max_row=3, max_col=2))
        for row, label, allowed in ((2, "Tcode", {"vk11", "/nvk11"}),
                                    (3, "Condition Type", {condition.casefold()})):
            left, right = header[row-1]
            if (_text(left.value).casefold() != label.casefold()
                    or _text(right.value).casefold() not in allowed):
                raise ValueError(f"{condition} requires {label} in A{row} and {'VK11' if row == 2 else condition} in B{row}")
        columns = _columns(sheet, format_name)
        required = PRICING_HEADERS[format_name]
        items, periods = [], {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=11, max_col=max(columns.values())), 11):
            cells = {name: row[column-1] for name, column in columns.items()}
            if not any(_text(cells[name].value) for name in required):
                continue
            for name in required:
                cell = cells[name]
                if cell.data_type in {"e", "f"} or isinstance(cell.value, bool) or not _text(cell.value):
                    raise ValueError(f"Row {row_number}: missing/invalid {name}; use values, not formulas")
            codes = dict(zip(key_fields, (_identifier(cells[name]) for name in required[:len(key_fields)])))
            # Width and length are numeric key fields; pass plain decimals to SAP.
            dimensions = (("WIDTH_FT", "width"), ("LENGTH_FT", "length")) if mfb else (("HPL Width (Ft.)", "hpl_width"), ("HPL Length (Ft.)", "hpl_length"))
            if zpdi:
                dimensions = ()
            for name, field in dimensions:
                codes[field] = _number(cells[name], name, row_number)
                if Decimal(codes[field]) <= 0:
                    raise ValueError(f"Row {row_number}: {name} must be greater than 0")
            date_headers = ("Valid_From", "Valid_To") if mfb or zpdi else ("Valid From", "Valid To")
            start, end = (_date(cells[name], name, row_number) for name in date_headers)
            if start > end:
                raise ValueError(f"Row {row_number}: Valid From must not be after Valid To")
            key = tuple(codes[name].casefold() for name in key_fields)
            periods.setdefault(key, []).append((start, end, row_number))
            def output(name):
                return _text(cells[name].value) if name in cells else ""
            amount_header = "Amount" if zpdi else "AMOUNT" if mfb else "Condition Amount"
            items.append(PricingItem(
                row_number=row_number, customer="", reference="", material="",
                amount=_number(cells[amount_header], amount_header, row_number),
                currency="" if zpdi else "THB" if mfb else _identifier(cells["Condition currency"]).upper(),
                per="" if zpdi else "1", uom="" if zpdi else "PC",
                unit="%" if zpdi else "", calculation_type="A" if zpdi else "",
                valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                upload_status=output("Upload Status"), upload_message=output("Upload Message"),
                saved_fingerprint=output("Upload Fingerprint"), format_name=format_name, **codes,
            ))
            if limit is not None and len(items) >= limit:
                break
        for key, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping {condition} validity for {' / '.join(key)}")
            if mfb and len(ordered) > 1:
                raise ValueError(f"Rows {', '.join(str(period[2]) for period in ordered)}: same ZPL1 product/category key appears more than once; SAP locks this key even for separate validity periods. Use separate tasks")
            if zpdi and len(ordered) > 1:
                raise ValueError(f"Rows {', '.join(str(period[2]) for period in ordered)}: same ZPDI key appears more than once; SAP locks this key even for separate validity periods. Use separate tasks")
        return items
    finally:
        book.close()
