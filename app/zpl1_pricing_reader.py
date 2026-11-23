"""Read the supplied HPL layout as data; never execute its macro or Tcode."""
from pathlib import Path
from decimal import Decimal

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    PricingItem, ZPL1_FORMAT, ZPL1_KEYS, PRICING_HEADERS, _columns, _date,
    _ensure_xlsx, _number, _sheet, _text,
)


def load_zpl1(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = _sheet(book, ZPL1_FORMAT)
        header = list(sheet.iter_rows(max_row=3, max_col=2))
        for row, label, allowed in ((2, "Tcode", {"vk11", "/nvk11"}),
                                    (3, "Condition Type", {"zpl1"})):
            left, right = header[row-1]
            if (_text(left.value).casefold() != label.casefold()
                    or _text(right.value).casefold() not in allowed):
                raise ValueError(f"ZPL1 requires {label} in A{row} and {'VK11' if row == 2 else 'ZPL1'} in B{row}")
        columns = _columns(sheet, ZPL1_FORMAT)
        required = PRICING_HEADERS[ZPL1_FORMAT]
        items, periods = [], {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=11, max_col=max(columns.values())), 11):
            cells = {name: row[column-1] for name, column in columns.items()}
            if not any(_text(cells[name].value) for name in required):
                continue
            for name in required:
                cell = cells[name]
                if cell.data_type in {"e", "f"} or isinstance(cell.value, bool) or not _text(cell.value):
                    raise ValueError(f"Row {row_number}: missing/invalid {name}; use values, not formulas")
            codes = dict(zip(ZPL1_KEYS, (_identifier(cells[name]) for name in required[:6])))
            # Width and length are numeric key fields; pass plain decimals to SAP.
            for name, field in (("HPL Width (Ft.)", "hpl_width"), ("HPL Length (Ft.)", "hpl_length")):
                codes[field] = _number(cells[name], name, row_number)
                if Decimal(codes[field]) <= 0:
                    raise ValueError(f"Row {row_number}: {name} must be greater than 0")
            start, end = (_date(cells[name], name, row_number) for name in ("Valid From", "Valid To"))
            if start > end:
                raise ValueError(f"Row {row_number}: Valid From must not be after Valid To")
            key = tuple(codes[name].casefold() for name in ZPL1_KEYS)
            periods.setdefault(key, []).append((start, end, row_number))
            def output(name):
                return _text(cells[name].value) if name in cells else ""
            items.append(PricingItem(
                row_number=row_number, customer="", reference="", material="",
                amount=_number(cells["Condition Amount"], "Condition Amount", row_number),
                currency=_identifier(cells["Condition currency"]).upper(), per="1", uom="PC",
                valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                upload_status=output("Upload Status"), upload_message=output("Upload Message"),
                saved_fingerprint=output("Upload Fingerprint"), format_name=ZPL1_FORMAT, **codes,
            ))
            if limit is not None and len(items) >= limit:
                break
        for key, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZPL1 validity for {' / '.join(key)}")
        return items
    finally:
        book.close()
