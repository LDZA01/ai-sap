"""ZPD6: one Customer per file, one Your Reference and percentage per row."""
from pathlib import Path

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    PricingItem, ZPD6_FORMAT, PRICING_HEADERS, _columns, _date, _ensure_xlsx,
    _number, _sheet, _text,
)


def load_zpd6(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = _sheet(workbook, ZPD6_FORMAT)
        header = list(sheet.iter_rows(max_row=1, max_col=2))[0]
        if _text(header[0].value).casefold() != "customer":
            raise ValueError("ZPD6 requires Customer in A1 and its value in B1")
        if header[1].data_type in {"e", "f"} or isinstance(header[1].value, bool):
            raise ValueError("ZPD6 Customer must be a value, not a formula or Excel error; use Paste Values")
        customer = _identifier(header[1])
        if not customer:
            raise ValueError("ZPD6 requires Customer in B1")
        columns = _columns(sheet, ZPD6_FORMAT)
        items, periods = [], {}
        for row_number, row in enumerate(sheet.iter_rows(min_row=4, max_col=max(columns.values())), 4):
            cells = {name: row[column-1] for name, column in columns.items()}
            if not any(_text(cells[name].value) for name in PRICING_HEADERS[ZPD6_FORMAT]):
                continue
            for name in (*PRICING_HEADERS[ZPD6_FORMAT], "Proc. Stat", "unit"):
                cell = cells.get(name)
                if cell is None:
                    continue
                if cell.data_type in {"e", "f"} or isinstance(cell.value, bool):
                    raise ValueError(f"Row {row_number}: {name} must be a value; use Paste Values")
                if name in PRICING_HEADERS[ZPD6_FORMAT] and not _text(cell.value):
                    raise ValueError(f"Row {row_number}: missing {name}")
            unit = _text(cells["unit"].value) if "unit" in cells else ""
            if unit not in {"", "%"}:
                raise ValueError(f"Row {row_number}: ZPD6 unit must be % or blank")
            start, end = (_date(cells[name], name, row_number) for name in ("valid from", "valid to"))
            if start > end:
                raise ValueError(f"Row {row_number}: valid from must not be after valid to")
            reference = _identifier(cells["Ref."])
            periods.setdefault(reference.casefold(), []).append((start, end, row_number))
            output = lambda name: _text(cells[name].value) if name in cells else ""
            items.append(PricingItem(
                row_number=row_number, customer=customer, reference=reference, material="",
                amount=_number(cells["amount"], "amount", row_number), currency="", per="", uom="",
                valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                upload_status=output("Upload Status"), upload_message=output("Upload Message"),
                saved_fingerprint=output("Upload Fingerprint"), format_name=ZPD6_FORMAT,
                processing_status=_identifier(cells["Proc. Stat"]) if "Proc. Stat" in cells else "", unit="%",
            ))
            if limit is not None and len(items) >= limit:
                break
        for reference, intervals in periods.items():
            ordered = sorted(intervals)
            for previous, current in zip(ordered, ordered[1:]):
                if current[0] <= previous[1]:
                    raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZPD6 validity for {reference}")
        return items
    finally:
        workbook.close()
