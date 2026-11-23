"""ZPL3 HPL keys from adjust HPL only, using Excel's saved formula results."""
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    OUTPUT_HEADERS, PricingItem, ZPL3_FORMAT, ZPL1_KEYS, _date, _ensure_xlsx,
    _number, _sheet, _text,
)

# A:D is the user's lookup helper area. Only F:X supplies SAP data.
ZPL3_COLUMNS = {
    "Prd.type": 6, "HPL PF Grade": 7, "HPL plate": 8, "thickness": 9,
    "width": 10, "length": 11, "color group": 12, "special": 16,
    "amount": 17, "Currency": 18, "Per": 19, "UoM": 20,
    "Calculation Type": 21, "valid from": 23, "valid to": 24,
}
REQUIRED_HEADERS = ("Prd.type", "HPL plate", "thickness", "width", "length",
                    "color group", "amount", "valid from", "valid to")
KEY_HEADERS = REQUIRED_HEADERS[:6]


def zpl3_columns(sheet):
    header = next(sheet.iter_rows(min_row=3, max_row=3, max_col=max(24, sheet.max_column)))
    for name in REQUIRED_HEADERS:
        column = ZPL3_COLUMNS[name]
        if _text(header[column-1].value).casefold() != name.casefold():
            raise ValueError(f"ZPL3 adjust HPL: expected {name} at column {column}, row 3")
    # These headings are blank in the original workbook, but named in our template.
    for name in ("HPL PF Grade", "special", "Currency", "Per", "UoM", "Calculation Type"):
        actual = _text(header[ZPL3_COLUMNS[name]-1].value)
        if actual and actual.casefold() != name.casefold():
            raise ValueError(f"ZPL3 adjust HPL: unexpected header for {name}: {actual}")
    columns = dict(ZPL3_COLUMNS)
    outputs = {name.casefold(): name for name in OUTPUT_HEADERS}
    for column, cell in enumerate(header[24:], 25):
        name = outputs.get(_text(cell.value).casefold())
        if name:
            if name in columns:
                raise ValueError(f"Duplicate ZPL3 header: {name}")
            columns[name] = column
    return columns


def load_zpl3(path: Path, limit: int | None = None) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    formulas = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        values = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            source, sheet = _sheet(formulas, ZPL3_FORMAT), _sheet(values, ZPL3_FORMAT)
            columns = zpl3_columns(source)
            maximum = max(columns.values())
            items, periods = [], {}
            for row_number, (raw, row) in enumerate(zip(
                source.iter_rows(min_row=4, max_col=maximum),
                sheet.iter_rows(min_row=4, max_col=maximum),
            ), 4):
                if not any(_text(raw[column-1].value) for column in ZPL3_COLUMNS.values()):
                    continue
                cells = {name: row[column-1] for name, column in columns.items()}
                for name, column in ZPL3_COLUMNS.items():
                    cell = cells[name]
                    if raw[column-1].data_type == "f" and cell.value is None:
                        raise ValueError(f"Row {row_number}: {name} has no saved formula result; recalculate and Save in Excel, or Paste Values")
                    if cell.data_type == "e" or isinstance(cell.value, bool):
                        raise ValueError(f"Row {row_number}: invalid {name}; recalculate and Save in Excel, or Paste Values")
                    if name in REQUIRED_HEADERS and not _text(cell.value):
                        raise ValueError(f"Row {row_number}: missing {name}")
                if _identifier(cells["HPL PF Grade"]) not in {"", "0"} or _text(cells["special"].value):
                    raise ValueError(f"Row {row_number}: this HPL Key Combination does not include PF Grade or Special; use PF Grade 0/blank and leave Special blank")
                # The supplied script uses THB, 1 PC; reject conflicting input.
                currency = _identifier(cells["Currency"]).upper() or "THB"
                uom = _identifier(cells["UoM"]).upper() or "PC"
                per = _number(cells["Per"], "Per", row_number, positive_integer=True) if _text(cells["Per"].value) else "1"
                calculation_type = _identifier(cells["Calculation Type"]).upper()
                if (currency, per, uom) != ("THB", "1", "PC") or calculation_type not in {"", "C"}:
                    raise ValueError(f"Row {row_number}: ZPL3 requires THB / 1 PC and Calculation Type C or blank")
                codes = dict(zip(ZPL1_KEYS, (_identifier(cells[name]) for name in KEY_HEADERS)))
                for name, field in (("width", "hpl_width"), ("length", "hpl_length")):
                    codes[field] = _number(cells[name], name, row_number)
                    if Decimal(codes[field]) <= 0:
                        raise ValueError(f"Row {row_number}: {name} must be greater than 0")
                start, end = (_date(cells[name], name, row_number) for name in ("valid from", "valid to"))
                if start > end:
                    raise ValueError(f"Row {row_number}: valid from must not be after valid to")
                key = tuple(codes[name].casefold() for name in ZPL1_KEYS)
                periods.setdefault(key, []).append((start, end, row_number))
                def output(name):
                    return _text(cells[name].value) if name in cells else ""
                items.append(PricingItem(
                    row_number=row_number, customer="", reference="", material="",
                    amount=_number(cells["amount"], "amount", row_number), currency=currency, per=per, uom=uom,
                    valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                    valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                    format_name=ZPL3_FORMAT, calculation_type=calculation_type, **codes,
                    upload_status=output("Upload Status"), upload_message=output("Upload Message"),
                    saved_fingerprint=output("Upload Fingerprint"),
                ))
                if limit is not None and len(items) >= limit:
                    break
            for key, intervals in periods.items():
                ordered = sorted(intervals)
                for previous, current in zip(ordered, ordered[1:]):
                    if current[0] <= previous[1]:
                        raise ValueError(f"Rows {previous[2]} and {current[2]}: overlapping ZPL3 validity for {' / '.join(key)}")
            return items
        finally:
            values.close()
    finally:
        formulas.close()


def freeze_zpl3_inputs(source: Path, sheet):
    """Keep consumed formula results as values in the output, so reupload works.

    openpyxl cannot preserve formula caches. The original file stays untouched.
    Lookup/helper sheets are not used to evaluate any formulas.
    """
    book = load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        cached = _sheet(book, ZPL3_FORMAT)
        for row_number, row in enumerate(cached.iter_rows(min_row=4, max_col=24), 4):
            for column in ZPL3_COLUMNS.values():
                target, value = sheet.cell(row_number, column), row[column-1]
                if target.data_type == "f" and value.value is not None and value.data_type != "e" and not isinstance(value.value, bool):
                    target.value = value.value
                    target.data_type = value.data_type
    finally:
        book.close()
