"""ZPL3 HPL/MFB layouts, using saved formula results from the selected sheet."""
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

from app.info_record_reader import _identifier
from app.pricing_reader import (
    OUTPUT_HEADERS, PricingItem, ZPL3_FORMAT, ZPL3_MFB_FORMAT, MFB_KEYS, ZPL3_HPL_KEYS, _date, _ensure_xlsx,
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
HPL_KEY_HEADERS = ("Prd.type", "HPL PF Grade", "HPL plate", "thickness", "width", "length", "color group", "special")
MFB_COLUMNS = {name: column for name, column in ZPL3_COLUMNS.items() if name not in {"HPL PF Grade", "HPL plate"}}
MFB_COLUMNS.update({"Prd.cat": 7, "emission": 8})
MFB_KEY_HEADERS = ("Prd.type", "Prd.cat", "emission", "thickness", "width", "length", "color group", "special")


def _compact_layout(sheet):
    # Original helper columns may also have Prd.type at A3; F3 identifies
    # their actual SAP input area and takes precedence over that helper label.
    return (_text(sheet.cell(3, 1).value).casefold() == "prd.type"
            and _text(sheet.cell(3, 6).value).casefold() != "prd.type")


def zpl3_columns(sheet, format_name=ZPL3_FORMAT):
    mfb = format_name == ZPL3_MFB_FORMAT
    input_columns = MFB_COLUMNS if mfb else ZPL3_COLUMNS
    required = (*MFB_KEY_HEADERS, "amount", "valid from", "valid to") if mfb else REQUIRED_HEADERS
    header = next(sheet.iter_rows(min_row=3, max_row=3, max_col=max(24, sheet.max_column)))
    if _compact_layout(sheet):
        # Download templates start at A; original XLSM layouts still use F:X.
        names = {name.casefold(): name for name in (*input_columns, *OUTPUT_HEADERS)}
        columns = {}
        for index, cell in enumerate(header, 1):
            name = names.get(_text(cell.value).casefold())
            if name:
                if name in columns:
                    raise ValueError(f"Duplicate ZPL3 header: {name}")
                columns[name] = index
        missing = [name for name in required if name not in columns]
        if missing:
            raise ValueError("ZPL3 row 3 requires headers: " + ", ".join(missing))
        return columns
    for name in required:
        column = input_columns[name]
        if _text(header[column-1].value).casefold() != name.casefold():
            raise ValueError(f"ZPL3 {sheet.title}: expected {name} at column {column}, row 3")
    # These headings are blank in the original workbook, but named in our template.
    optional = ("Currency", "Per", "UoM", "Calculation Type") if mfb else ("HPL PF Grade", "special", "Currency", "Per", "UoM", "Calculation Type")
    for name in optional:
        actual = _text(header[input_columns[name]-1].value)
        if actual and actual.casefold() != name.casefold():
            raise ValueError(f"ZPL3 {sheet.title}: unexpected header for {name}: {actual}")
    columns = dict(input_columns)
    outputs = {name.casefold(): name for name in OUTPUT_HEADERS}
    for column, cell in enumerate(header[24:], 25):
        name = outputs.get(_text(cell.value).casefold())
        if name:
            if name in columns:
                raise ValueError(f"Duplicate ZPL3 header: {name}")
            columns[name] = column
    return columns


def load_zpl3(path: Path, limit: int | None = None, *, format_name=ZPL3_FORMAT) -> list[PricingItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    formulas = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        values = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            mfb = format_name == ZPL3_MFB_FORMAT
            source, sheet = _sheet(formulas, format_name), _sheet(values, format_name)
            input_columns = MFB_COLUMNS if mfb else ZPL3_COLUMNS
            columns = zpl3_columns(source, format_name)
            compact = _compact_layout(source)
            input_columns = {name: columns[name] for name in input_columns if name in columns}
            required = (*MFB_KEY_HEADERS[:-1], "amount", "valid from", "valid to") if mfb else REQUIRED_HEADERS
            key_fields = MFB_KEYS if mfb else ZPL3_HPL_KEYS
            key_headers = MFB_KEY_HEADERS if mfb else HPL_KEY_HEADERS
            customer = reference = ""
            if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
                first = 1 if compact else 6
                raw_header = list(source.iter_rows(max_row=2, min_col=first, max_col=first+1))
                saved_header = list(sheet.iter_rows(max_row=2, min_col=first, max_col=first+1))
                for index, label in enumerate(("Customer", "Ref")):
                    cell = saved_header[index][1]
                    if (_text(raw_header[index][0].value).casefold() != label.casefold()
                            or cell.data_type == "e" or isinstance(cell.value, bool) or not _text(cell.value)):
                        raise ValueError(f"ZPL3 {sheet.title} requires {label} at {'B' if compact else 'G'}{index+1}; recalculate and Save or Paste Values")
                customer, reference = (_identifier(row[1]) for row in saved_header)
            maximum = max(columns.values())
            items, periods = [], {}
            for row_number, (raw, row) in enumerate(zip(
                source.iter_rows(min_row=4, max_col=maximum),
                sheet.iter_rows(min_row=4, max_col=maximum),
            ), 4):
                if not any(_text(raw[column-1].value) for column in input_columns.values()):
                    continue
                # Unfilled original template rows have VLOOKUP errors and defaults,
                # but no helper input or price. Never skip a partially entered record.
                if (mfb and not compact and not any(_text(c.value) for c in raw[:4]) and not _text(raw[16].value)
                        and not _text(raw[15].value)
                        and all(not _text(raw[j].value) or (raw[j].data_type == "f" and
                            (row[j].value is None or row[j].data_type == "e")) for j in range(5,9))):
                    continue
                cells = {name: row[column-1] for name, column in columns.items()}
                for name in ("HPL PF Grade", "special", "Currency", "Per", "UoM", "Calculation Type"):
                    cells.setdefault(name, SimpleNamespace(value=None, data_type="n", number_format="General"))
                for name, column in input_columns.items():
                    cell = cells[name]
                    if raw[column-1].data_type == "f" and cell.value is None:
                        raise ValueError(f"Row {row_number}: {name} has no saved formula result; recalculate and Save in Excel, or Paste Values")
                    if cell.data_type == "e" or isinstance(cell.value, bool):
                        raise ValueError(f"Row {row_number}: invalid {name}; recalculate and Save in Excel, or Paste Values")
                    if name in required and not _text(cell.value):
                        raise ValueError(f"Row {row_number}: missing {name}")
                # The supplied script uses THB, 1 PC; reject conflicting input.
                currency = _identifier(cells["Currency"]).upper() or "THB"
                uom = _identifier(cells["UoM"]).upper() or "PC"
                per = _number(cells["Per"], "Per", row_number, positive_integer=True) if _text(cells["Per"].value) else "1"
                calculation_type = _identifier(cells["Calculation Type"]).upper()
                if (currency, per, uom) != ("THB", "1", "PC") or calculation_type not in {"", "C"}:
                    raise ValueError(f"Row {row_number}: ZPL3 requires THB / 1 PC and Calculation Type C or blank")
                codes = dict(zip(key_fields, (_identifier(cells[name]) for name in key_headers)))
                if not mfb:
                    codes["hpl_pf_grade"] = codes["hpl_pf_grade"] or "0"
                for name, field in (("width", "width" if mfb else "hpl_width"), ("length", "length" if mfb else "hpl_length")):
                    codes[field] = _number(cells[name], name, row_number)
                    if Decimal(codes[field]) <= 0:
                        raise ValueError(f"Row {row_number}: {name} must be greater than 0")
                start, end = (_date(cells[name], name, row_number) for name in ("valid from", "valid to"))
                if start > end:
                    raise ValueError(f"Row {row_number}: valid from must not be after valid to")
                key = tuple(codes[name].casefold() for name in key_fields)
                periods.setdefault(key, []).append((start, end, row_number))
                def output(name):
                    return _text(cells[name].value) if name in cells else ""
                items.append(PricingItem(
                    row_number=row_number, customer=customer, reference=reference, material="",
                    amount=_number(cells["amount"], "amount", row_number), currency=currency, per=per, uom=uom,
                    valid_from=f"{start.day:02}.{start.month:02}.{start.year:04}",
                    valid_to=f"{end.day:02}.{end.month:02}.{end.year:04}",
                    format_name=format_name, calculation_type=calculation_type, **codes,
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
                if mfb and len(ordered) > 1:
                    raise ValueError(f"Rows {', '.join(str(period[2]) for period in ordered)}: same MFB key appears more than once; SAP locks this key even for separate validity periods. Use separate tasks")
            return items
        finally:
            values.close()
    finally:
        formulas.close()


def freeze_zpl3_inputs(source: Path, sheet, format_name=ZPL3_FORMAT):
    """Keep consumed formula results as values in the output, so reupload works.

    openpyxl cannot preserve formula caches. The original file stays untouched.
    Lookup/helper sheets are not used to evaluate any formulas.
    """
    book = load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        cached = _sheet(book, format_name)
        columns = zpl3_columns(sheet, format_name)
        names = MFB_COLUMNS if format_name == ZPL3_MFB_FORMAT else ZPL3_COLUMNS
        input_columns = {name: columns[name] for name in names if name in columns}
        if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
            letter = "B" if _compact_layout(sheet) else "G"
            for coordinate in (f"{letter}1", f"{letter}2"):
                if sheet[coordinate].data_type == "f" and cached[coordinate].value is not None and cached[coordinate].data_type != "e":
                    sheet[coordinate].value = cached[coordinate].value
                    sheet[coordinate].data_type = cached[coordinate].data_type
        for row_number, row in enumerate(cached.iter_rows(min_row=4, max_col=max(input_columns.values())), 4):
            for column in input_columns.values():
                target, value = sheet.cell(row_number, column), row[column-1]
                if target.data_type == "f" and value.value is not None and value.data_type != "e" and not isinstance(value.value, bool):
                    target.value = value.value
                    target.data_type = value.data_type
    finally:
        book.close()
