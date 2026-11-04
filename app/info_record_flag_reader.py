from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import _ensure_xlsx, _text
from app.info_record_reader import InfoRecordColumns, InfoRecordStatusWriter, _identifier


INFO_RECORD_FLAG_FORMAT = "info_record_flag"
REQUIRED_HEADERS = ("Info Rec.", "Material")
OPTIONAL_HEADERS = ("Supplier", "POrg", "Plnt")


@dataclass
class InfoRecordFlagItem:
    row_number: int
    info_record: str
    material: str
    supplier: str = ""
    purchasing_org: str = ""
    plant: str = ""
    error: str = ""


def _resolve_columns(sheet) -> InfoRecordColumns:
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
            ambiguous = duplicates.intersection((*REQUIRED_HEADERS, *OPTIONAL_HEADERS, "Status"))
            if ambiguous:
                raise ValueError("Duplicate Info Record - Flag headers: " + ", ".join(sorted(ambiguous)))
            return InfoRecordColumns(row_number, headers, headers.get("Status") or sheet.max_column + 1)
    raise ValueError("Info Record - Flag requires headers: " + ", ".join(REQUIRED_HEADERS))


def load_info_record_flags(path: Path, limit: int | None = None) -> list[InfoRecordFlagItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header = _resolve_columns(sheet)
        names = (*REQUIRED_HEADERS, *OPTIONAL_HEADERS)
        max_column = max(header.columns[name] for name in (*names, "Status") if name in header.columns)
        items = []
        for row_number, row in enumerate(sheet.iter_rows(min_row=header.row + 1, max_col=max_column), header.row + 1):
            values = {name: _identifier(row[header.columns[name] - 1]) if name in header.columns else "" for name in names}
            if not any(values.values()):
                continue
            missing = [name for name in REQUIRED_HEADERS if not values[name]]
            if missing:
                raise ValueError(f"Row {row_number}: missing " + ", ".join(missing))
            items.append(InfoRecordFlagItem(
                row_number, values["Info Rec."], values["Material"], values["Supplier"],
                values["POrg"], values["Plnt"],
                _text(row[header.status_column - 1].value) if "Status" in header.columns else "",
            ))
            if limit is not None and len(items) >= limit:
                break
        return items
    finally:
        workbook.close()


class InfoRecordFlagStatusWriter(InfoRecordStatusWriter):
    def __init__(self, path: Path):
        super().__init__(path, resolve_columns=_resolve_columns)
