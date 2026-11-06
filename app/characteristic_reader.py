from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook


VALUE_HEADERS = {
    "paper": "Paper",
    "vendor": "Vendor code",
    "raw_paper_vendor": "Vendor code",
    "country_region": "Country code",
    "raw_paper_country": "Country code",
    "edgeband_vendor": "Vendor code",
    "melamine_color": "Melamine Color",
    "hpl_color_code": "HPL Color code",
}


@dataclass
class CharacteristicItem:
    row_number: int
    material: str
    value: str
    error: str = ""


def _ensure_xlsx(path: Path) -> None:
    header = path.read_bytes()[:8]
    if header.startswith(b"\xd0\xcf\x11\xe0"):
        raise ValueError(
            "File is Excel 97-2003/OLE format, not real .xlsx. "
            "Open it in Excel and use Save As > Excel Workbook (*.xlsx)."
        )
    if not header.startswith(b"PK"):
        raise ValueError("File is not a valid .xlsx workbook.")


def _text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def load_characteristics(path: Path, limit: int | None = 5, format_name: str = "paper") -> list[CharacteristicItem]:
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header = _resolve_columns(sheet, format_name)

        items: list[CharacteristicItem] = []
        # Read-only worksheets must be streamed once; individual .cell calls reparse XML.
        rows = sheet.iter_rows(min_row=header.row + 1,
                               max_col=max(header.item_column, header.value_column, header.status_column),
                               values_only=True)
        for row_number, row in enumerate(rows, start=header.row + 1):
            material = _text(row[header.item_column - 1])
            value = _text(row[header.value_column - 1])
            status = _text(row[header.status_column - 1])
            if not material and not value:
                continue
            items.append(
                CharacteristicItem(
                    row_number=row_number,
                    material=material,
                    value=value,
                    error=status,
                )
            )
            if limit is not None and len(items) >= limit:
                break

        return items
    finally:
        workbook.close()


@dataclass(frozen=True)
class CharacteristicColumns:
    row: int
    item_column: int
    value_column: int
    status_column: int


def _resolve_columns(sheet, format_name: str) -> CharacteristicColumns:
    expected_value_header = VALUE_HEADERS.get(format_name, "Paper")

    for row in range(1, min(sheet.max_row, 10) + 1):
        headers: dict[str, int] = {}
        for column in range(1, sheet.max_column + 1):
            header = _text(sheet.cell(row=row, column=column).value)
            if header and header not in headers:
                headers[header] = column

        item_column = headers.get("Item")
        value_column = headers.get(expected_value_header)
        status_column = headers.get("Status")
        if item_column and value_column:
            return CharacteristicColumns(
                row=row,
                item_column=item_column,
                value_column=value_column,
                status_column=status_column or 3,
            )

    raise ValueError(
        f"{expected_value_header} format requires headers: "
        f"Item, {expected_value_header}, Status"
    )


def update_characteristic_errors(path: Path, items: list[CharacteristicItem], format_name: str = "paper") -> None:
    workbook = load_workbook(path)
    sheet = workbook.active
    header = _resolve_columns(sheet, format_name)
    status_column = header.status_column
    sheet.cell(row=header.row, column=status_column, value="Status")

    for item in items:
        sheet.cell(row=item.row_number, column=status_column, value=item.error)

    workbook.save(path)


class CharacteristicStatusWriter:
    def __init__(self, path: Path, format_name: str = "paper"):
        self.path = path
        self.workbook = load_workbook(path)
        self.sheet = self.workbook.active
        header = _resolve_columns(self.sheet, format_name)
        self.status_column = header.status_column
        self.sheet.cell(row=header.row, column=self.status_column, value="Status")

    def set_item_status(self, item: CharacteristicItem) -> None:
        self.sheet.cell(row=item.row_number, column=self.status_column, value=item.error)

    def set_items_status(self, items: list[CharacteristicItem]) -> None:
        for item in items:
            self.set_item_status(item)

    def save(self) -> None:
        self.workbook.save(self.path)

    def close(self) -> None:
        self.workbook.close()
