from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import _ensure_xlsx, _text
from app.info_record_reader import _identifier


MIN_MAX_STOCK_FORMAT = "min_max_stock"
REQUIRED_HEADERS = ("Material", "Plant", "Min", "Max")


@dataclass
class MinMaxStockItem:
    row_number: int
    material: str
    plant: str
    minimum: str
    maximum: str
    error: str = ""


@dataclass(frozen=True)
class MinMaxStockColumns:
    row: int
    columns: dict[str, int]
    status_column: int


def _resolve_columns(sheet) -> MinMaxStockColumns:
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
            ambiguous = duplicates.intersection((*REQUIRED_HEADERS, "Status"))
            if ambiguous:
                raise ValueError("Duplicate Min-Max Stock headers: " + ", ".join(sorted(ambiguous)))
            return MinMaxStockColumns(row_number, headers, headers.get("Status") or sheet.max_column + 1)
    raise ValueError("Min-Max Stock requires headers: " + ", ".join(REQUIRED_HEADERS))


def _quantity(cell, header: str, row_number: int) -> str:
    text = _text(cell.value)
    if not text or isinstance(cell.value, bool):
        raise ValueError(f"Row {row_number}: {header} must contain a number (0 is allowed)")
    try:
        number = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Row {row_number}: {header} is not a number: {text}") from exc
    if not number.is_finite() or number < 0:
        raise ValueError(f"Row {row_number}: {header} must be a finite, non-negative number")
    if not number:
        return "0"
    result = format(number, "f")
    return result.rstrip("0").rstrip(".") if "." in result else result


def load_min_max_stock(path: Path, limit: int | None = None) -> list[MinMaxStockItem]:
    if limit is not None and limit < 1:
        raise ValueError("Row limit must be at least 1")
    _ensure_xlsx(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header = _resolve_columns(sheet)
        items = []
        max_column = max(header.columns[name] for name in REQUIRED_HEADERS)
        if "Status" in header.columns:
            max_column = max(max_column, header.status_column)
        for row_number, row in enumerate(sheet.iter_rows(min_row=header.row + 1, max_col=max_column), header.row + 1):
            cells = {name: row[header.columns[name] - 1] for name in REQUIRED_HEADERS}
            if all(not _text(cell.value) for cell in cells.values()):
                continue
            material = _identifier(cells["Material"])
            if not material:
                raise ValueError(f"Row {row_number}: Material is blank")
            plant = _identifier(cells["Plant"])
            if not plant:
                raise ValueError(f"Row {row_number}: Plant is blank")
            items.append(MinMaxStockItem(
                row_number=row_number,
                material=material,
                plant=plant,
                minimum=_quantity(cells["Min"], "Min", row_number),
                maximum=_quantity(cells["Max"], "Max", row_number),
                error=_text(row[header.status_column - 1].value) if "Status" in header.columns else "",
            ))
            if limit is not None and len(items) >= limit:
                break
        return items
    finally:
        workbook.close()


class MinMaxStockStatusWriter:
    def __init__(self, path: Path):
        self.path = path
        self.workbook = load_workbook(path)
        try:
            self.sheet = self.workbook.active
            header = _resolve_columns(self.sheet)
            self.status_column = header.status_column
            self.sheet.cell(header.row, self.status_column, "Status")
        except Exception:
            self.workbook.close()
            raise

    def set_item_status(self, item: MinMaxStockItem) -> None:
        self.sheet.cell(item.row_number, self.status_column, item.error)

    def save(self) -> None:
        self.workbook.save(self.path)

    def close(self) -> None:
        self.workbook.close()
