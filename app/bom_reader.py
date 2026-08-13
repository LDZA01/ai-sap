from __future__ import annotations

from collections import OrderedDict
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from app.models import BomGroup, BomItem


REQUIRED_COLUMNS = [
    "Material",
    "Plant",
    "BOM_Usage",
    "Valid_From",
    "Component",
    "Component_Quantity",
    "Item_Category",
]

OUTPUT_COLUMNS = ["Output_Status", "Output_Message", "SAP_Result", "Processed_At"]
ALIASES = {
    "Component_UOM": ["Component_UOM", "UoM", "UOM"],
    "Component_Quantity": ["Component_Quantity", "Quantity"],
    "Item_Category": ["Item_Category", "ICt"],
}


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
    if isinstance(value, (date, datetime)):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def _number(value, column: str, row_number: int) -> float:
    if value in (None, ""):
        raise ValueError(f"Row {row_number}: '{column}' is required")
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Row {row_number}: '{column}' must be numeric") from exc


def _value(row: dict[str, object], column: str):
    for name in ALIASES.get(column, [column]):
        if name in row:
            return row.get(name)
    return None


def _has_column(header_map: dict[str, int], column: str) -> bool:
    return any(name in header_map for name in ALIASES.get(column, [column]))


def load_bom(path: Path) -> tuple[list[BomGroup], list[str]]:
    _ensure_xlsx(path)
    workbook = load_workbook(path)
    sheet = workbook.active
    headers = [_text(cell.value) for cell in sheet[1]]
    header_map = {name: index + 1 for index, name in enumerate(headers) if name}

    errors: list[str] = []
    for column in REQUIRED_COLUMNS:
        if not _has_column(header_map, column):
            errors.append(f"Missing required column: {column}")

    for column in OUTPUT_COLUMNS:
        if column not in header_map:
            header_map[column] = sheet.max_column + 1
            sheet.cell(row=1, column=header_map[column], value=column)

    if errors:
        return [], errors

    grouped: OrderedDict[str, BomGroup] = OrderedDict()
    for row_number in range(2, sheet.max_row + 1):
        row = {name: sheet.cell(row=row_number, column=idx).value for name, idx in header_map.items()}
        if not any(row.values()):
            continue

        missing = [column for column in REQUIRED_COLUMNS if not _text(_value(row, column))]
        if missing:
            errors.append(f"Row {row_number}: missing {', '.join(missing)}")
            continue

        try:
            material = _text(_value(row, "Material"))
            plant = _text(_value(row, "Plant"))
            bom_usage = _text(_value(row, "BOM_Usage"))
            valid_from = _text(_value(row, "Valid_From"))
            item = BomItem(
                row_number=row_number,
                bom_group="|".join([material, plant, bom_usage, valid_from]),
                material=material,
                plant=plant,
                bom_usage=bom_usage,
                valid_from=valid_from,
                component=_text(_value(row, "Component")),
                component_quantity=_number(_value(row, "Component_Quantity"), "Component_Quantity", row_number),
                component_uom=_text(_value(row, "Component_UOM")),
                item_category=_text(_value(row, "Item_Category")),
                output_status=_text(_value(row, "Output_Status")),
                output_message=_text(_value(row, "Output_Message")),
                sap_result=_text(_value(row, "SAP_Result")),
                processed_at=_text(_value(row, "Processed_At")),
            )
        except ValueError as exc:
            errors.append(str(exc))
            continue

        if item.bom_group not in grouped:
            grouped[item.bom_group] = BomGroup(
                key=item.bom_group,
                material=item.material,
                plant=item.plant,
                bom_usage=item.bom_usage,
                valid_from=item.valid_from,
                items=[],
            )
        grouped[item.bom_group].items.append(item)

    return list(grouped.values()), errors


def ensure_output_columns(path: Path) -> dict[str, int]:
    workbook = load_workbook(path)
    sheet = workbook.active
    headers = [_text(cell.value) for cell in sheet[1]]
    header_map = {name: index + 1 for index, name in enumerate(headers) if name}
    for column in OUTPUT_COLUMNS:
        if column not in header_map:
            header_map[column] = sheet.max_column + 1
            sheet.cell(row=1, column=header_map[column], value=column)
    workbook.save(path)
    return header_map
