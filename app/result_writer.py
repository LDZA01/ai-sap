from __future__ import annotations

from pathlib import Path
from shutil import copy2

from openpyxl import load_workbook

from app.bom_reader import OUTPUT_COLUMNS
from app.models import BomItem


def prepare_output_file(input_path: Path, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{input_path.stem}_result{input_path.suffix}"
    copy2(input_path, output_path)
    return output_path


def update_rows(output_path: Path, items: list[BomItem]) -> None:
    workbook = load_workbook(output_path)
    sheet = workbook.active
    headers = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    header_map = {name: index + 1 for index, name in enumerate(headers) if name}

    for column in OUTPUT_COLUMNS:
        if column not in header_map:
            header_map[column] = sheet.max_column + 1
            sheet.cell(row=1, column=header_map[column], value=column)

    for item in items:
        sheet.cell(item.row_number, header_map["Output_Status"], item.output_status)
        sheet.cell(item.row_number, header_map["Output_Message"], item.output_message)
        sheet.cell(item.row_number, header_map["SAP_Result"], item.sap_result)
        sheet.cell(item.row_number, header_map["Processed_At"], item.processed_at)

    workbook.save(output_path)
