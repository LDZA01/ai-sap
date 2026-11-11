from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from app.characteristic_reader import _ensure_xlsx, _text
from app.info_record_reader import InfoRecordColumns, InfoRecordStatusWriter, _identifier
from app.info_record_flag_actions import FLAG_RESULT_HEADERS, FlagActions


INFO_RECORD_FLAG_FORMAT = "info_record_flag"
REQUIRED_HEADERS = ("Info Rec.", "POrg")
OPTIONAL_HEADERS = ("Material", "Supplier", "Plnt")


@dataclass
class InfoRecordFlagItem:
    row_number: int
    info_record: str
    material: str
    supplier: str = ""
    purchasing_org: str = ""
    plant: str = ""
    error: str = ""
    flag_results: tuple[str, ...] = ("", "", "", "")

    def confirmed_for(self, actions: FlagActions) -> bool:
        if self.error.strip().upper() != "SUCCESS":
            return False
        if not any(self.flag_results):
            # Legacy results were produced only by the old ON/ON behaviour.
            return actions == FlagActions()
        if self.flag_results[:2] != actions.as_tuple():
            return False
        actual = self.flag_results[2:]
        if len(actual) != 2 or not any(
            requested != "keep" and value != "not available"
            for requested, value in zip(actions.as_tuple(), actual)
        ):
            return False
        return all(
            value in {"on", "off", "not available"}
            and (requested == "keep" or value == "not available" or requested == value)
            for requested, value in zip(actions.as_tuple(), actual)
        )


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
            ambiguous = duplicates.intersection((*REQUIRED_HEADERS, *OPTIONAL_HEADERS, "Status", *FLAG_RESULT_HEADERS))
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
        max_column = max(header.columns[name] for name in (*names, "Status", *FLAG_RESULT_HEADERS) if name in header.columns)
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
                tuple(_text(row[header.columns[name] - 1].value).casefold() if name in header.columns else ""
                      for name in FLAG_RESULT_HEADERS),
            ))
            if limit is not None and len(items) >= limit:
                break
        return items
    finally:
        workbook.close()


class InfoRecordFlagStatusWriter(InfoRecordStatusWriter):
    def __init__(self, path: Path):
        super().__init__(path, resolve_columns=_resolve_columns)
        try:
            header = _resolve_columns(self.sheet)
            self.result_columns = []
            for name in FLAG_RESULT_HEADERS:
                column = header.columns.get(name) or self.sheet.max_column + 1
                self.sheet.cell(header.row, column, name)
                self.result_columns.append(column)
        except Exception:
            self.workbook.close()
            raise

    def set_item_status(self, item: InfoRecordFlagItem) -> None:
        super().set_item_status(item)
        for column, value in zip(self.result_columns, item.flag_results):
            self.sheet.cell(item.row_number, column).value = value
