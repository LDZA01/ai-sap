from __future__ import annotations

import time
from pathlib import Path

from app.characteristic_reader import CharacteristicItem
from app.sap_gui import SapGuiClient, SapMessage


FIELD_IDS = {
    "material": "wnd[0]/usr/ctxtRMMG1-MATNR",
    "view_table": "wnd[1]/usr/tblSAPLMGMMTC_VIEW",
    "view_text": "txtMSICHTAUSW-DYTXT[0,{row}]",
    "class_type_grid": "wnd[1]/usr/cntlCUSTOM_CONTAINER/shellcont/shell",
    "characteristic_table": "wnd[0]/usr/subSUBSCR_BEWERT:SAPLCTMS:5000/tabsTABSTRIP_CHAR/tabpTAB1/ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/tblSAPLCTMSCHARS_S",
    "characteristic_name": "txtRCTMS-MNAME[0,{row}]",
    "characteristic_value": "ctxtRCTMS-MWERT[1,{row}]",
    "characteristic_value_help": "btnRCTMS-MWERT[2,{row}]",
    "value_option": "wnd[1]/usr/tblSAPLCTMSVALUE_S/radRCTMS-SEL01[0,{row}]",
}


class MaterialNotFoundError(RuntimeError):
    pass


class CharacteristicNotFoundError(RuntimeError):
    pass


class ClassificationViewError(RuntimeError):
    pass


class Mm02CharacteristicRunner:
    def __init__(self, sap: SapGuiClient, screenshot_dir: Path, log):
        self.sap = sap
        self.screenshot_dir = screenshot_dir
        self.log = log

    def update_item(self, item: CharacteristicItem, format_name: str = "paper") -> SapMessage:
        session = self.sap.session
        if session is None:
            raise RuntimeError("SAP session is not available")
        if not item.material:
            raise ValueError("Material in column A is blank")

        self._stage(item, "enter_mm02")
        self._close_secondary_windows()
        self.sap.go_transaction("MM02")
        self._stage(item, "set_material")
        self._set(FIELD_IDS["material"], item.material)
        self._press_continue()
        time.sleep(1)
        status = self.sap.status_bar()
        if self._is_material_not_found(status, item.material):
            raise MaterialNotFoundError(status.message or f"Material not found: {item.material}")
        if status.status in {"E", "A"}:
            raise RuntimeError(status.message or status.result or "SAP returned an error after material entry")

        self._stage(item, "select_classification_view")
        try:
            self._select_classification_view()
        except Exception as exc:
            raise ClassificationViewError(
                f"View Classification selection failed: {exc}"
            ) from exc
        self.sap.dismiss_scripting_warning()
        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
        time.sleep(1)

        self._stage(item, "select_class_type_if_prompted")
        self._select_class_type_if_prompted()
        time.sleep(1)

        self._stage(item, "set_characteristic_value")
        if format_name == "vendor":
            self._set_vendor_value(item.value)
        elif format_name == "raw_paper_vendor":
            self._set_raw_paper_vendor_value(item.value)
        elif format_name == "edgeband_vendor":
            self._set_edgeband_vendor_value(item.value)
        elif format_name == "raw_paper_country":
            self._set_raw_paper_country_value(item.value)
        elif format_name == "country_region":
            self._set_country_region_value(item.value)
        elif format_name == "hpl_color_code":
            self._set_lookup_characteristic_value("HPL Color code", item.value, exact_value=True)
        elif format_name == "melamine_color":
            self._set_text_characteristic(
                "Melamine Top / Main Color",
                item.value,
            )
        else:
            self._set_characteristic_value("Y/N PNP Raw Paper", item.value)
        self.sap.dismiss_scripting_warning()
        self._stage(item, "save")
        session.findById("wnd[0]/tbar[0]/btn[11]").Press()
        time.sleep(1)
        self._stage(item, "read_status")
        return self.sap.status_bar()

    def _stage(self, item: CharacteristicItem, stage: str) -> None:
        self.log.info("Row %s material=%s stage=%s", item.row_number, item.material, stage)
        self.sap.dismiss_scripting_warning()

    def _select_classification_view(self) -> None:
        table = self.sap.session.findById(FIELD_IDS["view_table"])
        visible_rows = int(getattr(table, "VisibleRowCount", 12) or 12)
        row_count = int(getattr(table, "RowCount", visible_rows) or visible_rows)

        for first_row in range(0, row_count, visible_rows):
            table.VerticalScrollbar.Position = first_row
            time.sleep(0.2)
            for row in range(min(visible_rows, row_count - first_row)):
                text = self._view_row_text(table, row).lower()
                if "classification" in text:
                    self._select_view_row(table, first_row + row, row)
                    self.log.info("Selected MM02 Classification view at visible row %s: %s", row, text)
                    return

        raise RuntimeError("Cannot find View Classification in MM02 view selection")

    def _select_view_row(self, table, absolute_row: int, visible_row: int) -> None:
        text_id = f"{FIELD_IDS['view_table']}/{FIELD_IDS['view_text'].format(row=visible_row)}"
        table.GetAbsoluteRow(absolute_row).Selected = True
        text_cell = self.sap.session.findById(text_id)
        text_cell.SetFocus()
        try:
            text_cell.CaretPosition = 0
        except Exception:
            pass

    def _view_row_text(self, table, row: int) -> str:
        text_id = f"{FIELD_IDS['view_table']}/{FIELD_IDS['view_text'].format(row=row)}"
        try:
            return str(self.sap.session.findById(text_id).Text or "")
        except Exception:
            return self._table_row_text(table, row, int(getattr(table, "ColumnCount", 5) or 5))

    def _table_row_text(self, table, row: int, column_count: int) -> str:
        values: list[str] = []
        for col in range(column_count):
            try:
                cell = table.GetCell(row, col)
                values.append(str(getattr(cell, "Text", "") or ""))
                continue
            except Exception:
                pass
            try:
                values.append(str(table.GetCellValue(row, col) or ""))
            except Exception:
                pass
        return " ".join(values)

    def _press_continue(self) -> None:
        try:
            self.sap.session.findById("wnd[0]/tbar[0]/btn[0]").Press()
            return
        except Exception:
            pass
        self.sap.session.findById("wnd[0]").sendVKey(0)

    def _select_class_type_if_prompted(self) -> None:
        try:
            grid = self.sap.session.findById(FIELD_IDS["class_type_grid"])
        except Exception:
            self.log.info("Class Type prompt not shown; continuing")
            return

        grid.SelectedRows = "0"
        try:
            grid.CurrentCellColumn = "KLART"
        except Exception:
            pass
        self.sap.dismiss_scripting_warning()
        self.sap.session.findById("wnd[1]/tbar[0]/btn[0]").Press()
        self.log.info("Selected Material Class 001 from Class Type prompt")

    def _set_characteristic_value(self, characteristic_name: str, value: str) -> None:
        table = self.sap.session.findById(FIELD_IDS["characteristic_table"])
        scrollbar = table.VerticalScrollbar
        candidates = [
            (20, 0),
        ]

        for scroll_position, visible_row in candidates:
            try:
                scrollbar.Position = scroll_position
                time.sleep(0.3)
                self.log.info(
                    "Opening %s value help at scroll=%s visible_row=%s",
                    characteristic_name,
                    scroll_position,
                    visible_row,
                )
                self._open_value_help_from_screen()
                self._select_characteristic_value(value)
                return
            except Exception as exc:
                if self._is_fatal_sap_error(exc):
                    raise
                self.log.warning(
                    "Could not update %s at scroll=%s visible_row=%s: %s",
                    characteristic_name,
                    scroll_position,
                    visible_row,
                    exc,
                )

        raise RuntimeError(f"Cannot open value help for characteristic field: {characteristic_name}")

    def _open_value_help_from_screen(self) -> None:
        self.sap.session.findById("wnd[0]").sendVKey(2)
        self.sap.dismiss_scripting_warning()
        time.sleep(0.5)
        if self._value_help_is_open():
            self.log.info("Opened value help with recorded sendVKey(2)")
            return
        self._close_non_value_help_popup()
        raise RuntimeError("Value help popup did not open")

    def _set_value_directly(self, value_cell, value: str) -> None:
        raise RuntimeError("Direct text entry is disabled for this SAP screen")

    def _set_country_region_value(self, value: str) -> None:
        country_code = self._normalize_country_code(value)
        session = self.sap.session
        table_id = FIELD_IDS["characteristic_table"]
        table = session.findById(table_id)
        expected = "country/region key"
        # Inspect the current page first, then search from the top if necessary.
        positions = [None, 0]
        seen = set()
        while positions:
            requested = positions.pop(0)
            if requested is not None and int(table.VerticalScrollbar.Position) != requested:
                table.VerticalScrollbar.Position = requested
                table = session.findById(table_id)  # Scrolling can recreate the table.
            first = int(table.VerticalScrollbar.Position)
            if first in seen:
                continue
            seen.add(first)
            visible_rows = int(table.VisibleRowCount)
            for visible_row in range(visible_rows):
                # The observed SAP screen uses ctxt; other layouts can use txt.
                name_cell = None
                for template in ("ctxtRCTMS-MNAME[0,{row}]", FIELD_IDS["characteristic_name"]):
                    name_cell = session.findById(f"{table_id}/{template.format(row=visible_row)}", False)
                    if name_cell is not None:
                        break
                if name_cell is None or " ".join(str(name_cell.Text or "").split()).casefold() != expected:
                    continue
                value_id = f"{table_id}/{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
                value_cell = session.findById(value_id)
                if not value_cell.Changeable:
                    raise RuntimeError("Country/Region Key value field is not editable")
                value_cell.SetFocus()
                if " ".join(str(name_cell.Text or "").split()).casefold() != expected:
                    raise RuntimeError("Characteristic changed before opening Country/Region Key value help")
                self.log.info("Opening Country/Region Key matched by name at scroll=%s visible_row=%s",
                              first, visible_row)
                self._open_value_help_from_screen()
                self._search_and_select_country_code(country_code)
                return
            if requested is None and first != 0:
                continue  # After the current page, scan from the top in order.
            following = min(first + visible_rows, int(table.VerticalScrollbar.Maximum))
            if following > first:
                positions.append(following)

        raise RuntimeError("Cannot find characteristic field: Country/Region Key")

    def _candidate_characteristic_cells(self, characteristic_name: str) -> list[tuple[int | None, int]]:
        table = self.sap.session.findById(FIELD_IDS["characteristic_table"])
        visible_rows = int(getattr(table, "VisibleRowCount", 10) or 10)
        scrollbar = table.VerticalScrollbar
        try:
            max_position = int(getattr(scrollbar, "Maximum", 20) or 20)
        except Exception:
            max_position = 20

        target = characteristic_name.strip().lower()
        scroll_positions: list[int | None] = [None, 0]

        candidates: list[tuple[int | None, int]] = []
        seen: set[tuple[int | None, int]] = set()
        for scroll_position in scroll_positions:
            if scroll_position is not None:
                try:
                    scrollbar.Position = min(scroll_position, max_position)
                except Exception:
                    continue
                time.sleep(0.15)
            for visible_row in range(visible_rows):
                try:
                    row_text = self._characteristic_name_text(visible_row).strip().lower()
                except Exception as exc:
                    row_text = ""
                    try:
                        column_count = int(getattr(table, "ColumnCount", 4) or 4)
                        for column in range(min(column_count, 6)):
                            try:
                                cell = table.GetCell(visible_row, column)
                                cell_text = str(getattr(cell, "Text", "") or "").strip().lower()
                                if cell_text == target:
                                    row_text = cell_text
                                    break
                            except Exception:
                                continue
                    except Exception as fallback_exc:
                        self.log.warning(
                            "Could not inspect characteristic cells at scroll=%s visible_row=%s: %s",
                            scroll_position,
                            visible_row,
                            fallback_exc,
                        )
                    if not row_text:
                        continue
                self.log.info(
                    "Characteristic visible row check scroll=%s row=%s text=%s",
                    scroll_position,
                    visible_row,
                    row_text,
                )
                if row_text != target:
                    continue
                # Keep the actual viewport: the next scan scrolls back to the top.
                key = (int(scrollbar.Position), visible_row)
                if key not in seen:
                    candidates.append(key)
                    seen.add(key)

        if not candidates:
            raise CharacteristicNotFoundError(
                f"Cannot find characteristic field: {characteristic_name}"
            )

        return candidates

    def _characteristic_name_text(self, visible_row: int) -> str:
        name_id = f"{FIELD_IDS['characteristic_table']}/{FIELD_IDS['characteristic_name'].format(row=visible_row)}"
        return str(self.sap.session.findById(name_id).Text or "")

    def _characteristic_value_help_id(
        self,
        characteristic_name: str,
        scroll_position: int | None,
        visible_row: int,
    ) -> str:
        table = self.sap.session.findById(FIELD_IDS["characteristic_table"])
        if scroll_position is not None:
            table.VerticalScrollbar.Position = scroll_position
            time.sleep(0.2)
        row_text = self._characteristic_name_text(visible_row).strip().lower()
        expected = characteristic_name.strip().lower()
        if row_text != expected:
            raise RuntimeError(
                f"Expected {characteristic_name} at visible row {visible_row}, found: {row_text or '<blank>'}"
            )
        return f"{FIELD_IDS['characteristic_table']}/{FIELD_IDS['characteristic_value_help'].format(row=visible_row)}"

    def _country_option_row(self, value: str) -> int:
        normalized = self._normalize_country_code(value)
        option_rows = {
            "TH": 1,
            "CN": 2,
            "IN": 3,
            "MY": 4,
        }
        try:
            return option_rows[normalized]
        except KeyError as exc:
            raise ValueError(f"Unsupported Country/Region Key value: {value}") from exc

    def _normalize_country_code(self, value: str) -> str:
        normalized = value.strip().upper()
        aliases = {
            "THA": "TH",
            "CHN": "CN",
            "IND": "IN",
            "MYS": "MY",
        }
        return aliases.get(normalized, normalized)

    def _select_country_region_option(self, option_row: int) -> None:
        option = self.sap.session.findById(FIELD_IDS["value_option"].format(row=option_row))
        try:
            option.Selected = True
        except Exception:
            option.Press()
        option.SetFocus()
        self.sap.session.findById("wnd[1]/tbar[0]/btn[8]").Press()

    def _search_and_select_country_code(self, country_code: str) -> None:
        self.sap.session.findById("wnd[1]/tbar[0]/btn[71]").Press()
        time.sleep(0.2)
        search_field = self.sap.session.findById("wnd[2]/usr/txtCLHP-CR_STATUS_TEXT")
        search_field.Text = country_code
        try:
            search_field.CaretPosition = len(country_code)
        except Exception:
            pass
        self.sap.session.findById("wnd[2]").sendVKey(0)
        time.sleep(0.5)
        if self._country_search_result_is_open():
            self._select_search_result_exact(country_code)
        else:
            self.log.info("Country search returned directly to value help for code=%s", country_code)
        self._select_value_help_first_row()
        self.sap.session.findById("wnd[1]/tbar[0]/btn[8]").Press()

    def _select_value_help_first_row(self) -> None:
        option = self.sap.session.findById(FIELD_IDS["value_option"].format(row=0))
        try:
            option.Selected = True
        except Exception:
            option.Press()
        option.SetFocus()

    def _select_search_result_exact(self, expected_code: str) -> None:
        grid = self._country_search_result_grid()
        row_count = int(getattr(grid, "RowCount", 20) or 20)
        expected = expected_code.strip().upper()

        for row in range(row_count):
            row_text = self._grid_row_text(grid, row)
            self.log.info("Country search result row=%s text=%s", row, row_text)
            if not self._row_has_exact_token(row_text, expected):
                continue
            grid.CurrentCellRow = row
            grid.SelectedRows = str(row)
            grid.ClickCurrentCell()
            return

        raise RuntimeError(f"Country search did not return exact code: {expected_code}")

    def _country_search_result_is_open(self) -> bool:
        try:
            self._country_search_result_grid()
            return True
        except Exception:
            return False

    def _country_search_result_grid(self):
        return self.sap.session.findById("wnd[3]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell")

    def _grid_row_text(self, grid, row: int) -> str:
        values: list[str] = []
        column_ids = self._grid_column_ids(grid)
        for column_id in column_ids:
            try:
                text = str(grid.GetCellValue(row, column_id) or "")
                if text:
                    values.append(text)
            except Exception:
                pass
        return " ".join(values).strip()

    def _grid_column_ids(self, grid) -> list[str]:
        column_ids: list[str] = []
        try:
            order = grid.ColumnOrder
            for index in range(int(getattr(order, "Count", 0) or 0)):
                column_ids.append(str(order.ElementAt(index)))
        except Exception:
            pass
        column_ids.extend(
            [
                "ATWRT",
                "ATWTB",
                "VALUE",
                "DESCRIPTION",
                "MNAME",
                "MWERT",
                "RCTMS-MWERT",
                "RCTMS-MNAME",
            ]
        )
        return list(dict.fromkeys(column_ids))

    def _row_has_exact_token(self, row_text: str, expected: str) -> bool:
        tokens = [part.strip().upper() for part in row_text.replace("|", " ").split()]
        return expected in tokens

    def _set_vendor_value(self, value: str) -> None:
        self._set_lookup_characteristic_value("Vendor", value)

    def _set_lookup_characteristic_value(self, characteristic_name: str, value: str, *, exact_value: bool = False) -> None:
        search_value = value.strip()
        if not search_value:
            if exact_value:
                raise ValueError(f"{characteristic_name} must not be blank")
            self.log.info("Skip blank value for %s", characteristic_name)
            return

        session = self.sap.session
        table_id = FIELD_IDS["characteristic_table"]
        table = session.findById(table_id)
        expected = " ".join(characteristic_name.split()).casefold()
        # Preserve Vendor's name lookup, also used by HPL Color code.
        positions = [None, 0]
        seen = set()
        while positions:
            requested = positions.pop(0)
            if requested is not None and int(table.VerticalScrollbar.Position) != requested:
                table.VerticalScrollbar.Position = requested
                table = session.findById(table_id)  # Scrolling can recreate the table.
            first = int(table.VerticalScrollbar.Position)
            if first in seen:
                # The current viewport was inspected before scanning from the top.
                # Resume past it if reached again, rather than ending the scan early.
                if requested == first:
                    following = min(first + int(table.VisibleRowCount), int(table.VerticalScrollbar.Maximum))
                    if following > first:
                        positions.append(following)
                continue
            seen.add(first)
            if requested is None and first == 0:
                positions.clear()  # No need to inspect the top page twice.
            visible_rows = int(table.VisibleRowCount)
            for visible_row in range(visible_rows):
                name_cell = None
                for template in ("ctxtRCTMS-MNAME[0,{row}]", FIELD_IDS["characteristic_name"]):
                    name_cell = session.findById(f"{table_id}/{template.format(row=visible_row)}", False)
                    if name_cell is not None:
                        break
                if name_cell is None or " ".join(str(name_cell.Text or "").split()).casefold() != expected:
                    continue
                value_id = f"{FIELD_IDS['characteristic_table']}/{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
                value_cell = session.findById(value_id)
                if not value_cell.Changeable:
                    raise RuntimeError(f"{characteristic_name} value field is not editable")
                value_cell.SetFocus()
                try:
                    value_cell.CaretPosition = 0
                except Exception:
                    pass
                if " ".join(str(name_cell.Text or "").split()).casefold() != expected:
                    raise RuntimeError(f"Characteristic changed before opening {characteristic_name} value help")
                self.log.info("Opening %s matched by name at scroll=%s visible_row=%s",
                              characteristic_name, first, visible_row)
                self._open_value_help_from_screen()
                if exact_value:
                    self._search_and_select_value_help(search_value, exact=True)
                else:
                    self._search_and_select_value_help(search_value)
                return
            if requested is None and first != 0:
                continue
            following = min(first + visible_rows, int(table.VerticalScrollbar.Maximum))
            if following > first:
                positions.append(following)

        raise RuntimeError(f"Cannot find characteristic field: {characteristic_name}")

    def _set_raw_paper_vendor_value(self, value: str) -> None:
        vendor_code = value.strip()
        if not vendor_code:
            self.log.info("Skip blank value for Raw Paper Vendor")
            return

        table = self.sap.session.findById(FIELD_IDS["characteristic_table"])
        scroll_position = None
        visible_row = 7
        try:
            value_id = (
                f"{FIELD_IDS['characteristic_table']}/"
                f"{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
            )
            value_cell = self.sap.session.findById(value_id)
            value_cell.SetFocus()
            try:
                value_cell.CaretPosition = 0
            except Exception:
                pass
            self._open_value_help_from_screen()
            self._search_and_select_value_help(vendor_code)
            return
        except Exception as exc:
            if self._is_fatal_sap_error(exc):
                raise
            self.log.warning(
                "Could not set Raw Paper Vendor at scroll=%s visible_row=%s: %s",
                scroll_position,
                visible_row,
                exc,
            )

        raise RuntimeError(
            "Cannot open value help for characteristic field: Raw Paper Vendor"
        )

    def _set_raw_paper_country_value(self, value: str) -> None:
        country_code = self._normalize_country_code(value)
        visible_row = 8
        try:
            value_id = (
                f"{FIELD_IDS['characteristic_table']}/"
                f"{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
            )
            value_cell = self.sap.session.findById(value_id)
            value_cell.SetFocus()
            try:
                value_cell.CaretPosition = 0
            except Exception:
                pass
            self._open_value_help_from_screen()
            self._search_and_select_country_code(country_code)
            return
        except Exception as exc:
            if self._is_fatal_sap_error(exc):
                raise
            self.log.warning(
                "Could not set Raw Paper Country at visible_row=%s: %s",
                visible_row,
                exc,
            )

        raise RuntimeError(
            "Cannot open value help for characteristic field: Raw Paper Country"
        )

    def _set_edgeband_vendor_value(self, value: str) -> None:
        vendor_code = value.strip()
        if not vendor_code:
            self.log.info("Skip blank value for Edgeband Vendor")
            return

        visible_row = 8
        try:
            value_id = (
                f"{FIELD_IDS['characteristic_table']}/"
                f"{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
            )
            value_cell = self.sap.session.findById(value_id)
            value_cell.SetFocus()
            try:
                value_cell.CaretPosition = 0
            except Exception:
                pass
            self._open_value_help_from_screen()
            self._search_and_select_value_help(vendor_code)
            return
        except Exception as exc:
            if self._is_fatal_sap_error(exc):
                raise
            self.log.warning(
                "Could not set Edgeband Vendor at visible_row=%s: %s",
                visible_row,
                exc,
            )

        raise RuntimeError(
            "Cannot open value help for characteristic field: Edgeband Vendor"
        )

    def _search_and_select_value_help(self, search_text: str, *, exact: bool = False) -> None:
        self.sap.session.findById("wnd[1]/tbar[0]/btn[71]").Press()
        time.sleep(0.2)
        search_field = self.sap.session.findById("wnd[2]/usr/txtCLHP-CR_STATUS_TEXT")
        search_field.Text = search_text
        try:
            search_field.CaretPosition = len(search_text)
        except Exception:
            pass
        self.sap.session.findById("wnd[2]").sendVKey(0)
        time.sleep(0.3)
        if exact:
            option_row = self._exact_value_help_row(search_text)
        else:
            option_row = 0
            result_text = self._value_help_row_text(0)
            if result_text and search_text.strip().lower() not in result_text.lower():
                raise RuntimeError(f"Vendor search did not return {search_text}; first result was: {result_text}")
        option = self.sap.session.findById(FIELD_IDS["value_option"].format(row=option_row))
        try:
            option.Press()
        except Exception:
            option.Selected = True
        option.SetFocus()
        if exact and not option.Selected:
            raise RuntimeError("Exact value help option was not selected")
        self.sap.session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        if exact:
            self.sap.dismiss_scripting_warning()
            if self.sap.session.findById("wnd[1]", False) is not None:
                raise RuntimeError("Value help did not close after selecting the exact code")
            message = self.sap.status_bar()
            if message.status in {"E", "A"}:
                raise RuntimeError(message.message or message.result or "SAP rejected the selected code")

    def _exact_value_help_row(self, expected_value: str) -> int:
        """Check the code column itself; a matching description/prefix is insufficient."""
        session = self.sap.session
        table_id = "wnd[1]/usr/tblSAPLCTMSVALUE_S"
        table = session.findById(table_id)
        expected = " ".join(expected_value.split()).casefold()
        visible_rows = min(int(table.VisibleRowCount), int(table.RowCount))
        column_count = int(table.Columns.Count)
        observed = []
        for row in range(visible_rows):
            for column in range(column_count):
                # Value help uses ATWRT on the observed HPL screen. MWERT belongs
                # to the main characteristic value, but is supported on other layouts.
                for field in ("txtRCTMS-ATWRT", "ctxtRCTMS-ATWRT", "txtRCTMS-MWERT", "ctxtRCTMS-MWERT"):
                    cell = session.findById(f"{table_id}/{field}[{column},{row}]", False)
                    if cell is None:
                        continue
                    actual = str(cell.Text or "")
                    if actual and len(observed) < 5 and actual not in observed:
                        observed.append(actual)
                    if " ".join(actual.split()).casefold() == expected:
                        self.log.info("Exact value help match row=%s value=%s", row, actual)
                        return row
        self.log.warning("No exact value help code: expected=%r visible_codes=%r", expected_value, observed)
        raise RuntimeError(f"Value help search did not return an exact code: {expected_value}")

    def _value_help_row_text(self, row: int) -> str:
        table = self.sap.session.findById("wnd[1]/usr/tblSAPLCTMSVALUE_S")
        values: list[str] = []
        column_count = int(getattr(table, "ColumnCount", 10) or 10)
        for column in range(column_count):
            for cell_template in (
                "txtRCTMS-MWERT[{},{}]",
                "txtRCTMS-MNAME[{},{}]",
                "radRCTMS-SEL01[{},{}]",
            ):
                try:
                    cell = self.sap.session.findById(
                        f"wnd[1]/usr/tblSAPLCTMSVALUE_S/{cell_template.format(column, row)}"
                    )
                    text = str(getattr(cell, "Text", "") or "")
                    if text:
                        values.append(text)
                except Exception:
                    pass
        return " ".join(values).strip()

    def _set_text_characteristic(self, characteristic_name: str, value: str) -> None:
        if not value:
            self.log.info("Skip blank value for %s", characteristic_name)
            return

        table = self.sap.session.findById(FIELD_IDS["characteristic_table"])
        scrollbar = table.VerticalScrollbar
        target = characteristic_name.strip().lower()
        # candidates = [
        #     (18, 0),
        #     (18, 1),
        #     (18, 2),
        #     (17, 1),
        #     (17, 2),
        #     (17, 3),
        #     (20, 0),
        # ]
        candidates = self._candidate_characteristic_cells(characteristic_name)

        # for scroll_position, visible_row in candidates:
        #     try:
        #         scrollbar.Position = scroll_position
        #         time.sleep(0.3)
        #         name_id = f"{FIELD_IDS['characteristic_table']}/{FIELD_IDS['characteristic_name'].format(row=visible_row)}"
        #         row_text = (self.sap.session.findById(name_id).Text or "").strip().lower()
        #         if target != row_text:
        #             continue

        #         value_id = f"{FIELD_IDS['characteristic_table']}/{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
        #         value_cell = self.sap.session.findById(value_id)
        #         current_value = (value_cell.Text or "").strip()
        #         if current_value == value:
        #             self.log.info("%s already has value %s", characteristic_name, value)
        #             return

        #         self.log.info(
        #             "Setting %s at scroll=%s visible_row=%s",
        #             characteristic_name,
        #             scroll_position,
        #             visible_row,
        #         )
        #         value_cell.Text = value
        #         value_cell.SetFocus()
        #         try:
        #             value_cell.CaretPosition = len(value)
        #         except Exception:
        #             pass
        #         self.sap.session.findById("wnd[0]").sendVKey(0)
        #         time.sleep(0.3)
        #         return
        #     except Exception as exc:
        #         if self._is_fatal_sap_error(exc):
        #             raise
        #         self.log.warning(
        #             "Could not set %s at scroll=%s visible_row=%s: %s",
        #             characteristic_name,
        #             scroll_position,
        #             visible_row,
        #             exc,
        #         )

        for scroll_position, visible_row in candidates:
            try:
                if scroll_position is not None:
                    scrollbar.Position = scroll_position
                    time.sleep(0.3)

                value_id = (
                    f"{FIELD_IDS['characteristic_table']}/"
                    f"{FIELD_IDS['characteristic_value'].format(row=visible_row)}"
                )

                value_cell = self.sap.session.findById(value_id)
                value_cell.Text = value
                value_cell.SetFocus()
                self.sap.session.findById("wnd[0]").sendVKey(0)
                time.sleep(0.3)
                return

            except Exception as exc:
                if self._is_fatal_sap_error(exc):
                    raise
                self.log.warning(
                    "Could not set %s at scroll=%s visible_row=%s: %s",
                    characteristic_name,
                    scroll_position,
                    visible_row,
                    exc,
                )

        raise CharacteristicNotFoundError(
            f"Cannot find characteristic field: {characteristic_name}"
        )

    def _open_value_help(
        self,
        value_cell,
        help_button_id: str | None = None,
        expected_title: str | None = None,
    ) -> None:
        value_cell.SetFocus()
        try:
            value_cell.CaretPosition = len(value_cell.Text or "")
        except Exception:
            pass
        last_error: Exception | None = None
        if help_button_id:
            try:
                self.sap.session.findById(help_button_id).Press()
                self.sap.dismiss_scripting_warning()
                time.sleep(0.5)
                if self._value_help_is_open(expected_title):
                    self.log.info("Opened value help with matchcode button")
                    return
                self._close_non_value_help_popup(expected_title)
            except Exception as exc:
                last_error = exc
                self.log.warning("Could not open value help with matchcode button: %s", exc)
                value_cell.SetFocus()
                time.sleep(0.2)
        for key in (2,):
            try:
                self.sap.session.findById("wnd[0]").sendVKey(key)
                self.sap.dismiss_scripting_warning()
                time.sleep(0.5)
                if self._value_help_is_open(expected_title):
                    self.log.info("Opened value help with sendVKey(%s)", key)
                    return
                self._close_non_value_help_popup(expected_title)
            except Exception as exc:
                last_error = exc
                self.log.warning("Could not open value help with sendVKey(%s): %s", key, exc)
                value_cell.SetFocus()
                time.sleep(0.2)
        raise RuntimeError("Value help popup did not open") from last_error

    def _open_value_help_button(self, help_button_id: str, expected_title: str | None = None) -> None:
        try:
            self.sap.session.findById(help_button_id).Press()
            self.sap.dismiss_scripting_warning()
            time.sleep(0.5)
            if self._value_help_is_open(expected_title):
                self.log.info("Opened value help with row matchcode button")
                return
            self._close_non_value_help_popup(expected_title)
        except Exception as exc:
            raise RuntimeError(f"Cannot open value help with button: {help_button_id}") from exc
        raise RuntimeError("Value help popup did not open")

    def _value_help_is_open(self, expected_title: str | None = None) -> bool:
        try:
            self.sap.session.findById(FIELD_IDS["value_option"].format(row=1))
            if expected_title:
                title = str(self.sap.session.findById("wnd[1]").Text or "").strip().lower()
                if expected_title.strip().lower() not in title:
                    self.log.warning("Unexpected value help title: %s", title)
                    return False
            return True
        except Exception:
            return False

    def _close_non_value_help_popup(self, expected_title: str | None = None) -> None:
        try:
            self.sap.session.findById("wnd[1]")
        except Exception:
            return
        if self._value_help_is_open(expected_title):
            return
        self.log.warning("Closing unexpected popup instead of value help")
        self._close_secondary_windows()

    def _select_characteristic_value(self, value: str) -> None:
        normalized = self._normalize_yes_no(value).lower()
        option_row = {
            "yes": 1,
            "no": 2,
            "e": 3,
        }[normalized]
        try:
            self.sap.session.findById("wnd[1]")
        except Exception as exc:
            status = self.sap.status_bar()
            message = status.message or status.result or "Value help popup did not open"
            raise RuntimeError(message) from exc

        option = self.sap.session.findById(FIELD_IDS["value_option"].format(row=option_row))
        try:
            option.Press()
        except Exception:
            option.Selected = True
        option.SetFocus()
        try:
            self.sap.session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        except Exception:
            self.sap.dismiss_scripting_warning()
            self.sap.session.findById("wnd[1]").sendVKey(2)

    def _normalize_yes_no(self, value: str) -> str:
        normalized = value.strip().lower()
        if normalized in {"yes", "y"}:
            return "Yes"
        if normalized in {"no", "n"}:
            return "No"
        if normalized == "exclusive":
            return "E"
        raise ValueError(f"Unsupported Paper value: {value}")

    def _is_fatal_sap_error(self, exc: Exception) -> bool:
        text = str(exc).lower()
        fatal_markers = [
            "rpc server is unavailable",
            "remote procedure call failed",
            "sapfewdbg",
        ]
        return any(marker in text for marker in fatal_markers)

    def _is_material_not_found(self, message: SapMessage, material: str) -> bool:
        if message.status not in {"E", "A"}:
            return False
        text = f"{message.message} {message.result}".lower()
        material_text = material.lower()
        markers = [
            "does not exist",
            "not found",
            "not maintained",
            "ไม่มี",
            "ไม่พบ",
        ]
        return material_text in text and any(marker in text for marker in markers)

    def reset_to_mm02(self) -> None:
        self._close_secondary_windows()
        self.sap.go_transaction("MM02")

    def _close_secondary_windows(self) -> None:
        for _ in range(3):
            try:
                self.sap.session.findById("wnd[1]")
            except Exception:
                return
            for button_id in (
                "wnd[1]/tbar[0]/btn[12]",
                "wnd[1]/tbar[0]/btn[0]",
                "wnd[1]/tbar[0]/btn[15]",
            ):
                try:
                    self.sap.session.findById(button_id).Press()
                    time.sleep(0.3)
                    break
                except Exception:
                    pass
            else:
                try:
                    self.sap.session.findById("wnd[1]").sendVKey(12)
                    time.sleep(0.3)
                except Exception:
                    return

    def _set(self, field_id: str, value: str) -> None:
        try:
            self.sap.session.findById(field_id).Text = value
        except Exception as exc:
            raise RuntimeError(f"Cannot set SAP field '{field_id}' with value '{value}'") from exc
