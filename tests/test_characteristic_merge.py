from __future__ import annotations

import logging
import re
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from app.characteristic_process import run_characteristic_process
from app.characteristic_reader import CharacteristicItem
from app.mm02_characteristic_runner import (
    FIELD_IDS,
    CharacteristicNotFoundError,
    ClassificationViewError,
    Mm02CharacteristicRunner,
)
from app.sap_gui import SapMessage


HEADERS = {
    "paper": "Paper",
    "vendor": "Vendor code",
    "country_region": "Country code",
    "melamine_color": "Melamine Color",
}
COLOR_CHARACTERISTIC = "Melamine Top / Main Color"


class GridCell:
    def __init__(self, grid, row: int, is_value: bool = False):
        self.grid = grid
        self.row = row
        self.is_value = is_value

    @property
    def Text(self):
        return self.grid.values[self.row] if self.is_value else self.grid.names[self.row]

    @Text.setter
    def Text(self, value):
        if not self.is_value:
            raise AssertionError("A characteristic name must never be edited")
        self.grid.values[self.row] = value
        self.grid.writes.append(self.row)

    def SetFocus(self):
        pass


class CharacteristicGrid:
    VisibleRowCount = 3
    ColumnCount = 2

    def __init__(self, target_row: int | None, initial_position: int):
        self.names = [f"Other characteristic {row}" for row in range(10)]
        if target_row is not None:
            self.names[target_row] = COLOR_CHARACTERISTIC
        self.values = ["original"] * len(self.names)
        self.writes = []
        self.VerticalScrollbar = SimpleNamespace(Position=initial_position, Maximum=7)

    def GetCell(self, row: int, column: int):
        return GridCell(self, self.VerticalScrollbar.Position + row, is_value=column == 1)


class MelamineGridTests(unittest.TestCase):
    def make_runner(self, target_row, initial_position, use_fallback=False):
        grid = CharacteristicGrid(target_row, initial_position)
        window = Mock()

        def find_control(control_id):
            if control_id == FIELD_IDS["characteristic_table"]:
                return grid
            if control_id == "wnd[0]":
                return window
            name_match = re.search(r"txtRCTMS-MNAME\[0,(\d+)\]$", control_id)
            value_match = re.search(r"ctxtRCTMS-MWERT\[1,(\d+)\]$", control_id)
            if name_match:
                if use_fallback:
                    raise RuntimeError("Name control unavailable; inspect table cells")
                return grid.GetCell(int(name_match[1]), 0)
            if value_match:
                return grid.GetCell(int(value_match[1]), 1)
            raise AssertionError(f"Unexpected SAP control: {control_id}")

        sap = SimpleNamespace(session=SimpleNamespace(findById=find_control))
        runner = Mm02CharacteristicRunner(sap, Path("."), Mock())
        return runner, grid, window

    @patch("app.mm02_characteristic_runner.time.sleep")
    def test_restores_current_viewport_before_writing(self, _sleep):
        runner, grid, window = self.make_runner(target_row=7, initial_position=5)
        runner._set_text_characteristic(COLOR_CHARACTERISTIC, "BLUE")
        self.assertEqual(grid.writes, [7])
        self.assertEqual(grid.values[7], "BLUE")
        self.assertEqual(grid.values[2], "original")
        window.sendVKey.assert_called_once_with(0)

    @patch("app.mm02_characteristic_runner.time.sleep")
    def test_searches_top_when_target_is_outside_current_viewport(self, _sleep):
        runner, grid, _window = self.make_runner(target_row=1, initial_position=5)
        runner._set_text_characteristic(COLOR_CHARACTERISTIC, "RED")
        self.assertEqual(grid.writes, [1])

    @patch("app.mm02_characteristic_runner.time.sleep")
    def test_cell_fallback_preserves_target_viewport(self, _sleep):
        runner, grid, _window = self.make_runner(7, 5, use_fallback=True)
        runner._set_text_characteristic(COLOR_CHARACTERISTIC, "GREEN")
        self.assertEqual(grid.writes, [7])

    @patch("app.mm02_characteristic_runner.time.sleep")
    def test_missing_characteristic_never_writes_another_field(self, _sleep):
        runner, grid, window = self.make_runner(None, 5)
        with self.assertRaises(CharacteristicNotFoundError):
            runner._set_text_characteristic(COLOR_CHARACTERISTIC, "BLUE")
        self.assertEqual(grid.writes, [])
        window.sendVKey.assert_not_called()


class CharacteristicBatchTests(unittest.TestCase):
    def run_batch(self, format_name, failure_stage, failure, reset_fails=False):
        """Use the real batch loop, error wrapper and Excel status writer, with simulated SAP."""
        with tempfile.TemporaryDirectory() as directory:
            base_dir = Path(directory)
            config_path = base_dir / "logon.xlsx"
            config_book = Workbook()
            for key in ("SAP_LOGON_PATH", "CONNECTION_NAME", "CLIENT", "USER", "PASSWORD"):
                config_book.active.append([key, "test"])
            config_book.save(config_path)
            config_book.close()
            input_path = base_dir / "materials.xlsx"
            input_book = Workbook()
            input_book.active.append(["Item", HEADERS[format_name], "Status"])
            input_book.active.append(["MAT1", "BLUE" if format_name == "melamine_color" else "Yes", ""])
            input_book.active.append(["MAT2", "GREEN" if format_name == "melamine_color" else "No", ""])
            input_book.save(input_path)
            input_book.close()

            events = []
            current_material = None
            sap = Mock()
            sap.status_bar.return_value = SapMessage("S", "Saved")
            sap.close.side_effect = lambda: events.append(("close", None))
            save_button = Mock()
            save_button.Press.side_effect = lambda: events.append(("save", current_material))
            sap.session.findById.side_effect = lambda control: (
                save_button if control == "wnd[0]/tbar[0]/btn[11]" else Mock()
            )

            def go_transaction(_transaction):
                events.append(("transaction", current_material))
                if reset_fails and current_material == "MAT1":
                    raise RuntimeError("Reset failed")

            sap.go_transaction.side_effect = go_transaction

            def set_material(_control, material):
                nonlocal current_material
                current_material = material
                events.append(("row", material))

            def fail_if_requested(stage):
                if current_material == "MAT1" and stage == failure_stage:
                    raise failure

            def make_runner(sap_client, log_dir, logger):
                runner = Mm02CharacteristicRunner(sap_client, log_dir, logger)
                runner._set = Mock(side_effect=set_material)
                runner._close_secondary_windows = Mock()
                runner._press_continue = Mock()
                runner._select_class_type_if_prompted = Mock()
                runner._select_classification_view = Mock(
                    side_effect=lambda: fail_if_requested("classification")
                )
                for setter in ("_set_characteristic_value", "_set_vendor_value", "_set_country_region_value", "_set_text_characteristic"):
                    setattr(runner, setter, Mock(side_effect=lambda *args: fail_if_requested("value")))
                return runner

            progress = []
            with (
                patch("app.characteristic_process.SapGuiClient", return_value=sap),
                patch("app.characteristic_process.Mm02CharacteristicRunner", side_effect=make_runner),
                patch("app.characteristic_process.setup_logger", return_value=(Mock(), base_dir / "run.log")),
                patch("app.mm02_characteristic_runner.time.sleep"),
            ):
                result = run_characteristic_process(
                    config_path, input_path, base_dir, format_name=format_name,
                    progress_callback=progress.append,
                )
            result_book = load_workbook(result.output_path)
            try:
                statuses = [result_book.active.cell(row, 3).value for row in (2, 3)]
                materials = [result_book.active.cell(row, 1).value for row in (2, 3)]
            finally:
                result_book.close()
            self.assertEqual(materials, ["MAT1", "MAT2"])
            self.assertEqual(events[-1], ("close", None))
            self.assertEqual(events.count(("close", None)), 1)
            return result, statuses, events, progress

    def test_classification_errors_continue_after_successful_reset_in_all_formats(self):
        for format_name in HEADERS:
            for error in (
                RuntimeError("Cannot find View Classification in MM02 view selection"),
                RuntimeError("(-2147417851, 'The server threw an exception.', None, None)"),
            ):
                with self.subTest(format=format_name, error=str(error)):
                    result, statuses, events, progress = self.run_batch(format_name, "classification", error)
                    self.assertEqual((result.success_count, result.error_count, result.skipped_count), (1, 1, 0))
                    self.assertFalse(result.halted)
                    self.assertIn("View Classification selection failed", statuses[0])
                    self.assertEqual(statuses[1], "Success")
                    self.assertEqual([event for event in events if event[0] == "save"], [("save", "MAT2")])
                    self.assertIn(("transaction", "MAT1"), events)
                    self.assertEqual([data["row"] for data in progress if data["type"] == "progress"], [2, 3])

    def test_failed_classification_reset_stops_and_persists_error_in_all_formats(self):
        for format_name in HEADERS:
            with self.subTest(format=format_name):
                result, statuses, events, _progress = self.run_batch(
                    format_name, "classification", RuntimeError("Classification not found"), reset_fails=True,
                )
                self.assertEqual((result.success_count, result.error_count, result.skipped_count), (0, 1, 0))
                self.assertTrue(result.halted)
                self.assertIn("reset MM02", result.halt_reason)
                self.assertIn("View Classification selection failed", statuses[0])
                self.assertIsNone(statuses[1])
                self.assertNotIn(("row", "MAT2"), events)
                self.assertFalse(any(event[0] == "save" for event in events))

    def test_missing_melamine_characteristic_skips_then_processes_next_row(self):
        result, statuses, events, _progress = self.run_batch(
            "melamine_color", "value", CharacteristicNotFoundError("Cannot find characteristic field"),
        )
        self.assertEqual((result.success_count, result.error_count, result.skipped_count), (1, 0, 1))
        self.assertEqual(statuses, ["Skipped - Characteristic not found", "Success"])
        self.assertEqual([event for event in events if event[0] == "save"], [("save", "MAT2")])

    def test_fatal_error_outside_classification_still_stops_batch(self):
        result, statuses, events, _progress = self.run_batch(
            "melamine_color", "value", RuntimeError("The server threw an exception."),
        )
        self.assertEqual((result.success_count, result.error_count, result.skipped_count), (0, 1, 0))
        self.assertEqual(statuses[0], "The server threw an exception.")
        self.assertTrue(result.halted)
        self.assertIsNone(statuses[1])
        self.assertNotIn(("row", "MAT2"), events)


class ClassificationSelectionTests(unittest.TestCase):
    @patch("app.mm02_characteristic_runner.time.sleep")
    def test_no_classification_view_raises_error_before_save(self, _sleep):
        sap = Mock()
        sap.status_bar.return_value = SapMessage("S", "")
        table = SimpleNamespace(
            VisibleRowCount=2, RowCount=2, VerticalScrollbar=SimpleNamespace(Position=0),
        )
        save_button = Mock()

        def find_control(control):
            if control == FIELD_IDS["view_table"]:
                return table
            if control.startswith(FIELD_IDS["view_table"] + "/"):
                return SimpleNamespace(Text="Basic Data")
            if control == "wnd[0]/tbar[0]/btn[11]":
                return save_button
            return Mock()

        sap.session.findById.side_effect = find_control
        runner = Mm02CharacteristicRunner(sap, Path("."), logging.getLogger(__name__))
        runner._close_secondary_windows = Mock()
        with self.assertRaisesRegex(ClassificationViewError, "Cannot find View Classification"):
            runner.update_item(CharacteristicItem(2, "MAT1", "BLUE"), "melamine_color")
        save_button.Press.assert_not_called()


if __name__ == "__main__":
    unittest.main()
