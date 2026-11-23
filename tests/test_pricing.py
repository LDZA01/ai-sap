from __future__ import annotations

import logging
import re
import sqlite3
import tempfile
import unittest
from pathlib import Path
from threading import Event
from types import SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import load_workbook

from app.input_templates import build_template
from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig
from app.pricing_process import run_pricing_process
from app.pricing_reader import PricingItem, PricingStatusWriter, load_pricing
from app.sap_gui import SapMessage
from app.task_store import TaskStore
from app.vk11_pricing_runner import (
    CONDITION_ID, CUSTOMER_ID, KEY_COMBINATION, OVERLAP_DIALOG_TITLE, REFERENCE_ID,
    TABLE_ID, DELETE_ROW_ID, PricingBatchStopped, PricingRowError, PricingSaveUnconfirmedError, Vk11PricingRunner,
)


def make_source(root, count=3):
    path = root / "source.xlsx"
    path.write_bytes(build_template("zp02"))
    book = load_workbook(path)
    sheet = book["ZP02_Upload"]
    sheet["B1"], sheet["B2"] = "00301955", "RP20261002"
    for index in range(count):
        values = [f"MAT{index}", None, None, None, 7.03, "USD", 1, "KG", None, None,
                  "01.10.2026", "31.12.9999"]
        for column, value in enumerate(values, 1):
            sheet.cell(index + 4, column, value)
    book.save(path)
    book.close()
    return path


def pricing_items(count):
    return [PricingItem(index + 4, "00301955", "RP20261002", f"MAT{index}",
                        "7.03", "USD", "1", "KG", "01.10.2026", "31.12.9999")
            for index in range(count)]


class Collection:
    def __init__(self, values):
        self.values, self.Count = values, len(values)

    def __call__(self, index):
        return self.values[index]


class Control:
    def __init__(self, text="", kind="GuiCTextField", children=None, action=None):
        self.Text, self.Type, self.Selected, self.Changeable = text, kind, False, True
        self.ContainerType = children is not None
        self.Children = Collection(children or [])
        self.action = action

    def Select(self):
        self.Selected = True

    def Press(self):
        self.action()


class Cell:
    Changeable = True

    def __init__(self, session, key):
        self.session, self.key = session, key

    @property
    def Text(self):
        return self.session.values.get(self.key, "")

    @Text.setter
    def Text(self, value):
        self.session.values[self.key] = value
        self.session.dirty = True
        if self.key[0] == 'ctxtKOMG-MATNR':
            self.session.material_writes.append(value)


class TableRow:
    def __init__(self, session, absolute):
        self.session, self.absolute = session, absolute

    @property
    def Selected(self):
        return self.absolute in self.session.selected

    @Selected.setter
    def Selected(self, value):
        if value:
            self.session.selected.add(self.absolute)
        else:
            self.session.selected.discard(self.absolute)


class Scrollbar:
    def __init__(self, session):
        self.session = session

    @property
    def Position(self):
        return self.session.position

    @Position.setter
    def Position(self, value):
        if self.session.dirty:
            raise AssertionError("GUI entries must be validated before scrolling")
        self.session.position = max(0, min(value, self.session.capacity - self.session.visible))
        self.session.scrolls.append(self.session.position)


class FakeSession:
    def __init__(self, visible=3, capacity=8, overlaps=0, unknown_popup=False, validation_error=False,
                 sort_on_enter=False, missing_materials=()):
        self.visible, self.capacity = visible, capacity
        self.overlaps, self.unknown_popup = overlaps, unknown_popup
        self.validation_error = validation_error
        self.sort_on_enter = sort_on_enter
        self.missing_materials = set(missing_materials)
        self.bar = SimpleNamespace(MessageNumber="", MessageParameter=lambda index: self.missing_material)
        self.position, self.saves, self.confirms = 0, 0, 0
        self.scrolls, self.values = [], {}
        self.selected, self.deleted = set(), set()
        self.deletions, self.material_writes = [], []
        self.state, self.dirty = "initial", False
        self.message = SapMessage("", "")
        self.fields = {key: Control() for key in (CONDITION_ID, CUSTOMER_ID, REFERENCE_ID)}
        self.radio = Control(KEY_COMBINATION, "GuiRadioButton")
        self.key_popup = Control(kind="GuiModalWindow", children=[self.radio])
        self.saved_values = None

    def enter(self, key):
        if key == 11:
            self.saves += 1
            self.saved_values = dict(self.values)
            self.state = "saved"
            self.message = SapMessage("S", "Condition records saved")
        elif key == 0 and self.state == "initial":
            self.state = "combination"
        elif key == 0:
            self.dirty = False
            self.message = (SapMessage("E", "Invalid material") if self.validation_error else SapMessage("", ""))
            missing = [value for (name, row), value in sorted(self.values.items(), key=lambda cell: cell[0][1])
                       if name == 'ctxtKOMG-MATNR' and value in self.missing_materials and row not in self.deleted]
            if missing:
                self.missing_material = missing[0]
                self.message = SapMessage("E", f"Material {missing[0]} does not exist", "VK                  ")
                self.bar.MessageNumber = "056"
            elif not self.validation_error:
                rows = sorted(row for name, row in self.values if name == 'ctxtKOMG-MATNR' and row not in self.deleted)
                if self.sort_on_enter:
                    rows.sort(key=lambda row: self.values[('ctxtKOMG-MATNR', row)])
                positions = {old: new for new, old in enumerate(rows)}
                self.values = {(name, positions[row]): value for (name, row), value in self.values.items() if row in positions}
                self.deleted.clear()
                self.selected.clear()
        else:
            raise AssertionError(f"Unexpected VKey: {key}")

    def confirm_combination(self):
        self.state = "entries"

    def confirm_overlap(self):
        self.confirms += 1
        self.overlaps -= 1

    def delete_rows(self):
        self.deletions.append([self.values.get(('ctxtKOMG-MATNR', row)) for row in sorted(self.selected)])
        self.deleted.update(self.selected)
        # Like real VK11, retain the old GUI until every pending invalid row is removed.
        self.enter(0)

    def get_absolute_row(self, absolute):
        if not self.position <= absolute < min(self.position + self.visible, self.capacity):
            raise AssertionError("Row selection outside actual viewport")
        return TableRow(self, absolute)

    def findById(self, path, required=True):
        if path == "wnd[0]":
            return SimpleNamespace(sendVKey=self.enter)
        if path == "wnd[1]":
            if self.state == "combination":
                return self.key_popup
            if self.state == "saved" and (self.overlaps or self.unknown_popup):
                title = "Unexpected question" if self.unknown_popup else OVERLAP_DIALOG_TITLE
                return Control(title, "GuiModalWindow")
            return None
        if path == "wnd[1]/tbar[0]/btn[0]" and self.state == "combination":
            return Control(action=self.confirm_combination)
        if path == "wnd[1]/tbar[0]/btn[5]" and self.state == "saved":
            return Control(action=self.confirm_overlap)
        if path == TABLE_ID:
            return SimpleNamespace(VisibleRowCount=self.visible, RowCount=self.capacity,
                                   VerticalScrollbar=Scrollbar(self), GetAbsoluteRow=self.get_absolute_row)
        if path == DELETE_ROW_ID:
            return Control(action=self.delete_rows)
        if path == "wnd[0]/sbar":
            return self.bar
        if path in self.fields:
            return self.fields[path]
        match = re.fullmatch(re.escape(TABLE_ID) + r"/(\w+-\w+)\[(\d+),(\d+)\]", path)
        if match:
            name, _column, visible = match.groups()
            absolute = self.position + int(visible)
            if int(visible) >= self.visible or absolute >= self.capacity:
                raise AssertionError("A cell outside the actual viewport was accessed")
            return Cell(self, (name, absolute))
        if not required:
            return None
        raise AssertionError(f"Unexpected control: {path}")


class FakeSap:
    def __init__(self, **options):
        self.session = FakeSession(**options)
        self.opens = 0

    def go_transaction(self, code):
        assert code == "VK11"
        self.opens += 1
        self.session.state = "initial"
        self.session.message = SapMessage("", "")
        self.session.values, self.session.position, self.session.dirty = {}, 0, False
        self.session.selected.clear()
        self.session.deleted.clear()

    def status_bar(self):
        return self.session.message


class PricingRunnerTests(unittest.TestCase):
    def run_batch(self, sap, items, **kwargs):
        with patch("app.vk11_pricing_runner.time.sleep"):
            return Vk11PricingRunner(sap, logging.getLogger("pricing_test")).update_items(items, **kwargs)

    def test_fill_multiple_pages_then_save_once_and_confirm_btn5(self):
        items = pricing_items(8)
        sap = FakeSap(capacity=8, overlaps=8)
        prepared = []
        result = self.run_batch(sap, items, on_preparing=lambda item, index, total: prepared.append(item.row_number))
        self.assertEqual(result.status, "S")
        self.assertEqual((sap.opens, sap.session.saves, sap.session.confirms), (1, 1, 8))
        # Fill, then scan every page once before Save; last page offsets are clamped.
        self.assertEqual(sap.session.scrolls, [3, 5, 0, 3, 5])
        self.assertEqual(prepared, list(range(4, 12)))
        for index, item in enumerate(items):
            self.assertEqual(sap.session.saved_values[("ctxtKOMG-MATNR", index)], item.material)
            self.assertEqual(sap.session.saved_values[("txtKONP-KBETR", index)], item.amount)

    def test_sap_sorts_unsorted_materials_across_all_pages_before_single_save(self):
        items = pricing_items(153)
        for index, item in enumerate(items):
            item.material = f"MAT{152 - index:03}"
            item.amount = str(index + 1)
        sap = FakeSap(visible=14, capacity=166, sort_on_enter=True)
        self.run_batch(sap, items)
        self.assertEqual((sap.opens, sap.session.saves), (1, 1))
        saved = sap.session.saved_values
        actual = {saved[("ctxtKOMG-MATNR", row)]: saved[("txtKONP-KBETR", row)] for row in range(153)}
        self.assertEqual(actual, {item.material: item.amount for item in items})

    def test_known_duplicate_in_an_earlier_page_blocks_save(self):
        sap, items = FakeSap(), pricing_items(8)
        enter = sap.session.enter

        def corrupt_earlier_page(key):
            enter(key)
            if key == 0 and ("ctxtKOMG-MATNR", 7) in sap.session.values:
                sap.session.values[("ctxtKOMG-MATNR", 0)] = "MAT1"

        sap.session.enter = corrupt_earlier_page
        with self.assertRaisesRegex(PricingRowError, "material verification failed"):
            self.run_batch(sap, items)
        self.assertEqual(sap.session.saves, 0)

    def test_unexpected_material_still_blocks_save(self):
        sap, items = FakeSap(), pricing_items(2)
        enter = sap.session.enter

        def change_material(key):
            enter(key)
            if key == 0 and sap.session.state == "entries":
                sap.session.values[("ctxtKOMG-MATNR", 1)] = "WRONG"

        sap.session.enter = change_material
        with self.assertRaisesRegex(PricingRowError, "material verification failed"):
            self.run_batch(sap, items)
        self.assertEqual(sap.session.saves, 0)

    def test_stop_before_save_does_not_send_save(self):
        sap, stop = FakeSap(), Event()
        with self.assertRaises(PricingBatchStopped):
            self.run_batch(sap, pricing_items(3), stop_event=stop,
                           on_preparing=lambda *args: stop.set())
        self.assertEqual(sap.session.saves, 0)

    def test_validation_error_does_not_save(self):
        sap = FakeSap(validation_error=True)
        with self.assertRaises(PricingRowError):
            self.run_batch(sap, pricing_items(2))
        self.assertEqual(sap.session.saves, 0)

    def test_unreachable_row_does_not_overwrite_or_save(self):
        sap = FakeSap(capacity=3)
        with self.assertRaisesRegex(PricingRowError, "Cannot reach"):
            self.run_batch(sap, pricing_items(4))
        self.assertEqual(sap.session.saves, 0)
        self.assertEqual(sap.session.values[("ctxtKOMG-MATNR", 0)], "MAT0")

    def test_unknown_popup_is_not_confirmed_or_retried(self):
        sap = FakeSap(unknown_popup=True)
        with self.assertRaises(PricingSaveUnconfirmedError):
            self.run_batch(sap, pricing_items(1))
        self.assertEqual((sap.session.saves, sap.session.confirms), (1, 0))

    def test_reference_leading_zeros_cannot_be_silently_changed(self):
        sap, items = FakeSap(), pricing_items(1)
        items[0].reference = "000123"
        enter = sap.session.enter
        def normalise_reference(key):
            enter(key)
            if key == 0 and sap.session.state == "entries":
                sap.session.fields[REFERENCE_ID].Text = "123"
        sap.session.enter = normalise_reference
        with self.assertRaisesRegex(PricingRowError, "header differs"):
            self.run_batch(sap, items)
        self.assertEqual(sap.session.saves, 0)

    def test_missing_materials_are_excluded_then_valid_rows_save_once(self):
        items = pricing_items(8)
        sap = FakeSap(missing_materials={"MAT1", "MAT6"}, sort_on_enter=True)
        rejected = []
        result = self.run_batch(sap, items, on_row_error=lambda item, detail: rejected.append((item.row_number, detail)))
        self.assertEqual(result.status, "S")
        self.assertEqual((sap.opens, sap.session.saves), (1, 1))
        self.assertEqual([row for row, detail in rejected], [5, 10])
        saved = sap.session.saved_values
        materials = [value for (name, row), value in saved.items() if name == "ctxtKOMG-MATNR"]
        self.assertCountEqual(materials, [item.material for item in items if item.material not in sap.session.missing_materials])
        self.assertEqual(sap.session.material_writes, [item.material for item in items])
        self.assertEqual(sap.session.deletions, [["MAT1"], ["MAT6"]])
        for row in range(6):
            material = saved[("ctxtKOMG-MATNR", row)]
            item = next(item for item in items if item.material == material)
            self.assertEqual(saved[("txtKONP-KBETR", row)], item.amount)

    def test_all_missing_materials_do_not_save_or_loop(self):
        items = pricing_items(2)
        sap = FakeSap(missing_materials={item.material for item in items})
        rejected = []
        result = self.run_batch(sap, items, on_row_error=lambda item, detail: rejected.append(item.row_number))
        self.assertIsNone(result)
        self.assertEqual((sap.opens, sap.session.saves), (1, 0))
        self.assertEqual(rejected, [4, 5])

    def test_repeated_missing_material_reports_each_excel_row_once(self):
        items = pricing_items(3)
        items[1].material = items[0].material
        items[0].valid_to = "31.12.2026"
        items[1].valid_from = "01.01.2027"
        sap, rejected = FakeSap(missing_materials={"MAT0"}), []
        self.run_batch(sap, items, on_row_error=lambda item, detail: rejected.append(item.row_number))
        self.assertEqual(rejected, [4, 5])
        self.assertEqual((sap.opens, sap.session.saves), (1, 1))

    def test_missing_material_repeated_after_page_boundary_is_not_entered_again(self):
        items = pricing_items(8)
        items[3].material = items[0].material
        items[0].valid_to = "31.12.2026"
        items[3].valid_from = "01.01.2027"
        sap, rejected = FakeSap(missing_materials={"MAT0"}), []
        self.run_batch(sap, items, on_row_error=lambda item, detail: rejected.append(item.row_number))
        self.assertEqual(rejected, [4, 7])
        self.assertEqual((sap.opens, sap.session.saves), (1, 1))
        self.assertEqual(sap.session.material_writes.count("MAT0"), 1)
        self.assertEqual(sap.session.deletions, [["MAT0"]])

    def test_preselected_good_row_is_deselected_before_delete(self):
        sap = FakeSap(missing_materials={"MAT1"})
        enter = sap.session.enter
        def preselect_good_row(key):
            enter(key)
            if sap.session.message.status == "E":
                sap.session.selected.add(0)
        sap.session.enter = preselect_good_row
        self.run_batch(sap, pricing_items(3), on_row_error=lambda *args: None)
        self.assertEqual(sap.session.deletions, [["MAT1"]])
        self.assertEqual(sap.session.saved_values[("ctxtKOMG-MATNR", 0)], "MAT0")

    def test_bad_row_with_unexpected_dates_is_not_deleted(self):
        sap = FakeSap(missing_materials={"MAT1"})
        enter = sap.session.enter
        def change_dates(key):
            enter(key)
            if sap.session.message.status == "E":
                sap.session.values[("ctxtRV13A-DATAB", 1)] = "02.10.2026"
        sap.session.enter = change_dates
        with self.assertRaisesRegex(PricingRowError, "Cannot uniquely locate"):
            self.run_batch(sap, pricing_items(3), on_row_error=lambda *args: None)
        self.assertEqual((sap.session.saves, len(sap.session.deletions)), (0, 0))

    def test_failed_delete_stops_without_reopening_or_saving(self):
        sap = FakeSap(missing_materials={"MAT1"})
        sap.session.delete_rows = Mock()  # SAP ignores Delete Row; same error remains.
        with self.assertRaises(PricingRowError):
            self.run_batch(sap, pricing_items(3), on_row_error=lambda *args: None)
        sap.session.delete_rows.assert_called_once()
        self.assertEqual((sap.opens, sap.session.saves), (1, 0))

    def test_accidental_loss_of_good_row_is_detected_before_save(self):
        sap = FakeSap(missing_materials={"MAT1"})
        delete = sap.session.delete_rows
        def delete_extra_row():
            sap.session.selected.add(0)
            delete()
        sap.session.delete_rows = delete_extra_row
        with self.assertRaisesRegex(PricingRowError, "material verification failed"):
            self.run_batch(sap, pricing_items(3), on_row_error=lambda *args: None)
        self.assertEqual((sap.opens, sap.session.saves), (1, 0))

    def test_unknown_popup_after_delete_is_not_confirmed(self):
        sap = FakeSap(missing_materials={"MAT1"}, unknown_popup=True)
        delete = sap.session.delete_rows
        def popup_after_delete():
            delete()
            sap.session.state = "saved"
        sap.session.delete_rows = popup_after_delete
        with self.assertRaisesRegex(PricingRowError, "unexpected SAP dialog"):
            self.run_batch(sap, pricing_items(3), on_row_error=lambda *args: None)
        self.assertEqual((sap.session.saves, sap.session.confirms), (0, 0))

    def test_other_vk_errors_do_not_skip_or_retry(self):
        sap, rejected = FakeSap(missing_materials={"MAT0"}), []
        enter = sap.session.enter
        def other_vk_error(key):
            enter(key)
            sap.session.bar.MessageNumber = "999"
        sap.session.enter = other_vk_error
        with self.assertRaises(PricingRowError):
            self.run_batch(sap, pricing_items(2), on_row_error=lambda *args: rejected.append(args))
        self.assertEqual((sap.opens, sap.session.saves, len(rejected)), (1, 0, 0))

    def test_stop_after_missing_material_does_not_replay_or_save(self):
        sap, stop = FakeSap(missing_materials={"MAT0"}), Event()
        with self.assertRaises(PricingBatchStopped):
            self.run_batch(sap, pricing_items(2), stop_event=stop, on_row_error=lambda *args: stop.set())
        self.assertEqual((sap.opens, sap.session.saves), (1, 0))

    def test_row_error_callback_failure_blocks_save(self):
        sap = FakeSap(missing_materials={"MAT0"})
        def fail_to_persist(*args):
            raise OSError("Could not persist row error")
        with self.assertRaisesRegex(OSError, "persist row error"):
            self.run_batch(sap, pricing_items(2), on_row_error=fail_to_persist)
        self.assertEqual((sap.opens, sap.session.saves), (1, 0))
        self.assertEqual(sap.session.deletions, [])

    def test_missing_material_after_save_is_not_replayed(self):
        sap, rejected = FakeSap(), []
        enter = sap.session.enter
        def error_after_save(key):
            enter(key)
            if key == 11:
                sap.session.message = SapMessage("E", "Material MAT0 does not exist", "VK")
                sap.session.bar.MessageNumber = "056"
                sap.session.missing_material = "MAT0"
        sap.session.enter = error_after_save
        with self.assertRaises(PricingSaveUnconfirmedError):
            self.run_batch(sap, pricing_items(2), on_row_error=lambda *args: rejected.append(args))
        self.assertEqual((sap.opens, sap.session.saves, len(rejected)), (1, 1, 0))


class PricingFileAndProcessTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.source = make_source(self.root)
        self.config = AppConfig(SapConfig("test", "test", "240", "test", "test"),
                                EmailConfig("", 587, "", "", [], "", ""),
                                RuntimeConfig(dry_run=False, screenshot_on_error=False))

    def tearDown(self):
        self.temporary.cleanup()

    def execute(self, action, *, stop=None, source=None):
        runner, sap, progress = Mock(), Mock(), []
        runner.update_items.side_effect = action
        with (patch("app.pricing_process.read_logon_config", return_value=self.config),
              patch("app.pricing_process.SapGuiClient", return_value=sap),
              patch("app.pricing_process.Vk11PricingRunner", return_value=runner)):
            result = run_pricing_process(self.root / "unused.xlsx", source or self.source, self.root,
                                         stop_event=stop, progress_callback=progress.append)
        return result, runner, sap, progress

    @staticmethod
    def prepare(items, **options):
        for index, item in enumerate(items, 1):
            options["on_preparing"](item, index, len(items))

    def test_template_input_layout_and_text_identifiers(self):
        items = load_pricing(self.source)
        self.assertEqual(len(items), 3)
        self.assertEqual(items[0].customer, "00301955")
        self.assertEqual(items[0].valid_to, "31.12.9999")
        book = load_workbook(self.source)
        self.assertEqual(book.active.title, "ZP02_Upload")
        self.assertEqual(book.active.freeze_panes, "A4")
        book.close()

    def test_overlapping_input_rejected(self):
        book = load_workbook(self.source)
        book.active["A5"] = "MAT0"
        book.save(self.source)
        book.close()
        with self.assertRaisesRegex(ValueError, "overlapping"):
            load_pricing(self.source)

    def test_success_is_published_only_after_batch_save(self):
        def save(items, **options):
            self.prepare(items, **options)
            rows = load_pricing(self.root / "outputs/zp02_result.xlsx")
            self.assertEqual([item.upload_status for item in rows], ["Processing"] * 3)
            return SapMessage("S", "Saved all")
        result, runner, _sap, progress = self.execute(save)
        self.assertEqual((result.success_count, result.error_count, result.halted), (3, 0, False))
        runner.update_items.assert_called_once()
        self.assertEqual([row["success"] for row in progress if row["type"] == "progress"], [1, 2, 3])
        self.assertTrue(all(item.already_saved() for item in load_pricing(result.output_path)))

    def test_pre_save_error_discards_batch_and_marks_every_pending_row_error(self):
        def fail(items, **options):
            options["on_preparing"](items[0], 1, len(items))
            raise PricingRowError("Invalid material")
        result, runner, _sap, _progress = self.execute(fail)
        self.assertEqual((result.success_count, result.error_count, result.halted), (0, 3, False))
        runner.reset_to_vk11.assert_called_once()
        self.assertTrue(all(item.upload_status == "Error" for item in load_pricing(result.output_path)))

    def test_missing_row_error_is_persisted_and_only_other_rows_succeed(self):
        def save(items, **options):
            self.prepare(items, **options)
            options["on_row_error"](items[1], "Material MAT1 does not exist")
            rows = load_pricing(self.root / "outputs/zp02_result.xlsx")
            self.assertEqual([item.upload_status for item in rows], ["Processing", "Error", "Processing"])
            return SapMessage("S", "Saved valid rows")
        result, runner, _sap, progress = self.execute(save)
        self.assertEqual((result.success_count, result.error_count, result.halted), (2, 1, False))
        rows = load_pricing(result.output_path)
        self.assertEqual([item.upload_status for item in rows], ["Success", "Error", "Success"])
        self.assertEqual(rows[1].upload_message, "Material MAT1 does not exist")
        self.assertFalse(rows[1].saved_fingerprint)
        updates = [data for data in progress if data["type"] == "progress"]
        self.assertEqual([data["row"] for data in updates], [5, 4, 6])
        self.assertEqual((updates[-1]["success"], updates[-1]["error"]), (2, 1))

    def test_all_missing_rows_finish_with_errors_without_success(self):
        def reject_all(items, **options):
            for item in items:
                options["on_row_error"](item, f"Material {item.material} does not exist")
            return None
        result, *_ = self.execute(reject_all)
        self.assertEqual((result.success_count, result.error_count, result.halted), (0, 3, False))
        self.assertTrue(all(item.upload_status == "Error" for item in load_pricing(result.output_path)))

    def test_no_result_without_rejecting_all_rows_is_not_success(self):
        result, *_ = self.execute(lambda *args, **kwargs: None)
        self.assertEqual((result.success_count, result.error_count, result.halted), (0, 3, True))
        self.assertTrue(all(item.requires_review() for item in load_pricing(result.output_path)))

    def test_missing_row_error_survives_uncertain_save_of_other_rows(self):
        def uncertain(items, **options):
            options["on_row_error"](items[1], "Material MAT1 does not exist")
            raise PricingSaveUnconfirmedError("Unknown outcome")
        result, *_ = self.execute(uncertain)
        rows = load_pricing(result.output_path)
        self.assertEqual([item.upload_status for item in rows], ["Review Required", "Error", "Review Required"])
        self.assertEqual((result.success_count, result.error_count, result.halted), (0, 3, True))

    def test_missing_row_error_survives_stop_before_save(self):
        def cancel(items, **options):
            options["on_row_error"](items[1], "Material MAT1 does not exist")
            raise PricingBatchStopped("Stopped before Save")
        result, *_ = self.execute(cancel)
        rows = load_pricing(result.output_path)
        self.assertEqual([item.upload_status for item in rows], ["Not Saved", "Error", "Not Saved"])
        self.assertEqual((result.success_count, result.error_count, result.skipped_count), (0, 1, 2))

    def test_uncertain_batch_save_marks_all_for_review_and_halts(self):
        def uncertain(items, **options):
            self.prepare(items, **options)
            raise PricingSaveUnconfirmedError("Unknown outcome")
        result, runner, _sap, _progress = self.execute(uncertain)
        self.assertTrue(result.halted)
        self.assertEqual((result.success_count, result.error_count), (0, 3))
        self.assertTrue(all(item.requires_review() for item in load_pricing(result.output_path)))
        runner.reset_to_vk11.assert_not_called()

    def test_stop_discards_prepared_batch_without_claiming_success(self):
        stop = Event()
        def cancel(items, **options):
            options["on_preparing"](items[0], 1, len(items))
            stop.set()
            raise PricingBatchStopped("Stopped before Save")
        result, runner, _sap, _progress = self.execute(cancel, stop=stop)
        self.assertTrue(result.stopped)
        self.assertEqual((result.success_count, result.skipped_count), (0, 3))
        runner.reset_to_vk11.assert_called_once()
        rows = load_pricing(result.output_path)
        self.assertTrue(all(item.upload_status == "Not Saved" and not item.requires_review() for item in rows))

    def test_success_reupload_skips_without_sap_connection(self):
        def save(items, **options):
            self.prepare(items, **options)
            return SapMessage("S", "Saved")
        result, *_ = self.execute(save)
        source = self.root / "previous.xlsx"
        source.write_bytes(result.output_path.read_bytes())
        result, runner, sap, _progress = self.execute(None, source=source)
        self.assertEqual((result.success_count, result.skipped_count), (0, 3))
        runner.update_items.assert_not_called()
        sap.connect.assert_not_called()

    def test_changed_success_requires_review(self):
        item = load_pricing(self.source)[0]
        result = self.root / "previous.xlsx"
        writer = PricingStatusWriter(self.source, result)
        item.upload_status, item.saved_fingerprint = "Success", item.fingerprint()
        writer.set_item_status(item)
        writer.save()
        writer.close()
        book = load_workbook(result)
        book.active["E4"] = 8
        book.save(result)
        book.close()
        changed = load_pricing(result)[0]
        self.assertTrue(changed.requires_review())
        self.assertFalse(changed.already_saved())


class PricingMigrationTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.path = Path(self.temporary.name) / "tasks.sqlite3"
        self.store = TaskStore(self.path)
        self.store.initialize()
        # Create the exact pre-pricing CHECK constraint in this empty fixture DB.
        with self.store.connection() as connection:
            schema = connection.execute("SELECT sql FROM sqlite_master WHERE name='tasks'").fetchone()[0]
            connection.execute("DROP TABLE tasks")
            connection.execute(schema.replace("'mm02','bom','pricing','miro'", "'mm02','bom'"))
            connection.execute("PRAGMA user_version=3")
        self.store.create("a" * 32, "mm02", "info_record_flag", "old.xlsx", 5, 5,
                          flag_complete="off", flag_purchasing_org="keep")
        self.store.progress("a" * 32, {"type": "progress", "row": 4, "material": "MAT", "info_record": "5300001",
                                      "status": "Success", "success": 1, "error": 0, "skipped": 0})
        self.store.finish("a" * 32, "completed", "old history")
        self.store.pause(True, "existing pause")

    def tearDown(self):
        self.temporary.cleanup()

    def test_migration_preserves_history_flags_pause_and_foreign_keys(self):
        self.store.initialize()
        backup = self.path.with_name(self.path.name + ".pre-pricing.bak")
        self.assertTrue(backup.exists())
        backup_bytes = backup.read_bytes()
        self.store.initialize()
        self.assertEqual(backup.read_bytes(), backup_bytes)
        self.assertEqual(self.store.get("a" * 32)["flag_complete"], "off")
        self.assertEqual(self.store.rows("a" * 32)[0]["info_record"], "5300001")
        self.assertEqual(self.store.snapshot("mm02")["queue"]["reason"], "existing pause")
        task = self.store.create("b" * 32, "pricing", "zp02", "new.xlsm", None, 3)
        self.assertEqual(task["kind"], "pricing")
        with self.store.connection() as connection:
            self.assertEqual(connection.execute("PRAGMA user_version").fetchone()[0], 5)
            self.assertEqual(connection.execute("PRAGMA foreign_key_check").fetchall(), [])
        self.store.progress("b" * 32, {"type": "progress", "row": 4, "material": "M", "status": "Success", "success": 1})
        self.store.request_stop("b" * 32)
        self.store.delete("b" * 32)
        self.assertEqual(self.store.rows("b" * 32), [])
        self.assertEqual(len(self.store.rows("a" * 32)), 1)

    def test_failed_migration_rolls_back_parent_and_child_rows(self):
        with self.store.connection() as connection:
            connection.set_authorizer(lambda action, *args: sqlite3.SQLITE_DENY
                                      if action == sqlite3.SQLITE_ALTER_TABLE else sqlite3.SQLITE_OK)
            with self.assertRaises(sqlite3.DatabaseError):
                self.store._migrate_pricing_kind(connection)
            connection.set_authorizer(None)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM tasks").fetchone()[0], 1)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM task_rows").fetchone()[0], 1)
            self.assertEqual(connection.execute("PRAGMA foreign_key_check").fetchall(), [])
            self.assertEqual(connection.execute("PRAGMA foreign_keys").fetchone()[0], 1)


if __name__ == "__main__":
    unittest.main()
