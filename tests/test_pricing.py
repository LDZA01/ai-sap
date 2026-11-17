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
    TABLE_ID, PricingBatchStopped, PricingRowError, PricingSaveUnconfirmedError, Vk11PricingRunner,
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
    def __init__(self, visible=3, capacity=8, overlaps=0, unknown_popup=False, validation_error=False):
        self.visible, self.capacity = visible, capacity
        self.overlaps, self.unknown_popup = overlaps, unknown_popup
        self.validation_error = validation_error
        self.position, self.saves, self.confirms = 0, 0, 0
        self.scrolls, self.values = [], {}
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
        else:
            raise AssertionError(f"Unexpected VKey: {key}")

    def confirm_combination(self):
        self.state = "entries"

    def confirm_overlap(self):
        self.confirms += 1
        self.overlaps -= 1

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
                                   VerticalScrollbar=Scrollbar(self))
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
        self.assertEqual(sap.session.scrolls, [3, 5])  # Last page is clamped; use its real offset.
        self.assertEqual(prepared, list(range(4, 12)))
        for index, item in enumerate(items):
            self.assertEqual(sap.session.saved_values[("ctxtKOMG-MATNR", index)], item.material)
            self.assertEqual(sap.session.saved_values[("txtKONP-KBETR", index)], item.amount)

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
            connection.execute(schema.replace("'mm02','bom','pricing'", "'mm02','bom'"))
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
            self.assertEqual(connection.execute("PRAGMA user_version").fetchone()[0], 4)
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
