"""Offline tests for the PP Loading Date Save, ZPPPN002, and Webapp return flow."""

from datetime import date
from pathlib import Path
import sys
import tempfile
from threading import Event
from types import ModuleType
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app.models import RunResult
from app.pploadingdate import runner, sap_check, webapp
from app.pploadingdate.files import fingerprint


HEADERS = ["number_range", "prod_date", "load_date", "status", "rpa", "teco"]


def make_workbook(path, rows):
    book = Workbook()
    sheet = book.active
    sheet.title = "Sheet1"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


class FakeSapControl:
    def __init__(self, session, control_id):
        self.session = session
        self.control_id = control_id
        self._text = ""

    def SetFocus(self):
        return None

    @property
    def Text(self):
        if self.control_id == sap_check.OPENED_ORDER_FIELD:
            return self.session.current_order
        if self.control_id == "wnd[0]/sbar":
            return self.session.status_text
        if self.control_id == "wnd[0]/tbar[1]/btn[8]":
            return "Execute"
        return self._text

    @Text.setter
    def Text(self, value):
        self._text = str(value)
        if self.control_id == sap_check.ORDER_FIELD:
            self.session.current_order = self._text
        if self.control_id == "wnd[0]/usr/ctxtP_INFILE":
            self.session.upload_path = self._text
        if self.control_id in (sap_check.PRODUCTION_DATE_FIELD, sap_check.LOADING_DATE_FIELD):
            self.session.active_date_field = self.control_id

    @property
    def MessageType(self):
        return self.session.status_type

    def Select(self):
        return None

    def Press(self):
        if self.control_id == "wnd[0]/tbar[1]/btn[8]":
            self.session.execute_count += 1
            self.session.status_type = "S"
            self.session.status_text = "ZPPPN002 completed"

    def sendVKey(self, key):
        self.session.sendVKey(key)


class FakeSapSession:
    def __init__(self):
        self.Busy = False
        self.current_order = ""
        self.status_type = ""
        self.status_text = ""
        self.active_date_field = ""
        self.upload_path = ""
        self.save_count = 0
        self.save_attempts = 0
        self.execute_count = 0
        self.transactions = []
        self.controls = {}
        self.window = FakeSapControl(self, "wnd[0]")

    def findById(self, control_id, *_):
        if control_id == "wnd[1]":
            return None
        if control_id == "wnd[0]":
            return self.window
        if control_id == "wnd[0]/sbar":
            return self.controls.setdefault(control_id, FakeSapControl(self, control_id))
        valid = {
            "wnd[0]/tbar[0]/okcd",
            sap_check.ORDER_FIELD,
            sap_check.OPENED_ORDER_FIELD,
            sap_check.PRODUCTION_DATE_TAB,
            sap_check.PRODUCTION_DATE_FIELD,
            sap_check.LOADING_DATE_TAB,
            sap_check.LOADING_DATE_FIELD,
            "wnd[0]/usr/ctxtP_INFILE",
            "wnd[0]/tbar[1]/btn[8]",
        }
        if control_id not in valid:
            return None
        return self.controls.setdefault(control_id, FakeSapControl(self, control_id))

    def StartTransaction(self, transaction):
        self.transactions.append(transaction)
        self.active_date_field = ""
        self.status_type = ""
        self.status_text = ""

    def sendVKey(self, key):
        if key == 11:
            self.save_attempts += 1
            if self.current_order == "789":
                self.status_type = "E"
                self.status_text = "Order 789 is locked"
            else:
                self.save_count += 1
                self.status_type = "S"
                self.status_text = f"Order {self.current_order} saved"
        elif key == 0:
            if (self.active_date_field == sap_check.PRODUCTION_DATE_FIELD
                    and self.current_order == "456"):
                self.status_type = "E"
                self.status_text = "Start date must not be later than finish date"
            self.active_date_field = ""


class FakeSapClient:
    def __init__(self, session):
        self.session = session
        self.closed = False

    def connect(self):
        return None

    def close_opened_session(self):
        return True

    def close(self):
        self.closed = True


class PPLoadingDateOfflineTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)

    def test_offline_runner_saves_executes_and_returns_clean_plan_file(self):
        source_folder = self.root / "Input"
        success_folder = self.root / "success"
        source_folder.mkdir()
        source = source_folder / "แผนผลิต MDF 27 Nov.xlsx"
        make_workbook(source, [["source", date(2026, 12, 1), date(2026, 12, 2), "", "", ""]])

        downloaded = self.root / "downloaded.xlsx"
        make_workbook(downloaded, [
            [123, date(2026, 12, 1), date(2026, 12, 2), "", "", ""],
            [456, date(2026, 12, 3), date(2026, 12, 2), "", "", ""],
            [789, date(2026, 12, 1), date(2026, 12, 2), "", "", ""],
        ])
        source_fp = fingerprint(source)
        job = {
            "id": "task-1", "source_path": str(source), "source_folder": str(source_folder),
            "source_size": source_fp["size"], "source_sha256": source_fp["sha256"],
            "success_folder": str(success_folder), "sap_profile_id": "profile-1",
            "sap_profile_revision": 1, "webapp_username": "offline-user",
            "webapp_url": "https://app.panelplus.com/bi_service/#/login",
        }

        class FakeStore:
            def pploadingdate_job(self, task_id):
                return job

            def miro_profile(self, profile_id):
                return {"id": profile_id, "revision": 1,
                        "credential_mode": "windows_credential_manager"}

        session = FakeSapSession()
        client = FakeSapClient(session)
        upload_calls = []

        def fake_import(snapshot, download_dir, settings, password, stop_event, progress, *, plan_filename):
            self.assertEqual(Path(snapshot).name, "source.xlsx")
            self.assertEqual(plan_filename, source.name)
            return webapp.WebappImportResult(downloaded, "แผนผลิต MDF")

        def fake_upload(path, plan_name, settings, password, stop_event, progress):
            path = Path(path)
            self.assertEqual(plan_name, "แผนผลิต MDF")
            self.assertEqual(path.name, "แผนผลิต MDF.xlsx")
            self.assertEqual(path.parent.name, "webapp-upload")
            book = load_workbook(path, data_only=False)
            try:
                headers = [cell.value for cell in book["Sheet1"][1]]
                self.assertNotIn("Massage", headers)
                self.assertEqual(book["Sheet1"][2][3].value, "Y")
                self.assertEqual(book["Sheet1"][3][3].value, "N")
                self.assertEqual(book["Sheet1"][4][3].value, "N")
                self.assertEqual(book["Sheet1"].max_row - 1, 3)
            finally:
                book.close()

            zpp_path = Path(session.upload_path)
            self.assertEqual(zpp_path.name, "PPLOAD.xlsx")
            self.assertLessEqual(len(str(zpp_path)), sap_check.MAX_ZPP_INPUT_PATH_LENGTH)
            self.assertEqual(zpp_path.parents[2].name, "data")
            self.assertEqual(zpp_path.parents[1].name, "temp")
            self.assertFalse(zpp_path.exists(), "SAP Temp copy should be removed after successful Execute")
            zpp_audit_path = path.parent.parent / "zpppn002" / "PPLOAD.xlsx"
            self.assertTrue(zpp_audit_path.is_file())
            zpp_book = load_workbook(zpp_audit_path, data_only=False)
            try:
                zpp_sheet = zpp_book["Sheet1"]
                zpp_headers = [cell.value for cell in zpp_sheet[1]]
                self.assertNotIn("Massage", zpp_headers)
                self.assertEqual(zpp_sheet.max_row - 1, 1)
                self.assertEqual((zpp_sheet.cell(2, 4).value, zpp_sheet.cell(2, 5).value), ("Y", "Y"))
            finally:
                zpp_book.close()
            upload_calls.append((path, plan_name))

        fake_profile = {"id": "profile-1", "revision": 1,
                        "credential_mode": "windows_credential_manager"}
        task = {"id": "task-1"}
        events = []
        with (
            patch.object(runner, "import_and_download", side_effect=fake_import),
            patch.object(runner, "upload_processed_workbook", side_effect=fake_upload),
            patch.object(runner, "validate_profile"),
            patch.object(runner, "read_sap_password", return_value="sap-test"),
            patch.object(runner, "read_password", return_value="web-test"),
            patch.object(sap_check, "_validate_profile_for_job", return_value=fake_profile),
            patch.object(sap_check, "sap_config", return_value=object()),
            patch.object(sap_check, "verify_target", return_value=True),
            patch.object(sap_check, "MiroSapClient", return_value=client),
            patch.object(sap_check, "_paste_clipboard_text",
                         side_effect=lambda control, value: setattr(control, "Text", value)) as clipboard_paste,
            patch.object(sap_check, "_dismiss_excel_no_prompt", return_value=False),
        ):
            result = runner.run_import_job(FakeStore(), task, self.root / "task", Event(), events.append)

        clipboard_paste.assert_not_called()
        self.assertIsInstance(result, RunResult)
        self.assertFalse(result.halted, result.halt_reason)
        self.assertFalse(result.stopped)
        self.assertEqual((result.success_count, result.error_count, result.skipped_count), (1, 1, 1))
        self.assertEqual(session.save_count, 1)
        self.assertEqual(session.save_attempts, 2)
        self.assertEqual(session.execute_count, 1)
        self.assertIn("ZPPPN002", session.transactions)
        self.assertEqual(len(upload_calls), 1)
        self.assertFalse(source.exists())
        self.assertTrue((success_folder / source.name).is_file())

        report = load_workbook(result.output_path, data_only=False)
        try:
            sheet = report["Sheet1"]
            self.assertEqual(sheet.cell(1, 7).value, "Massage")
            self.assertIn(sheet.cell(2, 7).value, (None, ""))
            self.assertTrue(sheet.cell(3, 7).value.startswith("SKIP:"))
            self.assertEqual((sheet.cell(3, 4).value, sheet.cell(3, 5).value), ("N", "N"))
            self.assertTrue(sheet.cell(4, 7).value.startswith("ERROR:"))
            self.assertEqual((sheet.cell(4, 4).value, sheet.cell(4, 5).value), ("N", "N"))
        finally:
            report.close()

    def test_zpp_rejects_long_path_before_opening_transaction(self):
        zpp_folder = self.root / ("deepfolder" * 4) / ("deepfolder" * 4)
        zpp_folder.mkdir(parents=True)
        zpp_path = zpp_folder / "PPLOAD.xlsx"
        make_workbook(zpp_path, [[1, date(2026, 12, 1), date(2026, 12, 2), "Y", "Y", ""]])
        log_path = self.root / "pploadingdate.log"
        session = FakeSapSession()

        self.assertGreater(len(str(zpp_path)), sap_check.MAX_ZPP_INPUT_PATH_LENGTH)
        with self.assertRaisesRegex(sap_check.SapCheckError, "Path.*ยาว"):
            sap_check._run_zpppn002(session, zpp_path, log_path)
        self.assertEqual(session.transactions, [])

    def test_final_webapp_import_uses_selected_plan_without_opening_a_browser(self):
        workbook_path = self.root / "MDF 1.xlsx"
        make_workbook(workbook_path, [[1, date(2026, 12, 1), date(2026, 12, 2), "Y", "Y", ""]])

        class FakeDriver:
            def __init__(self):
                self.urls = []
                self.closed = False

            def set_page_load_timeout(self, timeout):
                self.timeout = timeout

            def get(self, url):
                self.urls.append(url)

            def quit(self):
                self.closed = True

        driver = FakeDriver()
        selections = []
        with (
            patch("selenium.webdriver.Chrome", return_value=driver),
            patch.object(webapp, "_login_if_needed"),
            patch.object(webapp, "_select_ppl_plan", side_effect=lambda d, name: "MDF 1"),
            patch.object(webapp, "_select_source_file", side_effect=lambda d, path: selections.append(Path(path))),
            patch.object(webapp, "_click_plan_import") as click_import,
            patch.object(webapp, "_dismiss_bi_upload_success"),
        ):
            uploaded = webapp.upload_processed_workbook(
                workbook_path, "MDF 1",
                {"webapp_url": "https://app.panelplus.com/bi_service/#/login",
                 "webapp_username": "offline-user"},
                "offline-password", Event(), lambda event: None,
            )

        self.assertTrue(uploaded)
        self.assertEqual(driver.urls, ["https://app.panelplus.com/bi_service/#/login"])
        self.assertEqual(selections, [workbook_path.resolve()])
        click_import.assert_called_once_with(driver)
        self.assertTrue(driver.closed)

    def test_final_webapp_import_clicks_import_button_not_upload_button(self):
        class FakeButton:
            def __init__(self, text):
                self.text = text
                self.clicked = False

            def is_displayed(self):
                return True

            def is_enabled(self):
                return True

            def get_attribute(self, name):
                return None

            def click(self):
                self.clicked = True

        class FakeDriver:
            def __init__(self):
                self.buttons = [FakeButton("Upload"), FakeButton("Import")]

            def find_elements(self, by, selector):
                self.asserted_query = (by, selector)
                return self.buttons

        driver = FakeDriver()
        webapp._click_plan_import(driver)

        self.assertEqual(driver.asserted_query, ("css selector", "button"))
        self.assertFalse(driver.buttons[0].clicked)
        self.assertTrue(driver.buttons[1].clicked)

    def test_webapp_rejects_report_column_and_wrong_result_filename(self):
        report_path = self.root / "MDF 1.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.title = "Sheet1"
        sheet.append(HEADERS + ["Massage"])
        sheet.append([1, date(2026, 12, 1), date(2026, 12, 2), "Y", "Y", "", "review only"])
        book.save(report_path)
        book.close()
        settings = {"webapp_url": "https://app.panelplus.com/bi_service/#/login",
                    "webapp_username": "offline-user"}
        with self.assertRaisesRegex(RuntimeError, "ไม่มีคอลัมน์รายงาน Massage"):
            webapp.upload_processed_workbook(report_path, "MDF 1", settings, "test", Event(), lambda _: None)

        clean_path = self.root / "wrong-name.xlsx"
        make_workbook(clean_path, [[1, date(2026, 12, 1), date(2026, 12, 2), "Y", "Y", ""]])
        with self.assertRaisesRegex(RuntimeError, "ชื่อไฟล์ผลต้องตรงกับชื่อแผน"):
            webapp.upload_processed_workbook(clean_path, "MDF 1", settings, "test", Event(), lambda _: None)

    def test_source_name_maps_to_longest_matching_plan(self):
        plan = webapp._plan_for_filename(
            "Planning_MFC_20_Nov_2026.xlsx", ["MDF 1", "Planning", "Planning_MFC"]
        )
        self.assertEqual(plan, "Planning_MFC")

    def test_sap_path_clipboard_paste_supports_unicode_without_real_clipboard(self):
        clipboard = ModuleType("win32clipboard")
        constants = ModuleType("win32con")
        keyboard = ModuleType("win32api")
        events = []
        values = {}
        constants.CF_UNICODETEXT = 13
        constants.VK_CONTROL = 17
        constants.KEYEVENTF_KEYUP = 2
        clipboard.OpenClipboard = lambda: events.append("open")
        clipboard.EmptyClipboard = lambda: events.append("empty")
        clipboard.SetClipboardData = lambda kind, value: values.update({kind: value})
        clipboard.CloseClipboard = lambda: events.append("close")
        keyboard.keybd_event = lambda key, scan, flags, extra: events.append((key, flags))

        class FocusTarget:
            def SetFocus(self):
                events.append("focus")

        with patch.dict(sys.modules, {
            "win32clipboard": clipboard,
            "win32con": constants,
            "win32api": keyboard,
        }):
            sap_check._paste_clipboard_text(FocusTarget(), r"D:\tasks\แผนผลิต MDF.xlsx")

        self.assertEqual(values[constants.CF_UNICODETEXT], r"D:\tasks\แผนผลิต MDF.xlsx")
        self.assertIn("focus", events)
        self.assertEqual(events[-8:], [
            (constants.VK_CONTROL, 0), (ord("A"), 0),
            (ord("A"), constants.KEYEVENTF_KEYUP),
            (constants.VK_CONTROL, constants.KEYEVENTF_KEYUP),
            (constants.VK_CONTROL, 0), (ord("V"), 0),
            (ord("V"), constants.KEYEVENTF_KEYUP),
            (constants.VK_CONTROL, constants.KEYEVENTF_KEYUP),
        ])
        self.assertTrue(sap_check._same_windows_path(
            r"D:\Tasks\PPLOAD.xlsx", "d:/tasks/PPLOAD.xlsx "
        ))
        self.assertFalse(sap_check._same_windows_path(
            r"D:\Tasks\PPLOAD.xlsx", r"D:\Tasks\oldPPLOAD.xlsx"
        ))


if __name__ == "__main__":
    unittest.main()
