from __future__ import annotations

import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig
from app.runner import run_process
from app.sap_gui import SapMessage


class BomQueueTests(unittest.TestCase):
    def test_stop_finishes_current_bom_group_and_preserves_remaining_rows(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            book = Workbook()
            book.active.append(["Material", "Plant", "BOM_Usage", "Valid_From", "Component", "Component_Quantity", "Item_Category"])
            book.active.append(["M1", "1000", "1", "01.10.2026", "C1", 1, "L"])
            book.active.append(["M1", "1000", "1", "01.10.2026", "C2", 1, "L"])
            book.active.append(["M2", "1000", "1", "01.10.2026", "C3", 1, "L"])
            path = root / "bom.xlsx"
            book.save(path)
            book.close()
            config = AppConfig(SapConfig("test", "test", "test", "test", "test"),
                               EmailConfig("", 587, "", "", [], "", ""),
                               RuntimeConfig(dry_run=False, screenshot_on_error=False, send_email=False,
                                             output_folder="unused-output", log_folder="unused-log"))
            stop = threading.Event()
            sap, cs01 = Mock(), Mock()

            def create_bom(group):
                self.assertEqual(len(group.items), 2)
                stop.set()
                return SapMessage("S", "Saved")

            cs01.create_bom.side_effect = create_bom
            progress = []
            with (patch("app.runner.read_config", return_value=config),
                  patch("app.runner.SapGuiClient", return_value=sap),
                  patch("app.runner.Cs01Runner", return_value=cs01)):
                result = run_process(root / "config.xlsx", path, root, stop, progress.append, artifact_dir=root)
            self.assertTrue(result.stopped)
            self.assertFalse(result.halted)
            self.assertEqual(result.success_count, 1)
            cs01.create_bom.assert_called_once()
            sap.close.assert_called_once()
            self.assertEqual(progress[0]["total"], 2)
            self.assertEqual(result.output_path.parent, root / "outputs")
            result_book = load_workbook(result.output_path)
            headers = {cell.value: cell.column for cell in result_book.active[1]}
            self.assertEqual([result_book.active.cell(row, headers["Output_Status"]).value for row in (2, 3, 4)],
                             ["SUCCESS", "SUCCESS", None])
            result_book.close()


if __name__ == "__main__":
    unittest.main()
