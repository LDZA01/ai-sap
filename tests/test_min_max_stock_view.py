from __future__ import annotations

import re
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

from app.min_max_stock_reader import MinMaxStockItem
from app.mm02_min_max_stock_runner import FIELD_IDS, MinMaxStockRowError, Mm02MinMaxStockRunner
from app.sap_gui import SapMessage


class ViewRow:
    def __init__(self, session, absolute):
        self.session = session
        self.absolute = absolute

    @property
    def Selected(self):
        return self.absolute in self.session.selected

    @Selected.setter
    def Selected(self, value):
        if value:
            self.session.selected.add(self.absolute)
        else:
            self.session.selected.discard(self.absolute)


class ViewCell:
    def __init__(self, session, absolute):
        self.session = session
        self.absolute = absolute

    @property
    def Text(self):
        return self.session.names[self.absolute]

    def SetFocus(self):
        self.session.focus = self.absolute


class ViewTable:
    def __init__(self, session):
        self.session = session
        self.generation = session.generation

    def _check(self):
        if self.generation != self.session.generation:
            raise RuntimeError("Stale table reference after scrolling")

    @property
    def RowCount(self):
        self._check()
        return self.session.row_count

    @property
    def VisibleRowCount(self):
        self._check()
        return self.session.visible

    @property
    def VerticalScrollbar(self):
        self._check()
        return self

    @property
    def Position(self):
        self._check()
        return self.session.position

    @Position.setter
    def Position(self, requested):
        self._check()
        self.session.scrolls.append(requested)
        self.session.position = min(max(requested, 0), self.Maximum)
        self.session.generation += 1

    @property
    def Maximum(self):
        self._check()
        return max(0, len(self.session.names) - self.VisibleRowCount)

    def GetAbsoluteRow(self, absolute):
        self._check()
        if not self.Position <= absolute < min(self.Position + self.VisibleRowCount, self.RowCount):
            raise RuntimeError("Absolute row is not visible")
        return ViewRow(self.session, absolute)

    def GetCell(self, row, column):
        raise RuntimeError("SAP error 613: The method got an invalid argument")


class ViewSession:
    def __init__(self, names, visible=17, position=0):
        self.names = names
        self.row_count = len(names)
        self.visible = visible
        self.position = position
        self.generation = 0
        self.selected = set(range(len(names)))
        self.focus = None
        self.continued = []
        self.deselections = 0
        self.scrolls = []
        self.text_reads = []
        self.fields = {FIELD_IDS[name]: SimpleNamespace(Text="")
                       for name in ("material", "plant", "minimum", "maximum")}
        self.fields[FIELD_IDS["maximum"]].SetFocus = Mock()

    def findById(self, control_id):
        if control_id == FIELD_IDS["view_table"]:
            return ViewTable(self)
        match = re.fullmatch(re.escape(FIELD_IDS["view_table"]) + r"/txtMSICHTAUSW-DYTXT\[0,(\d+)\]", control_id)
        if match:
            visible = int(match[1])
            absolute = self.position + visible
            if visible >= self.visible or absolute >= len(self.names):
                raise RuntimeError("Text control is not visible")
            self.text_reads.append(absolute)
            return ViewCell(self, absolute)
        if control_id == FIELD_IDS["continue"]:
            return SimpleNamespace(Press=lambda: self.continued.append(set(self.selected)))
        if control_id == FIELD_IDS["deselect_views"]:
            def clear():
                self.selected.clear()
                self.deselections += 1
                self.generation += 1
            return SimpleNamespace(Press=clear)
        if control_id == "wnd[0]":
            return SimpleNamespace(sendVKey=Mock())
        return self.fields[control_id]


class MinMaxStockViewTests(unittest.TestCase):
    def runner(self, names, visible=17, position=0):
        session = ViewSession(names, visible, position)
        sap = SimpleNamespace(session=session, dismiss_scripting_warning=Mock(),
                              status_bar=Mock(return_value=SapMessage("S", "Ready")))
        return Mm02MinMaxStockRunner(sap, Mock()), session

    def test_exact_selection_with_clamped_pages_and_recreated_controls(self):
        for target in (0, 5, 11, 16, 17, 23):
            for position in (0, 7):
                with self.subTest(target=target, position=position):
                    names = [f"Other view {i}" for i in range(24)]
                    names[target] = "  MRP   1  "
                    names[(target + 1) % len(names)] = "MRP 10"
                    runner, session = self.runner(names, position=position)
                    runner._select_stock_view()
                    self.assertEqual(session.selected, {target})
                    self.assertEqual(session.focus, target)
                    self.assertEqual(session.deselections, 1)
                    self.assertEqual(session.text_reads[-1], target)
                    if position == 0 and target < session.visible:
                        self.assertEqual(session.scrolls, [])

    def test_not_found_does_not_continue(self):
        for names in (["MRP 10", "MRP 2"], [f"Other view {i}" for i in range(24)]):
            with self.subTest(names=names):
                runner, session = self.runner(names)
                with self.assertRaises(MinMaxStockRowError):
                    runner._select_stock_view()
                self.assertEqual(session.continued, [])

    def test_reported_extra_rows_do_not_trigger_scroll_after_mrp1_found(self):
        # Actual popup reports 36 rows / 17 visible; MRP 1 is already visible.
        names = [f"Other view {i}" for i in range(17)]
        names[5] = "MRP 1"
        runner, session = self.runner(names)
        session.row_count = 36
        runner._select_stock_view()
        self.assertEqual(session.selected, {5})
        self.assertEqual(session.scrolls, [])
        self.assertEqual(session.text_reads, list(range(6)))

    @patch("app.mm02_min_max_stock_runner.time.sleep")
    def test_update_presses_continue_after_verified_selection(self, sleep):
        runner, session = self.runner(["Basic Data 1", "MRP 10", "MRP 1", "MRP 2"], visible=3)
        runner.reset_to_mm02 = Mock()
        saved = SapMessage("S", "Saved")
        runner._save_item = Mock(return_value=saved)
        item = MinMaxStockItem(row_number=2, material="123", plant="PDL2", minimum="1", maximum="2")
        self.assertIs(runner.update_item(item), saved)
        self.assertEqual(session.continued, [{2}, {2}])
        self.assertEqual(session.fields[FIELD_IDS["plant"]].Text, "PDL2")
        runner._save_item.assert_called_once_with(item)


if __name__ == "__main__":
    unittest.main()
