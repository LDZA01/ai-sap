from __future__ import annotations

import time

from app.min_max_stock_reader import MinMaxStockItem
from app.sap_gui import SapGuiClient, SapMessage


# Keep the field IDs from edit_min_max_stock.vbs; locate the view by its name.
VIEW_NAME = "MRP 1"
SAVE_TIMEOUT = 5.0
MAX_SAVE_ATTEMPTS = 2
REORDER_POINT_NOTICE = "reorder point considered only with reorder point or time-phased planning"
FIELD_IDS = {
    "material": "wnd[0]/usr/ctxtRMMG1-MATNR",
    "view_table": "wnd[1]/usr/tblSAPLMGMMTC_VIEW",
    "view_text": "wnd[1]/usr/tblSAPLMGMMTC_VIEW/txtMSICHTAUSW-DYTXT[0,{row}]",
    "deselect_views": "wnd[1]/tbar[0]/btn[19]",
    "continue": "wnd[1]/tbar[0]/btn[0]",
    "plant": "wnd[1]/usr/ctxtRMMG1-WERKS",
    "tabs": "wnd[0]/usr/tabsTABSPR1",
    "minimum": "wnd[0]/usr/tabsTABSPR1/tabpSP12/ssubTABFRA1:SAPLMGMM:2000/subSUB3:/SAPAPO/SAPLPPDS_MAT_ENH:0001/txtMARC-MINBE",
    "maximum": "wnd[0]/usr/tabsTABSPR1/tabpSP12/ssubTABFRA1:SAPLMGMM:2000/subSUB4:SAPLMGD1:2483/txtMARC-MABST",
}


class MinMaxStockRowError(RuntimeError):
    pass


class MinMaxStockSaveUnconfirmedError(RuntimeError):
    """A save was attempted without confirmation; pause instead of replaying it."""


class Mm02MinMaxStockRunner:
    def __init__(self, sap: SapGuiClient, log):
        self.sap = sap
        self.log = log

    def _stage(self, item: MinMaxStockItem, stage: str) -> None:
        self.log.info("Row %s material=%s plant=%s stage=%s", item.row_number, item.material, item.plant, stage)
        self.sap.dismiss_scripting_warning()

    def _check_status(self, stage: str) -> SapMessage:
        message = self.sap.status_bar()
        if message.status in {"E", "A"}:
            raise MinMaxStockRowError(f"{stage}: {message.message or message.result or 'SAP returned an error'}")
        return message

    @staticmethod
    def _normalise_text(text: str) -> str:
        return " ".join(str(text or "").split()).casefold()

    def _select_stock_view(self) -> None:
        """Clear previous selections and select only the exact MRP 1 view."""
        started = time.monotonic()
        session = self.sap.session
        # Verified on the actual MM02 popup: Deselect All (Shift+F7).
        session.findById(FIELD_IDS["deselect_views"]).Press()
        table = session.findById(FIELD_IDS["view_table"])
        if int(table.VerticalScrollbar.Position) != 0:
            table.VerticalScrollbar.Position = 0
            table = session.findById(FIELD_IDS["view_table"])
        expected = self._normalise_text(VIEW_NAME)
        seen = set()
        scanned = 0
        while True:
            first = int(table.VerticalScrollbar.Position)
            if first in seen:
                break
            seen.add(first)
            visible_rows = min(int(table.VisibleRowCount), int(table.RowCount) - first)
            for visible in range(visible_rows):
                cell = session.findById(FIELD_IDS["view_text"].format(row=visible))
                scanned += 1
                if self._normalise_text(cell.Text) != expected:
                    continue
                target = first + visible
                row = table.GetAbsoluteRow(target)
                row.Selected = True
                cell.SetFocus()
                cell.CaretPosition = 0
                if not row.Selected or self._normalise_text(cell.Text) != expected:
                    raise MinMaxStockRowError("Could not verify View MRP 1 selection")
                self.log.info("Selected only MM02 MRP 1 view at absolute row %s; scanned=%s elapsed=%.3fs",
                              target, scanned, time.monotonic() - started)
                return
            scrollbar = table.VerticalScrollbar
            following = min(first + visible_rows, int(scrollbar.Maximum))
            if following <= first:
                break
            scrollbar.Position = following
            # SAP can clamp/adjust the scroll position and recreate the control.
            table = session.findById(FIELD_IDS["view_table"])
        raise MinMaxStockRowError("Cannot find View MRP 1 in MM02 view selection")

    def _wait_for_save_result(self, item: MinMaxStockItem, attempt: int) -> tuple[SapMessage, bool]:
        """Return (message, known_notice_pending); S alone does not prove a save."""
        session = self.sap.session
        deadline = time.monotonic() + SAVE_TIMEOUT
        last_signature = None
        last_result = "SAP is still busy"
        while True:
            if not session.Busy:
                if session.findById("wnd[1]", False) is not None:
                    raise MinMaxStockSaveUnconfirmedError("SAP dialog remains open after Min-Max Stock save")
                message = self.sap.status_bar()
                bar = session.findById("wnd[0]/sbar")
                number = str(getattr(bar, "MessageNumber", "") or "")
                code = (message.result + " " + number).strip() or "(unknown)"
                signature = (message.status, code, message.message)
                last_result = f"status={message.status or '(empty)'} code={code}: {message.message}"
                if signature != last_signature:
                    self.log.info("Row %s save attempt=%s %s", item.row_number, attempt, last_result)
                    last_signature = signature
                if message.status in {"E", "A"}:
                    raise MinMaxStockRowError(f"Save Min-Max Stock rejected: {last_result}")

                tabs = session.findById(FIELD_IDS["tabs"], False)
                if tabs is None:
                    material = session.findById(FIELD_IDS["material"], False)
                    if message.status == "S" and material is not None and material.Changeable:
                        self.log.info("Row %s save confirmed: returned to the Material entry screen", item.row_number)
                        return message, False

                known_notice = self._normalise_text(message.message) == REORDER_POINT_NOTICE
                if known_notice and message.status in {"S", "W", "I"}:
                    tab_name = str(getattr(tabs.SelectedTab, "Text", "") or "") if tabs is not None else ""
                    if self._normalise_text(tab_name).replace(" ", "") != "mrp1":
                        raise MinMaxStockSaveUnconfirmedError("Reorder-point notice shown outside MRP 1; Save was not repeated")
                    controls = [session.findById(FIELD_IDS[name], False) for name in ("minimum", "maximum")]
                    if any(control is None or not control.Changeable for control in controls):
                        raise MinMaxStockSaveUnconfirmedError("Reorder-point notice shown without both editable Min/Max fields")
                    return message, True

                if message.status in {"W", "I"}:
                    raise MinMaxStockSaveUnconfirmedError(f"Unrecognised SAP notice after Save: {last_result}")
            if time.monotonic() >= deadline:
                raise MinMaxStockSaveUnconfirmedError(
                    f"Save did not return to the Material entry screen within {SAVE_TIMEOUT:g}s; {last_result}"
                )
            time.sleep(0.05)

    def _save_item(self, item: MinMaxStockItem) -> SapMessage:
        for attempt in range(1, MAX_SAVE_ATTEMPTS + 1):
            self._stage(item, f"save_attempt_{attempt}")
            try:
                if attempt > 1:
                    # Recheck immediately before another Save; the first may have completed meanwhile.
                    message, pending = self._wait_for_save_result(item, attempt - 1)
                    if not pending:
                        return message
                self.sap.session.findById("wnd[0]").sendVKey(11)
                message, pending = self._wait_for_save_result(item, attempt)
            except (MinMaxStockRowError, MinMaxStockSaveUnconfirmedError):
                raise
            except Exception as exc:
                raise MinMaxStockSaveUnconfirmedError(f"Min-Max Stock save was not confirmed: {exc}") from exc
            if not pending:
                return message
            if attempt < MAX_SAVE_ATTEMPTS:
                self.log.warning("Row %s received the known reorder-point notice on MRP 1; confirming with one more Save",
                                 item.row_number)
        raise MinMaxStockSaveUnconfirmedError(
            f"Reorder-point notice remains after {MAX_SAVE_ATTEMPTS} Save attempts; save was not confirmed"
        )

    def update_item(self, item: MinMaxStockItem) -> SapMessage:
        self._stage(item, "enter_mm02")
        self.reset_to_mm02()
        session = self.sap.session

        self._stage(item, "set_material")
        material = session.findById(FIELD_IDS["material"])
        material.Text = item.material
        material.CaretPosition = len(item.material)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1)
        self._check_status("Find Material")

        self._stage(item, "select_stock_view")
        self._select_stock_view()
        session.findById(FIELD_IDS["continue"]).Press()
        time.sleep(1)
        self._check_status("Select Stock View")

        self._stage(item, "set_plant")
        plant = session.findById(FIELD_IDS["plant"])
        plant.Text = item.plant
        plant.CaretPosition = len(item.plant)
        session.findById(FIELD_IDS["continue"]).Press()
        time.sleep(1)
        self._check_status("Set Plant")

        self._stage(item, "set_min_max_stock")
        session.findById(FIELD_IDS["minimum"]).Text = item.minimum
        maximum = session.findById(FIELD_IDS["maximum"])
        maximum.Text = item.maximum
        maximum.SetFocus()
        maximum.CaretPosition = len(item.maximum)
        self.log.info("Row %s new Min=%s Max=%s", item.row_number, item.minimum, item.maximum)

        return self._save_item(item)

    def reset_to_mm02(self) -> None:
        if self.sap.session is None:
            raise RuntimeError("SAP session is not available")
        self._close_secondary_windows()
        self.sap.go_transaction("MM02")
        self._close_secondary_windows()
        self._check_status("Reset MM02 for Min-Max Stock")
        self.sap.session.findById(FIELD_IDS["material"])

    def _close_secondary_windows(self) -> None:
        for _ in range(3):
            popup = self.sap.session.findById("wnd[1]", False)
            if popup is None:
                return
            # Recover by cancelling; never confirm an unknown save dialog.
            popup.sendVKey(12)
            time.sleep(0.3)
        if self.sap.session.findById("wnd[1]", False) is not None:
            raise RuntimeError("Cannot dismiss SAP dialog before Min-Max Stock")
