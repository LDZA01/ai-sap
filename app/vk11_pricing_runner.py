"""VK11 ZP02: fill one task across table pages, then issue one Save."""
from __future__ import annotations

import time

from app.pricing_reader import PricingItem
from app.sap_gui import SapGuiClient, SapMessage

TABLE_ID = "wnd[0]/usr/tblSAPMV13ATCTRL_FAST_ENTRY"
CONDITION_ID = "wnd[0]/usr/ctxtRV13A-KSCHL"
CUSTOMER_ID = "wnd[0]/usr/ctxtKOMG-KUNNR"
REFERENCE_ID = "wnd[0]/usr/txtKOMG-IHREZ_E"
KEY_COMBINATION = "Customer/Your Reference/Material"
OVERLAP_DIALOG_TITLE = "Errors as a Result of Overlapping Validity Periods"
VALUE_IDS = {
    "material": "ctxtKOMG-MATNR[0,{row}]",
    "amount": "txtKONP-KBETR[4,{row}]",
    "currency": "ctxtKONP-KONWA[5,{row}]",
    "per": "txtKONP-KPEIN[6,{row}]",
    "uom": "ctxtKONP-KMEIN[7,{row}]",
    "valid_from": "ctxtRV13A-DATAB[10,{row}]",
    "valid_to": "ctxtRV13A-DATBI[11,{row}]",
}


class PricingRowError(RuntimeError):
    pass


class PricingSaveUnconfirmedError(RuntimeError):
    """Save was attempted; never automatically replay a VK11 create."""


class PricingBatchStopped(RuntimeError):
    """Stop was requested before the task's single Save."""


class Vk11PricingRunner:
    def __init__(self, sap: SapGuiClient, log):
        self.sap, self.log = sap, log

    def _no_dialog(self, stage):
        if self.sap.session.findById("wnd[1]", False) is not None:
            raise PricingRowError(f"{stage}: unexpected SAP dialog; no automatic confirmation")

    def _status(self, stage, *, allow_warning=False) -> SapMessage:
        message = self.sap.status_bar()
        self.log.info("VK11 stage=%s type=%s id=%s message=%s", stage, message.status, message.result, message.message)
        if message.status in {"E", "A", "X"} or (message.status == "W" and not allow_warning):
            raise PricingRowError(f"{stage}: {message.message or message.status}")
        return message

    def reset_to_vk11(self):
        session = self.sap.session
        for _ in range(3):
            popup = session.findById("wnd[1]", False)
            if popup is None:
                break
            popup.sendVKey(12)
            time.sleep(0.3)
        self._no_dialog("Reset VK11")
        self.sap.go_transaction("VK11")
        self._no_dialog("Reset VK11")
        self._status("Reset VK11")
        field = session.findById(CONDITION_ID, False)
        if field is None or not field.Changeable:
            raise PricingRowError("Cannot verify VK11 initial screen after reset")

    def _select_key_combination(self):
        popup = self.sap.session.findById("wnd[1]", False)
        if popup is None:
            raise PricingRowError("VK11 Key Combination dialog not found")
        pending, matches = [popup], []
        while pending:
            control = pending.pop()
            if control.Type == "GuiRadioButton":
                if "".join(control.Text.split()).casefold() == "".join(KEY_COMBINATION.split()).casefold():
                    matches.append(control)
            if getattr(control, "ContainerType", False):
                children = control.Children
                pending.extend(children(index) for index in range(children.Count))
        if len(matches) != 1:
            raise PricingRowError(f"Expected exactly one Key Combination: {KEY_COMBINATION}; found {len(matches)}")
        matches[0].Select()
        if not matches[0].Selected:
            raise PricingRowError("VK11 Key Combination was not selected")
        self.sap.session.findById("wnd[1]/tbar[0]/btn[0]").Press()

    @staticmethod
    def _same_code(actual, expected, *, numeric_padding=True):
        actual, expected = actual.strip().casefold(), expected.strip().casefold()
        if numeric_padding and actual.isdecimal() and expected.isdecimal():
            return (actual.lstrip("0") or "0") == (expected.lstrip("0") or "0")
        return actual == expected

    def _confirm_overlap_dialogs(self, items: list[PricingItem]):
        """User-authorised replacement of existing validity periods after Save."""
        session = self.sap.session
        for attempt in range(len(items) * 3):
            popup = session.findById("wnd[1]", False)
            if popup is None:
                return
            title = popup.Text or ""
            self.log.info("VK11 batch after Save dialog=%r confirmation=%s", title, attempt + 1)
            if " ".join(title.split()).casefold() != OVERLAP_DIALOG_TITLE.casefold():
                raise PricingSaveUnconfirmedError(f"Unexpected SAP dialog after VK11 Save: {title or '(no title)'}")
            confirm = session.findById("wnd[1]/tbar[0]/btn[5]", False)
            if confirm is None:
                raise PricingSaveUnconfirmedError("VK11 overlap dialog confirmation button not found")
            self.log.info("VK11 customer=%s reference=%s batch_rows=%s confirming replacement of overlapping conditions",
                          items[0].customer, items[0].reference, len(items))
            # vk11_2.vbs records btn[5] for this overlap dialog; do not press Save again.
            confirm.Press()
            time.sleep(0.3)
        if session.findById("wnd[1]", False) is not None:
            raise PricingSaveUnconfirmedError("SAP dialog did not clear after VK11 overlap confirmation")

    @staticmethod
    def _check_stop(stop_event):
        if stop_event is not None and stop_event.is_set():
            raise PricingBatchStopped("Stopped before final Save; no pricing records were saved")

    def _validate_entries(self, items, entered):
        """Enter validates the pending page; it does not save condition records."""
        session = self.sap.session
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.3)
        self._no_dialog("Validate ZP02")
        self._status("Validate ZP02")
        for path, value in ((CUSTOMER_ID, items[0].customer), (REFERENCE_ID, items[0].reference)):
            if not self._same_code(session.findById(path).Text, value, numeric_padding=path != REFERENCE_ID):
                raise PricingRowError("VK11 validated header differs from this task; nothing saved")
        table = session.findById(TABLE_ID)
        first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        for absolute in range(first, min(first + visible, entered)):
            path = TABLE_ID + "/" + VALUE_IDS["material"].format(row=absolute - first)
            if not self._same_code(session.findById(path).Text, items[absolute].material):
                raise PricingRowError(f"VK11 material changed at Excel row {items[absolute].row_number}; nothing saved")

    def _visible_row(self, absolute, items):
        session = self.sap.session
        table = session.findById(TABLE_ID)
        first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        if not first <= absolute < first + visible:
            # Commit the GUI page's input before scrolling; SAP may expand/recreate it.
            if absolute:
                self._validate_entries(items, absolute)
            table = session.findById(TABLE_ID)
            table.VerticalScrollbar.Position = absolute
            table = session.findById(TABLE_ID)
            first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        if not first <= absolute < first + visible or absolute >= int(table.RowCount):
            raise PricingRowError(f"Cannot reach VK11 table row {absolute + 1}; nothing saved")
        return absolute - first

    def update_items(self, items: list[PricingItem], *, stop_event=None, on_preparing=None) -> SapMessage:
        if not items:
            raise PricingRowError("No ZP02 entries to save")
        item = items[0]
        if any((entry.customer, entry.reference) != (item.customer, item.reference) for entry in items):
            raise PricingRowError("One VK11 task must use one Customer/Reference")
        self._check_stop(stop_event)
        self.log.info("VK11 customer=%s reference=%s rows=%s stage=open",
                      item.customer, item.reference, len(items))
        self.reset_to_vk11()
        session = self.sap.session
        session.findById(CONDITION_ID).Text = "ZP02"
        session.findById("wnd[0]").sendVKey(0)
        self._status("Open ZP02")
        self._select_key_combination()
        self._no_dialog("Open ZP02 fast entry")
        for path, value in ((CUSTOMER_ID, item.customer), (REFERENCE_ID, item.reference)):
            field = session.findById(path)
            if not field.Changeable:
                raise PricingRowError(f"VK11 input is not editable: {path}")
            field.Text = value
            if not self._same_code(field.Text, value, numeric_padding=path != REFERENCE_ID):
                raise PricingRowError(f"VK11 input did not retain requested value: {path}")
        for absolute, entry in enumerate(items):
            self._check_stop(stop_event)
            visible = self._visible_row(absolute, items)
            if on_preparing is not None:
                on_preparing(entry, absolute + 1, len(items))
            self._check_stop(stop_event)
            material = session.findById(TABLE_ID + "/" + VALUE_IDS["material"].format(row=visible))
            if material.Text.strip():
                raise PricingRowError(f"VK11 target row is not empty at Excel row {entry.row_number}; nothing saved")
            for name, suffix in VALUE_IDS.items():
                field = session.findById(TABLE_ID + "/" + suffix.format(row=visible))
                if not field.Changeable:
                    raise PricingRowError(f"Excel row {entry.row_number}: VK11 input is not editable: {name}")
                field.Text = getattr(entry, name)
            self.log.info("VK11 Excel row=%s material=%s table_row=%s stage=prepared_not_saved",
                          entry.row_number, entry.material, absolute + 1)
        self._check_stop(stop_event)
        self._validate_entries(items, len(items))
        self._check_stop(stop_event)
        self.log.info("VK11 rows=%s stage=save_once", len(items))
        try:
            session.findById("wnd[0]").sendVKey(11)
            time.sleep(0.5)
            self._confirm_overlap_dialogs(items)
            message = self._status("Save ZP02", allow_warning=True)
            if message.status != "S":
                raise PricingSaveUnconfirmedError("VK11 save was not confirmed: " + (message.message or "no success message"))
            return message
        except PricingSaveUnconfirmedError:
            raise
        except Exception as exc:
            raise PricingSaveUnconfirmedError(f"VK11 save was not confirmed: {exc}") from exc
