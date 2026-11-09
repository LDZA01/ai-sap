from __future__ import annotations

import re
import time

from app.info_record_reader import InfoRecordItem
from app.sap_gui import SapGuiClient, SapMessage


# Field IDs and the entry / purchasing data / save sequence come from ME12.vbs.
FIELD_IDS = {
    "supplier": "wnd[0]/usr/ctxtEINA-LIFNR",
    "material": "wnd[0]/usr/ctxtEINA-MATNR",
    "purchasing_org": "wnd[0]/usr/ctxtEINE-EKORG",
    "plant": "wnd[0]/usr/ctxtEINE-WERKS",
    "info_record": "wnd[0]/usr/ctxtEINA-INFNR",
    "purchasing_data": "wnd[0]/tbar[1]/btn[7]",
}
VALUE_FIELDS = {
    "underdelivery": ("EINE-UNTTO", "GuiTextField"),
    "overdelivery": ("EINE-UEBTO", "GuiTextField"),
    "tax_code": ("EINE-MWSKZ", "GuiCTextField"),
}
TAX_SCHEMA_WARNING = "not possible to set tax code without tax calculation schema"


class InfoRecordRowError(RuntimeError):
    pass


class InfoRecordSaveUnconfirmedError(RuntimeError):
    """A save was attempted but SAP did not confirm it; never replay automatically."""


class Me12InfoRecordRunner:
    def __init__(self, sap: SapGuiClient, log):
        self.sap = sap
        self.log = log

    def _stage(self, item: InfoRecordItem, stage: str) -> None:
        self.log.info(
            "Row %s info_record=%s material=%s supplier=%s POrg=%s plant=%s stage=%s",
            item.row_number, item.info_record, item.material, item.supplier,
            item.purchasing_org, item.plant, stage,
        )
        self.sap.dismiss_scripting_warning()

    def _check_status(self, stage: str) -> SapMessage:
        message = self.sap.status_bar()
        self.log.info("ME12 status stage=%s type=%s id=%s message=%s",
                      stage, message.status, message.result, message.message)
        if message.status in {"E", "A"}:
            raise InfoRecordRowError(f"{stage}: {message.message or message.result or 'SAP returned an error'}")
        return message

    def _editable_value_field(self, name: str):
        technical_name, field_type = VALUE_FIELDS[name]
        matches = self.sap.session.findById("wnd[0]/usr").FindAllByName(technical_name, field_type)
        if matches.Count != 1:
            raise InfoRecordRowError(f"Expected one {technical_name} input, found {matches.Count}")
        field = matches(0)
        if not field.Changeable:
            raise InfoRecordRowError(f"{technical_name} field is not editable")
        return field

    @staticmethod
    def _lookup_warning(item: InfoRecordItem, message: SapMessage) -> str | None:
        if message.status != "W":
            return None
        text = " ".join(message.message.split()).casefold().rstrip(".")
        for pattern, identifier, kind in (
            (r"material (.+) flagged for deletion", item.material, "material_deletion"),
            (r"supplier (.+) blocked", item.supplier, "supplier_blocked"),
        ):
            match = re.fullmatch(pattern, text)
            if match is None:
                continue
            actual = match[1]
            expected = " ".join(identifier.split()).casefold()
            # SAP can display numeric identifiers without Excel's leading zeros.
            if actual.isdecimal() and expected.isdecimal():
                actual, expected = actual.lstrip("0") or "0", expected.lstrip("0") or "0"
            if actual == expected:
                return kind
        return None

    def _acknowledge_lookup_warnings(self, item: InfoRecordItem, message: SapMessage) -> None:
        """ME12_rec_morecase.vbs: Enter again for the two recorded lookup warnings."""
        session = self.sap.session
        acknowledged = set()
        # Each known warning may be acknowledged once, including both on one row.
        for _ in range(2):
            if message.status != "W":
                return
            warning = self._lookup_warning(item, message)
            if warning is None:
                raise InfoRecordRowError(f"Unrecognised warning finding Info Record: {message.message}")
            if warning in acknowledged:
                raise InfoRecordRowError(f"ME12 lookup warning did not clear: {message.message}")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog during Info Record lookup")
            acknowledged.add(warning)
            self._stage(item, f"acknowledge_lookup_{warning}")
            self.log.info("Row %s acknowledging ME12 lookup warning: %s", item.row_number, message.message)
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(1)
            message = self._check_status("Find Info Record after warning")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog after Info Record lookup warning")
            # A warning may remain in the status bar after navigation succeeded.
            # Only accept it if it was acknowledged and Purchasing Data is now available.
            if self._lookup_warning(item, message) in acknowledged:
                purchasing_data = session.findById(FIELD_IDS["purchasing_data"], False)
                if purchasing_data is not None and purchasing_data.Changeable:
                    return
        if message.status == "W":
            raise InfoRecordRowError(f"ME12 lookup warning did not clear: {message.message}")

    def _validate_tax_code(self, item: InfoRecordItem) -> None:
        """Follow ME12_Info_rec.vbs: validate, acknowledge the known warning, then Save."""
        session = self.sap.session
        for attempt in range(1, 3):
            self._stage(item, f"validate_tax_code_enter_{attempt}")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog before Tax Code validation")
            session.findById("wnd[0]").sendVKey(0)
            message = self._check_status("Validate Tax Code")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog after Tax Code validation")
            if message.status in {"", "S"}:
                return
            bar = session.findById("wnd[0]/sbar")
            number = str(getattr(bar, "MessageNumber", "") or "").strip().zfill(3)
            text = " ".join(message.message.split()).casefold().rstrip(".")
            known_warning = message.status == "W" and (
                (message.result == "06" and number == "388") or text == TAX_SCHEMA_WARNING
            )
            self.log.info("Row %s Tax Code validation enter=%s type=%s id=%s number=%s message=%s",
                          item.row_number, attempt, message.status, message.result, number, message.message)
            if not known_warning:
                raise InfoRecordRowError(f"Unrecognised notice before Save: {message.message or message.result}")
        # At most two Enter keys, as recorded. Save must still confirm success below.

    def update_item(self, item: InfoRecordItem) -> SapMessage:
        self._stage(item, "enter_me12")
        self.reset_to_me12()
        session = self.sap.session
        self._stage(item, "set_lookup_fields")
        # Keep the recorded order, including all five lookup values on every row.
        for name in ("supplier", "material", "purchasing_org", "plant", "info_record"):
            session.findById(FIELD_IDS[name]).Text = getattr(item, name)
        info_record = session.findById(FIELD_IDS["info_record"])
        info_record.SetFocus()
        info_record.CaretPosition = len(item.info_record)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1)
        message = self._check_status("Find Info Record")
        self._acknowledge_lookup_warnings(item, message)

        self._stage(item, "open_purchasing_data")
        session.findById(FIELD_IDS["purchasing_data"]).Press()
        time.sleep(1)
        self._check_status("Open Purchasing Data")

        self._stage(item, "set_tolerance_values")
        underdelivery = self._editable_value_field("underdelivery")
        overdelivery = self._editable_value_field("overdelivery")
        underdelivery.Text = item.underdelivery
        overdelivery.Text = item.overdelivery
        underdelivery.SetFocus()
        underdelivery.CaretPosition = len(item.underdelivery)
        self.log.info("Row %s new overdelivery=%s underdelivery=%s", item.row_number, item.overdelivery, item.underdelivery)

        if item.tax_code:
            self._stage(item, "set_tax_code")
            tax_code = self._editable_value_field("tax_code")
            tax_code.Text = item.tax_code
            if str(tax_code.Text or "").strip().casefold() != item.tax_code.casefold():
                raise InfoRecordRowError("Tax Code input did not retain the value from Excel")
            self.log.info("Row %s new tax_code=%s", item.row_number, item.tax_code)
            tax_code.SetFocus()
            tax_code.CaretPosition = len(item.tax_code)
            self._validate_tax_code(item)

        self._stage(item, "save")
        try:
            session.findById("wnd[0]").sendVKey(11)
            time.sleep(1)
            self._stage(item, "read_save_status")
            if session.findById("wnd[1]", False) is not None:
                raise RuntimeError("SAP dialog remains open after ME12 save")
            message = self._check_status("Save Info Record")
        except InfoRecordRowError:
            # SAP explicitly rejected this save, so a reset can recover the row.
            raise
        except Exception as exc:
            raise InfoRecordSaveUnconfirmedError(
                f"ME12 save was not confirmed: {exc}"
            ) from exc
        if message.status != "S":
            raise InfoRecordSaveUnconfirmedError(
                "ME12 save was not confirmed: " + (message.message or message.result or "no SAP success message")
            )
        return message

    def reset_to_me12(self) -> None:
        if self.sap.session is None:
            raise RuntimeError("SAP session is not available")
        self._close_secondary_windows()
        self.sap.go_transaction("ME12")
        self._close_secondary_windows()
        self._check_status("Reset ME12")
        # A reset is only successful if the next row's actual entry fields exist.
        for name in ("supplier", "material", "purchasing_org", "plant", "info_record"):
            self.sap.session.findById(FIELD_IDS[name])

    def _close_secondary_windows(self) -> None:
        for _ in range(3):
            popup = self.sap.session.findById("wnd[1]", False)
            if popup is None:
                return
            # Cancel only; don't confirm an unknown dialog or accidentally save it.
            popup.sendVKey(12)
            time.sleep(0.3)
        if self.sap.session.findById("wnd[1]", False) is not None:
            raise RuntimeError("Cannot dismiss SAP dialog before ME12")
