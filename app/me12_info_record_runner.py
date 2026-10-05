from __future__ import annotations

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
    "underdelivery": "wnd[0]/usr/txtEINE-UNTTO",
    "overdelivery": "wnd[0]/usr/txtEINE-UEBTO",
}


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
        if message.status in {"E", "A"}:
            raise InfoRecordRowError(f"{stage}: {message.message or message.result or 'SAP returned an error'}")
        return message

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
        self._check_status("Find Info Record")

        self._stage(item, "open_purchasing_data")
        session.findById(FIELD_IDS["purchasing_data"]).Press()
        time.sleep(1)
        self._check_status("Open Purchasing Data")

        self._stage(item, "set_tolerance_values")
        underdelivery = session.findById(FIELD_IDS["underdelivery"])
        underdelivery.Text = item.underdelivery
        session.findById(FIELD_IDS["overdelivery"]).Text = item.overdelivery
        underdelivery.SetFocus()
        underdelivery.CaretPosition = len(item.underdelivery)
        self.log.info("Row %s new overdelivery=%s underdelivery=%s", item.row_number, item.overdelivery, item.underdelivery)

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
