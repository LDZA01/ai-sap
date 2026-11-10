from __future__ import annotations

import time

from app.info_record_flag_reader import InfoRecordFlagItem
from app.me12_info_record_runner import InfoRecordRowError, InfoRecordSaveUnconfirmedError, Me12InfoRecordRunner
from app.sap_gui import SapGuiClient, SapMessage


# Lookup order and Save follow me15.vbs; available deletion flags vary by record.
FIELD_IDS = {
    "supplier": "wnd[0]/usr/ctxtEINA-LIFNR",
    "material": "wnd[0]/usr/ctxtEINA-MATNR",
    "purchasing_org": "wnd[0]/usr/ctxtEINE-EKORG",
    "plant": "wnd[0]/usr/ctxtEINE-WERKS",
    "info_record": "wnd[0]/usr/ctxtEINA-INFNR",
}
FLAG_NAMES = ("EINA-LOEKZ", "EINE-LOEKZ")


class Me15InfoRecordRunner:
    def __init__(self, sap: SapGuiClient, log):
        self.sap = sap
        self.log = log

    def _stage(self, item: InfoRecordFlagItem, stage: str) -> None:
        self.log.info("ME15 row=%s info_record=%s material=%s supplier=%s POrg=%s plant=%s stage=%s",
                      item.row_number, item.info_record, item.material, item.supplier,
                      item.purchasing_org, item.plant, stage)
        self.sap.dismiss_scripting_warning()

    def _check_status(self, stage: str) -> SapMessage:
        message = self.sap.status_bar()
        self.log.info("ME15 status stage=%s type=%s id=%s message=%s",
                      stage, message.status, message.result, message.message)
        if message.status in {"E", "A"}:
            raise InfoRecordRowError(f"{stage}: {message.message or message.result or 'SAP returned an error'}")
        return message

    def _available_flags(self) -> list:
        """Match only the two deletion flags by technical name and checkbox type."""
        container = self.sap.session.findById("wnd[0]/usr")
        flags = []
        for name in FLAG_NAMES:
            matches = container.FindAllByName(name, "GuiCheckBox")
            if matches.Count > 1:
                raise InfoRecordRowError(f"Ambiguous ME15 deletion flag {name}: found {matches.Count}")
            if matches.Count == 1:
                flags.append(matches(0))
        return flags

    def _acknowledge_lookup_warnings(self, item: InfoRecordFlagItem, message: SapMessage) -> None:
        """Use ME12's warning allowlist, with ME15's flag screen as the ready state."""
        session = self.sap.session
        acknowledged = set()
        for _ in range(2):
            if message.status != "W":
                return
            warning = Me12InfoRecordRunner._lookup_warning(item, message)
            if warning is None:
                raise InfoRecordRowError(f"Unrecognised warning finding Info Record: {message.message}")
            if warning in acknowledged:
                raise InfoRecordRowError(f"ME15 lookup warning did not clear: {message.message}")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog during Info Record lookup")
            acknowledged.add(warning)
            self._stage(item, f"acknowledge_lookup_{warning}")
            self.log.info("ME15 row %s acknowledging lookup warning: %s", item.row_number, message.message)
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(1)
            message = self._check_status("Find Info Record after warning")
            if session.findById("wnd[1]", False) is not None:
                raise InfoRecordRowError("Unexpected SAP dialog after Info Record lookup warning")
            # Status text can remain after a successful transition. Confirm at least
            # one actual deletion flag exists, supporting both ME15 screen layouts.
            if Me12InfoRecordRunner._lookup_warning(item, message) in acknowledged:
                flags = self._available_flags()
                if flags and all(flag.Changeable or flag.Selected for flag in flags):
                    return
        if message.status == "W":
            raise InfoRecordRowError(f"ME15 lookup warning did not clear: {message.message}")

    def update_item(self, item: InfoRecordFlagItem) -> SapMessage:
        if not item.material or not item.info_record:
            raise InfoRecordRowError("Material and Info Rec. are required for ME15")
        self._stage(item, "enter_me15")
        self.reset_to_me15()
        session = self.sap.session
        self._stage(item, "set_lookup_fields")
        for name in ("supplier", "material", "purchasing_org", "plant", "info_record"):
            value = getattr(item, name)
            field = session.findById(FIELD_IDS[name], False)
            if field is None:
                if name in {"supplier", "purchasing_org", "plant"} and not value:
                    continue
                raise InfoRecordRowError(f"ME15 lookup input not found: {name}")
            if not field.Changeable:
                raise InfoRecordRowError(f"ME15 lookup input is not editable: {name}")
            # Empty optional values must clear SAP defaults from the preceding row.
            field.Text = value
        info_record = session.findById(FIELD_IDS["info_record"])
        info_record.SetFocus()
        info_record.CaretPosition = len(item.info_record)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1)
        message = self._check_status("Find Info Record")
        self._acknowledge_lookup_warnings(item, message)
        if session.findById("wnd[1]", False) is not None:
            raise InfoRecordRowError("Unexpected SAP dialog before setting ME15 flags")

        self._stage(item, "set_flags")
        flags = self._available_flags()
        if not flags:
            raise InfoRecordRowError("No ME15 deletion flags found; nothing was saved")
        for flag in flags:
            if not flag.Selected:
                if not flag.Changeable:
                    raise InfoRecordRowError(f"ME15 flag is not editable: {flag.Id}")
                flag.Selected = True
            if not flag.Selected:
                raise InfoRecordRowError(f"ME15 flag was not selected: {flag.Id}")
        editable_flags = [flag for flag in flags if flag.Changeable]
        if editable_flags:
            editable_flags[-1].SetFocus()
        self.log.info("ME15 row %s selected %s available deletion flags: %s",
                      item.row_number, len(flags), ", ".join(flag.Name for flag in flags))

        self._stage(item, "save")
        try:
            session.findById("wnd[0]/tbar[0]/btn[11]").Press()
            time.sleep(1)
            self._stage(item, "read_save_status")
            if session.findById("wnd[1]", False) is not None:
                raise RuntimeError("SAP dialog remains open after ME15 save")
            message = self._check_status("Save Info Record Flag")
        except InfoRecordRowError:
            raise
        except Exception as exc:
            raise InfoRecordSaveUnconfirmedError(f"ME15 save was not confirmed: {exc}") from exc
        if message.status != "S":
            raise InfoRecordSaveUnconfirmedError(
                "ME15 save was not confirmed: " + (message.message or message.result or "no SAP success message")
            )
        return message

    def reset_to_me15(self) -> None:
        session = self.sap.session
        if session is None:
            raise RuntimeError("SAP session is not available")
        self._close_secondary_windows()
        self.sap.go_transaction("ME15")
        self._close_secondary_windows()
        self._check_status("Reset ME15")
        for name in ("material", "info_record"):
            if not session.findById(FIELD_IDS[name]).Changeable:
                raise RuntimeError(f"ME15 initial input is not editable after reset: {name}")

    def _close_secondary_windows(self) -> None:
        for _ in range(3):
            popup = self.sap.session.findById("wnd[1]", False)
            if popup is None:
                return
            popup.sendVKey(12)
            time.sleep(0.3)
        if self.sap.session.findById("wnd[1]", False) is not None:
            raise RuntimeError("Cannot dismiss SAP dialog before ME15")
