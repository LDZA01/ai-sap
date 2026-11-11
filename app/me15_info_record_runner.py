from __future__ import annotations

import time
from dataclasses import replace

from app.info_record_flag_reader import InfoRecordFlagItem
from app.info_record_flag_actions import FlagActions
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


class InfoRecordFlagSkipped(RuntimeError):
    """Only KEEP flags are available; there is no requested action to save."""


class Me15InfoRecordRunner:
    def __init__(self, sap: SapGuiClient, log, actions: FlagActions | None = None):
        self.sap = sap
        self.log = log
        self.actions = actions or FlagActions()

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

    @staticmethod
    def _same_identifier(actual: str, expected: str) -> bool:
        actual, expected = (" ".join(value.split()).casefold() for value in (actual, expected))
        if actual.isdecimal() and expected.isdecimal():
            actual, expected = actual.lstrip("0") or "0", expected.lstrip("0") or "0"
        return actual == expected

    def _lookup_warning_item(self, item: InfoRecordFlagItem) -> InfoRecordFlagItem:
        """Use SAP-resolved optional codes only for this row's Info Rec. and POrg."""
        session = self.sap.session
        for name in ("info_record", "purchasing_org"):
            field = session.findById(FIELD_IDS[name], False)
            if field is None or not self._same_identifier(field.Text, getattr(item, name)):
                raise InfoRecordRowError(f"Cannot acknowledge ME15 warning: current {name} differs from this row")
        resolved = {}
        for name in ("material", "supplier"):
            if not getattr(item, name):
                field = session.findById(FIELD_IDS[name], False)
                resolved[name] = field.Text.strip() if field is not None else ""
        # Do not change the Excel input or carry resolved values into another row.
        return replace(item, **resolved)

    def _acknowledge_lookup_warnings(self, item: InfoRecordFlagItem, message: SapMessage) -> None:
        """Use ME12's warning allowlist, with ME15's flag screen as the ready state."""
        session = self.sap.session
        if message.status != "W":
            return
        if session.findById("wnd[1]", False) is not None:
            raise InfoRecordRowError("Unexpected SAP dialog during Info Record lookup")
        warning_item = self._lookup_warning_item(item) if not item.material or not item.supplier else item
        acknowledged = set()
        for _ in range(2):
            if message.status != "W":
                return
            warning = Me12InfoRecordRunner._lookup_warning(warning_item, message)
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
            if Me12InfoRecordRunner._lookup_warning(warning_item, message) in acknowledged:
                flags = self._available_flags()
                if flags:
                    return
        if message.status == "W":
            raise InfoRecordRowError(f"ME15 lookup warning did not clear: {message.message}")

    def update_item(self, item: InfoRecordFlagItem) -> SapMessage:
        if not item.info_record or not item.purchasing_org:
            raise InfoRecordRowError("Info Rec. and POrg are required for ME15")
        self._stage(item, "enter_me15")
        self.reset_to_me15()
        session = self.sap.session
        self._stage(item, "set_lookup_fields")
        fields = {}
        # Remove the old Info Record first, so it cannot repopulate its old lookup keys.
        for name in ("info_record", "supplier", "material", "purchasing_org", "plant"):
            field = session.findById(FIELD_IDS[name], False)
            if field is None:
                if name in {"supplier", "material", "plant"} and not getattr(item, name):
                    continue
                raise InfoRecordRowError(f"ME15 lookup input not found: {name}")
            if not field.Changeable:
                raise InfoRecordRowError(f"ME15 lookup input is not editable: {name}")
            field.Text = ""
            fields[name] = field
        for name in ("supplier", "material", "purchasing_org", "plant", "info_record"):
            value = getattr(item, name)
            if name in fields:
                fields[name].Text = value
        info_record = fields["info_record"]
        info_record.SetFocus()
        info_record.CaretPosition = len(item.info_record)
        actual = {name: field.Text for name, field in fields.items()}
        self.log.info("ME15 row %s lookup before Enter: %s", item.row_number, actual)
        for name, value in actual.items():
            if not self._same_identifier(value, getattr(item, name)):
                raise InfoRecordRowError(f"ME15 lookup input did not retain this row's value: {name}")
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
        actual = {name: "not available" for name in FLAG_NAMES}
        actionable = [flag for flag in flags if self.actions.for_name(flag.Name) != "keep"]
        if not actionable:
            for flag in flags:
                actual[flag.Name] = "on" if flag.Selected else "off"
            item.flag_results = (*self.actions.as_tuple(), *(actual[name] for name in FLAG_NAMES))
            raise InfoRecordFlagSkipped("Requested flag is not available; existing flags left unchanged")
        for flag in flags:
            action = self.actions.for_name(flag.Name)
            desired = bool(flag.Selected) if action == "keep" else action == "on"
            if bool(flag.Selected) != desired:
                if not flag.Changeable:
                    raise InfoRecordRowError(f"ME15 flag is not editable: {flag.Id}")
                flag.Selected = desired
            if bool(flag.Selected) != desired:
                raise InfoRecordRowError(f"ME15 flag did not retain requested state: {flag.Id}")
            actual[flag.Name] = "on" if flag.Selected else "off"
        editable_flags = [flag for flag in actionable if flag.Changeable]
        if editable_flags:
            editable_flags[-1].SetFocus()
        self.log.info("ME15 row %s requested=%s actual=%s", item.row_number, self.actions.as_tuple(), actual)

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
        item.flag_results = (*self.actions.as_tuple(), *(actual[name] for name in FLAG_NAMES))
        return message

    def reset_to_me15(self) -> None:
        session = self.sap.session
        if session is None:
            raise RuntimeError("SAP session is not available")
        self._close_secondary_windows()
        self.sap.go_transaction("ME15")
        self._close_secondary_windows()
        self._check_status("Reset ME15")
        for name in ("info_record", "purchasing_org"):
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
