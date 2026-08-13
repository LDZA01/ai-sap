from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path

from app.models import BomGroup, BomItem
from app.sap_gui import SapGuiClient, SapMessage


FIELD_IDS = {
    "material": "wnd[0]/usr/ctxtRC29N-MATNR",
    "plant": "wnd[0]/usr/ctxtRC29N-WERKS",
    "bom_usage": "wnd[0]/usr/ctxtRC29N-STLAN",
    "valid_from": "wnd[0]/usr/ctxtRC29N-DATUV",
    "component_table": "wnd[0]/usr/tabsTS_ITOV/tabpTCMA/ssubSUBPAGE:SAPLCSDI:0152/tblSAPLCSDITCMAT",
    "component": "ctxtRC29P-IDNRK[2,{row}]",
    "component_quantity": "txtRC29P-MENGE[4,{row}]",
    "component_uom": "ctxtRC29P-MEINS[5,{row}]",
    "item_category": "ctxtRC29P-POSTP[1,{row}]",
}


class Cs01Runner:
    def __init__(self, sap: SapGuiClient, screenshot_dir: Path, log):
        self.sap = sap
        self.screenshot_dir = screenshot_dir
        self.log = log

    def create_bom(self, group: BomGroup) -> SapMessage:
        session = self.sap.session
        if session is None:
            raise RuntimeError("SAP session is not available")

        self.sap.go_transaction("CS01")
        self._set(FIELD_IDS["material"], group.material)
        self._set(FIELD_IDS["plant"], group.plant)
        self._set(FIELD_IDS["bom_usage"], group.bom_usage)
        self._set(FIELD_IDS["valid_from"], group.valid_from)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1)
        initial_message = self.sap.status_bar()
        if initial_message.status in {"W", "E"}:
            return initial_message

        for index, item in enumerate(group.items):
            self._fill_component(index, item)

        session.findById("wnd[0]/tbar[0]/btn[11]").Press()
        time.sleep(1)
        return self.sap.status_bar()

    def _fill_component(self, row_index: int, item: BomItem) -> None:
        self._set_table(row_index, FIELD_IDS["item_category"], item.item_category)
        self._set_table(row_index, FIELD_IDS["component"], item.component)
        self._set_table(row_index, FIELD_IDS["component_quantity"], str(item.component_quantity).rstrip("0").rstrip("."))
        self._set_table(row_index, FIELD_IDS["component_uom"], item.component_uom)

    def _set(self, field_id: str, value: str) -> None:
        try:
            self.sap.session.findById(field_id).Text = value
        except Exception as exc:
            raise RuntimeError(f"Cannot set SAP field '{field_id}' with value '{value}'") from exc

    def _set_optional(self, field_id: str, value: str) -> None:
        if value:
            self._set(field_id, value)

    def _set_table(self, row_index: int, field_name: str, value: str) -> None:
        table_id = FIELD_IDS["component_table"]
        field_id = f"{table_id}/{field_name.format(row=row_index)}"
        try:
            self.sap.session.findById(field_id).Text = value
        except Exception as exc:
            raise RuntimeError(f"Cannot set SAP table field '{field_id}' with value '{value}'") from exc

    def _set_table_optional(self, row_index: int, field_name: str, value: str) -> None:
        if value:
            self._set_table(row_index, field_name, value)

def mark_group(group: BomGroup, status: str, message: str, result: str = "") -> None:
    processed_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for item in group.items:
        item.output_status = status
        item.output_message = message
        item.sap_result = result
        item.processed_at = processed_at
