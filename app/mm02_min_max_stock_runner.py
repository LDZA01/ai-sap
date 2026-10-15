from __future__ import annotations

import time

from app.min_max_stock_reader import MinMaxStockItem
from app.sap_gui import SapGuiClient, SapMessage


# Keep the selected view, plant and field IDs from edit_min_max_stock.vbs.
PLANT = "PDL1"
VIEW_ROW = 5
FIELD_IDS = {
    "material": "wnd[0]/usr/ctxtRMMG1-MATNR",
    "view_table": "wnd[1]/usr/tblSAPLMGMMTC_VIEW",
    "view_text": "wnd[1]/usr/tblSAPLMGMMTC_VIEW/txtMSICHTAUSW-DYTXT[0,5]",
    "continue": "wnd[1]/tbar[0]/btn[0]",
    "plant": "wnd[1]/usr/ctxtRMMG1-WERKS",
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
        self.log.info("Row %s material=%s plant=%s stage=%s", item.row_number, item.material, PLANT, stage)
        self.sap.dismiss_scripting_warning()

    def _check_status(self, stage: str) -> SapMessage:
        message = self.sap.status_bar()
        if message.status in {"E", "A"}:
            raise MinMaxStockRowError(f"{stage}: {message.message or message.result or 'SAP returned an error'}")
        return message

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
        session.findById(FIELD_IDS["view_table"]).GetAbsoluteRow(VIEW_ROW).Selected = True
        view_text = session.findById(FIELD_IDS["view_text"])
        view_text.SetFocus()
        view_text.CaretPosition = 0
        session.findById(FIELD_IDS["continue"]).Press()
        time.sleep(1)
        self._check_status("Select Stock View")

        self._stage(item, "set_plant")
        plant = session.findById(FIELD_IDS["plant"])
        plant.Text = PLANT
        plant.CaretPosition = len(PLANT)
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

        self._stage(item, "save")
        try:
            session.findById("wnd[0]").sendVKey(11)
            time.sleep(1)
            self._stage(item, "read_save_status")
            if session.findById("wnd[1]", False) is not None:
                raise RuntimeError("SAP dialog remains open after Min-Max Stock save")
            message = self._check_status("Save Min-Max Stock")
        except MinMaxStockRowError:
            raise
        except Exception as exc:
            raise MinMaxStockSaveUnconfirmedError(f"Min-Max Stock save was not confirmed: {exc}") from exc
        if message.status != "S":
            raise MinMaxStockSaveUnconfirmedError(
                "Min-Max Stock save was not confirmed: " + (message.message or message.result or "no SAP success message")
            )
        return message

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
