"""VK11 pricing: fill one task across table pages, then issue one Save."""
from __future__ import annotations

import time
from collections import Counter
from decimal import Decimal, InvalidOperation

from app.pricing_reader import PricingItem, PRICING_FORMAT, ZPD6_FORMAT, ZPDA_FORMAT, ZPDI_FORMAT, ZPDI_KEYS, ZPL1_MFB_FORMAT, ZPL3_FORMAT, ZPL3_MFB_FORMAT, MFB_KEYS, COMPOSITE_FORMATS, HPL_FORMATS, ZPL1_KEYS, PRICING_FORMATS
from app.sap_gui import SapGuiClient, SapMessage
from app.pricing_reader import ZPL3_MATERIAL_FORMAT, ZPL3_HPL_KEYS

TABLE_ID = "wnd[0]/usr/tblSAPMV13ATCTRL_FAST_ENTRY"
CONDITION_ID = "wnd[0]/usr/ctxtRV13A-KSCHL"
CUSTOMER_ID = "wnd[0]/usr/ctxtKOMG-KUNNR"
REFERENCE_ID = "wnd[0]/usr/txtKOMG-IHREZ_E"
AGENT_ID = "wnd[0]/usr/ctxtKOMG-ZZAGENT"
ZPDA_KEY_COMBINATION = "Customer/Material"
DELETE_ROW_ID = "wnd[0]/usr/btnFCODE_ENTF"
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
ZPD6_VALUE_IDS = {
    "reference": "txtKOMG-IHREZ_E[0,{row}]",
    "processing_status": "ctxtKOMG-KBSTAT[3,{row}]",
    "amount": "txtKONP-KBETR[4,{row}]",
    "unit": "ctxtKONP-KONWA[5,{row}]",
    "valid_from": "ctxtRV13A-DATAB[10,{row}]",
    "valid_to": "ctxtRV13A-DATBI[11,{row}]",
}
ZPDA_VALUE_IDS = {name: VALUE_IDS[name] for name in ("material", "amount", "valid_from", "valid_to")}
ZPL1_KEY_COMBINATION = "HPL-Prd.Type/Plate/Thickness/Width(Ft)/Length(Ft)/ColorGrp"
ZPL1_VALUE_IDS = {
    "product_type": "ctxtKOMG-ZZPRODTYPE[0,{row}]",
    "hpl_plate": "ctxtKOMG-ZZHPLPLATE[1,{row}]",
    "hpl_thickness": "ctxtKOMG-ZZHPLTHICK[2,{row}]",
    "hpl_width": "ctxtKOMG-ZZHPLWIDTHF[3,{row}]",
    "hpl_length": "ctxtKOMG-ZZHPLLENGTHF[4,{row}]",
    "hpl_color_group": "ctxtKOMG-ZZHPLCOLORGRP[5,{row}]",
    "amount": "txtKONP-KBETR[9,{row}]",
    "currency": "ctxtKONP-KONWA[10,{row}]",
    "per": "txtKONP-KPEIN[11,{row}]",
    "uom": "ctxtKONP-KMEIN[12,{row}]",
    "valid_from": "ctxtRV13A-DATAB[15,{row}]",
    "valid_to": "ctxtRV13A-DATBI[16,{row}]",
}
MFB_KEY_COMBINATION = "Cust/Your Ref./Prd.Type/Prd.Cat/Emis/Thick/W./L./Col.Grp/SPC"
MFB_VALUE_IDS = {
    "product_type": "ctxtKOMG-ZZPRODTYPE[0,{row}]",
    "product_category": "ctxtKOMG-ZZPRODCAT[1,{row}]",
    "emission": "ctxtKOMG-ZZEMISSION[2,{row}]",
    "thickness": "ctxtKOMG-ZZTHICKNESS[3,{row}]",
    "width": "ctxtKOMG-ZZWIDTH_FT[4,{row}]",
    "length": "ctxtKOMG-ZZLENGTH_FT[5,{row}]",
    "color_group": "ctxtKOMG-ZZCOLORGRP[6,{row}]",
    "special": "ctxtKOMG-ZZSPECIAL[10,{row}]",
    "amount": "txtKONP-KBETR[11,{row}]",
    "currency": "ctxtKONP-KONWA[12,{row}]",
    "per": "txtKONP-KPEIN[13,{row}]",
    "uom": "ctxtKONP-KMEIN[14,{row}]",
    "calculation_type": "ctxtRV13A-KRECH[15,{row}]",
    "valid_from": "ctxtRV13A-DATAB[17,{row}]",
    "valid_to": "ctxtRV13A-DATBI[18,{row}]",
}
ZPL3_HPL_KEY_COMBINATION = "HPL-Cust/Your Ref./Prd.Type/Plate/Thick/W/L/ColGrp/SPC"
ZPL3_HPL_VALUE_IDS = {
    "product_type": "ctxtKOMG-ZZPRODTYPE[0,{row}]",
    "hpl_pf_grade": "ctxtKOMG-ZZHPL_PF_GRADE[1,{row}]",
    "hpl_plate": "ctxtKOMG-ZZHPLPLATE[2,{row}]",
    "hpl_thickness": "ctxtKOMG-ZZHPLTHICK[3,{row}]",
    "hpl_width": "ctxtKOMG-ZZHPLWIDTHF[4,{row}]",
    "hpl_length": "ctxtKOMG-ZZHPLLENGTHF[5,{row}]",
    "hpl_color_group": "ctxtKOMG-ZZHPLCOLORGRP[6,{row}]",
    **{name: MFB_VALUE_IDS[name] for name in (
        "special", "amount", "currency", "per", "uom", "calculation_type", "valid_from", "valid_to")},
}
ZPL1_MFB_KEY_COMBINATION = "Prd.Type/Prd.Cat/Emission/Thickness/W.(FT)/L.(FT)/Col.Grp"
ZPL1_MFB_VALUE_IDS = {
    **{name: MFB_VALUE_IDS[name] for name in MFB_KEYS[:-1]},
    "amount": "txtKONP-KBETR[10,{row}]",
    "currency": "ctxtKONP-KONWA[11,{row}]",
    "per": "txtKONP-KPEIN[12,{row}]",
    "uom": "ctxtKONP-KMEIN[13,{row}]",
    "valid_from": "ctxtRV13A-DATAB[16,{row}]",
    "valid_to": "ctxtRV13A-DATBI[17,{row}]",
}
ZPDI_KEY_COMBINATION = "Price Grp/Cust.Group/Prd.Type/Prd.Cat/Emission/Color.Grp"
ZPDI_VALUE_IDS = {
    "price_group": "ctxtKOMG-KONDA[0,{row}]",
    "customer_group": "ctxtKOMG-KDGRP[1,{row}]",
    "product_type": "ctxtKOMG-ZZPRODTYPE[2,{row}]",
    "product_category": "ctxtKOMG-ZZPRODCAT[3,{row}]",
    "emission": "ctxtKOMG-ZZEMISSION[4,{row}]",
    "color_group": "ctxtKOMG-ZZCOLORGRP[5,{row}]",
    "amount": "txtKONP-KBETR[9,{row}]",
    "valid_from": "ctxtRV13A-DATAB[15,{row}]",
    "valid_to": "ctxtRV13A-DATBI[16,{row}]",
}


class PricingRowError(RuntimeError):
    pass


class PricingMaterialNotFoundError(PricingRowError):
    def __init__(self, material, message):
        super().__init__(message)
        self.material = material


class PricingSaveUnconfirmedError(RuntimeError):
    """Save was attempted; never automatically replay a VK11 create."""


class PricingBatchStopped(RuntimeError):
    """Stop was requested before the task's single Save."""


class Vk11PricingRunner:
    def __init__(self, sap: SapGuiClient, log, *, format_name=PRICING_FORMAT):
        if format_name not in PRICING_FORMATS:
            raise ValueError(f"Unsupported pricing format: {format_name}")
        self.sap, self.log = sap, log
        self.format_name = format_name
        self.condition_type = format_name.upper()
        self.identity = "reference" if format_name == ZPD6_FORMAT else "material"
        self.value_ids = ZPD6_VALUE_IDS if format_name == ZPD6_FORMAT else VALUE_IDS
        self.key_combination = "Customer/Your Reference" if format_name == ZPD6_FORMAT else KEY_COMBINATION
        if format_name == ZPDA_FORMAT:
            self.value_ids = ZPDA_VALUE_IDS
            self.key_combination = ZPDA_KEY_COMBINATION
        if format_name == ZPL3_MATERIAL_FORMAT:
            self.condition_type = "ZPL3"
            self.key_combination = "Material"
        if format_name in HPL_FORMATS:
            self.identity = "product_type"
            self.value_ids = ZPL1_VALUE_IDS
            self.key_combination = ZPL1_KEY_COMBINATION
        self.key_fields = ZPL1_KEYS if format_name in HPL_FORMATS else (self.identity,)
        if format_name == ZPL3_FORMAT:
            self.value_ids = ZPL3_HPL_VALUE_IDS
            self.key_fields = ZPL3_HPL_KEYS
            self.key_combination = ZPL3_HPL_KEY_COMBINATION
        if format_name == ZPL3_MFB_FORMAT:
            self.condition_type = "ZPL3"
            self.identity = "product_type"
            self.key_fields = MFB_KEYS
            self.value_ids = MFB_VALUE_IDS
            self.key_combination = MFB_KEY_COMBINATION
        if format_name == ZPL1_MFB_FORMAT:
            self.condition_type = "ZPL1"
            self.identity = "product_type"
            self.key_fields = MFB_KEYS[:-1]
            self.value_ids = ZPL1_MFB_VALUE_IDS
            self.key_combination = ZPL1_MFB_KEY_COMBINATION
        if format_name == ZPDI_FORMAT:
            self.identity = "price_group"
            self.key_fields = ZPDI_KEYS
            self.value_ids = ZPDI_VALUE_IDS
            self.key_combination = ZPDI_KEY_COMBINATION

    def _headers(self, item):
        if (self.format_name in HPL_FORMATS and self.format_name != ZPL3_FORMAT) or self.format_name in {ZPL1_MFB_FORMAT, ZPDI_FORMAT, ZPL3_MATERIAL_FORMAT}:
            return []
        fields = [(CUSTOMER_ID, item.customer)]
        if self.format_name in {PRICING_FORMAT, ZPL3_MFB_FORMAT, ZPL3_FORMAT}:
            fields.append((REFERENCE_ID, item.reference))
        return fields

    def _identity_key(self, value):
        return self._code_key(value, numeric_padding=self.identity == "material")

    def _value_field(self, name, visible):
        path = TABLE_ID + "/" + self.value_ids[name].format(row=visible)
        if self.format_name == ZPL1_MFB_FORMAT and name == "currency":
            # QAS exposes the same KONWA column as either GuiTextField or
            # GuiCTextField depending on the current fast-entry screen state.
            field = self.sap.session.findById(path, False)
            if field is None:
                field = self.sap.session.findById(path.replace("ctxtKONP-KONWA", "txtKONP-KONWA"), False)
            if field is None:
                raise PricingRowError("ZPL1 currency field KONP-KONWA column 11 not found; nothing saved")
            return field
        return self.sap.session.findById(path)

    def _no_dialog(self, stage):
        if self.sap.session.findById("wnd[1]", False) is not None:
            raise PricingRowError(f"{stage}: unexpected SAP dialog; no automatic confirmation")

    def _status(self, stage, *, allow_warning=False, missing_materials=()) -> SapMessage:
        message = self.sap.status_bar()
        self.log.info("VK11 stage=%s type=%s id=%s message=%s", stage, message.status, message.result, message.message)
        if self.identity == "material" and missing_materials and message.status == "E" and message.result.strip() == "VK":
            bar = self.sap.session.findById("wnd[0]/sbar")
            if str(bar.MessageNumber).strip().zfill(3) == "056":
                material = str(bar.MessageParameter(0) or "").strip()
                if material and any(self._same_code(material, item.material) for item in missing_materials):
                    raise PricingMaterialNotFoundError(material, message.message)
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
                if "".join(control.Text.split()).casefold() == "".join(self.key_combination.split()).casefold():
                    matches.append(control)
            if getattr(control, "ContainerType", False):
                children = control.Children
                pending.extend(children(index) for index in range(children.Count))
        if len(matches) != 1:
            raise PricingRowError(f"Expected exactly one Key Combination: {self.key_combination}; found {len(matches)}")
        matches[0].Select()
        if not matches[0].Selected:
            raise PricingRowError("VK11 Key Combination was not selected")
        self.sap.session.findById("wnd[1]/tbar[0]/btn[0]").Press()

    @staticmethod
    def _code_key(value, *, numeric_padding=True):
        value = value.strip().casefold()
        return (value.lstrip("0") or "0") if numeric_padding and value.isdecimal() else value

    @classmethod
    def _same_code(cls, actual, expected, *, numeric_padding=True):
        return cls._code_key(actual, numeric_padding=numeric_padding) == cls._code_key(expected, numeric_padding=numeric_padding)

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

    def _validate_entries(self, items, *, header, complete, rejected, on_row_error, stop_event):
        """Enter validates the pending page; it does not save condition records."""
        session = self.sap.session
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.3)
        while True:
            self._check_stop(stop_event)
            self._no_dialog("Validate " + self.condition_type)
            try:
                self._status("Validate " + self.condition_type, missing_materials=items)
                break
            except PricingMaterialNotFoundError as exc:
                if on_row_error is None:
                    raise
                self._delete_missing_rows(items, exc, on_row_error, stop_event)
                rejected[self._code_key(exc.material)] = str(exc)
                # Delete Row itself validates the next row. Read its result before
                # sending another command; SAP may still display the old viewport.
        for path, value in self._headers(header):
            if not self._same_code(session.findById(path).Text, value, numeric_padding=path != REFERENCE_ID):
                raise PricingRowError("VK11 validated header differs from this task; nothing saved")
        self._verify_materials(items, len(items), scan_all=complete)

    def _item_key(self, item):
        if self.format_name in COMPOSITE_FORMATS:
            return (*self._hpl_key([getattr(item, name) for name in self.key_fields]), item.valid_from, item.valid_to)
        return self._identity_key(getattr(item, self.identity)), item.valid_from, item.valid_to

    def _hpl_key(self, values):
        result = []
        for name, value in zip(self.key_fields, values):
            if name in {"hpl_width", "hpl_length", "width", "length"}:
                try:
                    number = Decimal(value.strip())
                    if not number.is_finite():
                        raise InvalidOperation
                    result.append(str(number.normalize()))
                except InvalidOperation:
                    raise PricingRowError(f"Cannot verify {self.condition_type} {name}: {value!r}; nothing saved") from None
            else:
                result.append(self._code_key(value, numeric_padding=False))
        return tuple(result)

    def _row_key(self, visible):
        session = self.sap.session
        values = [session.findById(TABLE_ID + "/" + self.value_ids[name].format(row=visible)).Text.strip()
                  for name in (*self.key_fields, "valid_from", "valid_to")]
        if self.format_name in COMPOSITE_FORMATS:
            size = len(self.key_fields)
            return (*self._hpl_key(values[:size]), *values[size:])
        return self._identity_key(values[0]), values[1], values[2]

    def _delete_missing_rows(self, items, error, on_row_error, stop_event):
        session = self.sap.session
        expected = {self._item_key(item): item for item in items if self._same_code(item.material, error.material)}
        table = session.findById(TABLE_ID)
        first = int(table.VerticalScrollbar.Position)
        visible = min(int(table.VisibleRowCount), int(table.RowCount) - first)
        matches = [(index, self._row_key(index)) for index in range(visible)]
        matches = [(index, key) for index, key in matches if key in expected]
        if not matches or len({key for index, key in matches}) != len(matches):
            raise PricingRowError(f"Cannot uniquely locate missing Material {error.material} and validity periods; nothing saved")
        # Change selection locally: Deselect All is a server command and would
        # re-enter validation while an earlier Delete Row is still pending.
        for index in range(visible):
            table.GetAbsoluteRow(first + index).Selected = False
        selected = {index for index, key in matches}
        for index in selected:
            table.GetAbsoluteRow(first + index).Selected = True
        if any(bool(table.GetAbsoluteRow(first + index).Selected) != (index in selected) for index in range(visible)):
            raise PricingRowError("Cannot verify VK11 row selection for deletion; nothing saved")
        removed = [expected[key] for index, key in matches]
        for item in removed:
            on_row_error(item, str(error))
        self._check_stop(stop_event)
        session.findById(DELETE_ROW_ID).Press()
        removed_rows = {item.row_number for item in removed}
        items[:] = [item for item in items if item.row_number not in removed_rows]
        self.log.info("VK11 stage=delete_missing_rows material=%s excel_rows=%s remaining_prepared=%s",
                      error.material, sorted(removed_rows), len(items))

    def _verify_materials(self, items, entered, *, scan_all):
        # Enter sorts the WHOLE fast-entry table by material, including earlier pages.
        # Compare counts, not Excel positions. Before Save, verify every entered row.
        session = self.sap.session
        expected = Counter(self._item_key(item) for item in items[:entered])
        expected_items = {self._item_key(item): item for item in items[:entered]} if self.format_name in {ZPDI_FORMAT, ZPDA_FORMAT, ZPL3_MATERIAL_FORMAT} else {}
        actual = Counter()
        table = session.findById(TABLE_ID)
        first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        cursor = 0 if scan_all else first
        end = entered if scan_all else min(first + visible, entered)
        while cursor < end:
            table = session.findById(TABLE_ID)
            first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
            if not first <= cursor < first + visible:
                table.VerticalScrollbar.Position = cursor
                table = session.findById(TABLE_ID)
                first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
            if not first <= cursor < first + visible or cursor >= int(table.RowCount):
                raise PricingRowError(f"Cannot verify VK11 table row {cursor + 1}; nothing saved")
            stop = min(first + visible, int(table.RowCount), end)
            for absolute in range(cursor, stop):
                visible_row = absolute - first
                key = self._row_key(visible_row)
                actual[key] += 1
                if key in expected_items:
                    if self.format_name == ZPL3_MATERIAL_FORMAT:
                        self._verify_material_price(expected_items[key], visible_row)
                    else:
                        self._verify_discount_percentage(expected_items[key], visible_row)
            cursor = stop
        unexpected = actual - expected
        missing = expected - actual if scan_all else Counter()
        if unexpected or missing:
            self.log.error("VK11 material verification entered=%s scanned=%s missing=%s unexpected=%s",
                           entered, sum(actual.values()), dict(missing), dict(unexpected))
            raise PricingRowError(f"VK11 {self.identity} verification failed before Save: "
                                  f"missing={dict(missing)}, unexpected={dict(unexpected)}; nothing saved")
        self.log.info("VK11 stage=verify_materials entered=%s scanned=%s complete=%s",
                      entered, sum(actual.values()), scan_all)

    def _verify_material_price(self, item, visible):
        try:
            amount = Decimal(self._value_field("amount", visible).Text.strip().replace(",", ""))
            per = Decimal(self._value_field("per", visible).Text.strip().replace(",", ""))
        except InvalidOperation:
            raise PricingRowError(f"Excel row {item.row_number}: invalid ZPL3 Material price readback; nothing saved") from None
        calculation = self.sap.session.findById(TABLE_ID + f"/ctxtRV13A-KRECH[8,{visible}]")
        if (not amount.is_finite() or not per.is_finite()
                or amount != Decimal(item.amount) or per != Decimal(item.per)
                or self._value_field("currency", visible).Text.strip().upper() != item.currency
                or self._value_field("uom", visible).Text.strip().upper() != item.uom
                or calculation.Text.strip() != "C"):
            raise PricingRowError(f"Excel row {item.row_number}: ZPL3 Material price or unit differs from input; nothing saved")

    def _verify_discount_percentage(self, item, visible):
        session = self.sap.session
        condition = self.condition_type
        unit_column, calculation_column = (5, 8) if self.format_name == ZPDA_FORMAT else (10, 13)
        text = self._value_field("amount", visible).Text.strip().replace(",", "")
        if text.endswith("-"):
            text = "-" + text[:-1]
        try:
            amount = Decimal(text)
        except InvalidOperation:
            raise PricingRowError(f"Cannot verify {condition} discount: {text!r}; nothing saved") from None
        path = TABLE_ID + f"/ctxtKONP-KONWA[{unit_column},{visible}]"
        unit = session.findById(path, False)
        if unit is None:
            unit = session.findById(path.replace("ctxtKONP", "txtKONP"), False)
        calculation = session.findById(TABLE_ID + f"/ctxtRV13A-KRECH[{calculation_column},{visible}]")
        if (not amount.is_finite() or amount != -Decimal(item.amount) or unit is None
                or unit.Text.strip() != "%" or calculation.Text.strip() != "A"):
            raise PricingRowError(f"Excel row {item.row_number}: {condition} discount percentage differs from input or SAP calculation type; nothing saved")

    def _visible_row(self, absolute):
        session = self.sap.session
        table = session.findById(TABLE_ID)
        first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        if not first <= absolute < first + visible:
            table.VerticalScrollbar.Position = absolute
            table = session.findById(TABLE_ID)
            first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        if not first <= absolute < first + visible or absolute >= int(table.RowCount):
            raise PricingRowError(f"Cannot reach VK11 table row {absolute + 1}; nothing saved")
        return absolute - first

    def update_items(self, items: list[PricingItem], *, stop_event=None, on_preparing=None,
                     on_row_error=None) -> SapMessage | None:
        if not items:
            raise PricingRowError("No pricing entries to save")
        item = items[0]
        if any(entry.format_name != self.format_name for entry in items):
            raise PricingRowError("Pricing entries do not match the selected condition type")
        if any(self._headers(entry) != self._headers(item) for entry in items):
            raise PricingRowError("One VK11 task must use the same header values for every row")
        remaining = self._prepare_items(items, stop_event=stop_event, on_preparing=on_preparing,
                                        on_row_error=on_row_error)
        if not remaining:
            return None
        self._check_stop(stop_event)
        self.log.info("VK11 rows=%s stage=save_once", len(remaining))
        session = self.sap.session
        try:
            session.findById("wnd[0]").sendVKey(11)
            time.sleep(0.5)
            self._confirm_overlap_dialogs(remaining)
            message = self._status("Save " + self.condition_type, allow_warning=True)
            if message.status != "S":
                raise PricingSaveUnconfirmedError("VK11 save was not confirmed: " + (message.message or "no success message"))
            return message
        except PricingSaveUnconfirmedError:
            raise
        except Exception as exc:
            raise PricingSaveUnconfirmedError(f"VK11 save was not confirmed: {exc}") from exc

    def _prepare_items(self, items, *, stop_event=None, on_preparing=None, on_row_error=None):
        item = items[0]
        self._check_stop(stop_event)
        self.log.info("VK11 customer=%s reference=%s rows=%s stage=open",
                      item.customer, item.reference, len(items))
        self.reset_to_vk11()
        session = self.sap.session
        session.findById(CONDITION_ID).Text = self.condition_type
        session.findById("wnd[0]").sendVKey(0)
        self._status("Open " + self.condition_type)
        self._select_key_combination()
        self._no_dialog("Open " + self.condition_type + " fast entry")
        for path, value in self._headers(item):
            field = session.findById(path)
            if not field.Changeable:
                raise PricingRowError(f"VK11 input is not editable: {path}")
            maximum = getattr(field, "MaxLength", None) if self.format_name == ZPDA_FORMAT else None
            if maximum and len(value) > int(maximum):
                raise PricingRowError(f"VK11 header exceeds SAP field length {maximum}: {path}; nothing saved")
            field.Text = value
            if not self._same_code(field.Text, value, numeric_padding=path != REFERENCE_ID):
                raise PricingRowError(f"VK11 input did not retain requested value: {path}")
        prepared, rejected = [], {}
        for index, entry in enumerate(items, 1):
            self._check_stop(stop_event)
            if self._code_key(entry.material) in rejected:
                on_row_error(entry, rejected[self._code_key(entry.material)])
                continue
            table = session.findById(TABLE_ID)
            first, visible = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
            if prepared and not first <= len(prepared) < first + visible:
                self._validate_entries(prepared, header=item, complete=False, rejected=rejected,
                                       on_row_error=on_row_error, stop_event=stop_event)
                if self._code_key(entry.material) in rejected:
                    on_row_error(entry, rejected[self._code_key(entry.material)])
                    continue
            # Deleting invalid rows compacts the table; append after retained rows.
            absolute = len(prepared)
            visible = self._visible_row(absolute)
            if on_preparing is not None:
                on_preparing(entry, index, len(items))
            self._check_stop(stop_event)
            occupied = any(session.findById(TABLE_ID + "/" + self.value_ids[name].format(row=visible)).Text.strip()
                           for name in self.key_fields)
            if occupied:
                raise PricingRowError(f"VK11 target row is not empty at Excel row {entry.row_number}; nothing saved")
            for name, suffix in self.value_ids.items():
                if name == "processing_status" and not entry.processing_status:
                    continue
                if name == "calculation_type" and not entry.calculation_type:
                    continue
                field = self._value_field(name, visible)
                if not field.Changeable:
                    raise PricingRowError(f"Excel row {entry.row_number}: VK11 input is not editable: {name}")
                value = getattr(entry, name)
                maximum = getattr(field, "MaxLength", None) if self.format_name in COMPOSITE_FORMATS or self.format_name in {ZPD6_FORMAT, ZPDA_FORMAT, ZPL3_MATERIAL_FORMAT} else None
                if maximum and len(value) > int(maximum):
                    raise PricingRowError(f"Excel row {entry.row_number}: {name} exceeds SAP field length {maximum}; nothing saved")
                field.Text = value
            prepared.append(entry)
            self.log.info("VK11 Excel row=%s identifier=%s table_row=%s stage=prepared_not_saved",
                          entry.row_number, entry.display_identifier, absolute + 1)
        self._check_stop(stop_event)
        self._validate_entries(prepared, header=item, complete=True, rejected=rejected,
                               on_row_error=on_row_error, stop_event=stop_event)
        self._check_stop(stop_event)
        return prepared
