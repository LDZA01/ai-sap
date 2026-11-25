"""Download-only templates; SAP execution and upload validation stay in their readers."""
from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.bom_reader import OUTPUT_COLUMNS, REQUIRED_COLUMNS
from app.characteristic_reader import VALUE_HEADERS
from app.info_record_reader import INFO_RECORD_FORMAT, REQUIRED_HEADERS as INFO_HEADERS
from app.info_record_flag_reader import INFO_RECORD_FLAG_FORMAT
from app.info_record_flag_actions import FLAG_RESULT_HEADERS
from app.min_max_stock_reader import MIN_MAX_STOCK_FORMAT, REQUIRED_HEADERS as STOCK_HEADERS
from app.pricing_reader import PRICING_FORMAT, ZPD6_FORMAT, ZPDA_FORMAT, ZPDI_FORMAT, ZPL1_FORMAT, ZPL1_MFB_FORMAT, ZPL3_FORMAT, ZPL3_MFB_FORMAT, PRICING_SHEETS
from app.pricing_reader import ZPL3_MATERIAL_FORMAT


@dataclass(frozen=True)
class Column:
    example: str | int | float
    guidance: str
    kind: str = "text"
    required: bool = True
    purpose: str = "lookup"


@dataclass(frozen=True)
class InputTemplate:
    title: str
    filename: str
    summary: str
    columns: dict[str, Column]


STATUS = Column("", "เว้นว่าง ระบบบันทึกผลให้; แถวที่มี Success จะถูกข้าม", "output", False)
MATERIAL = Column("MAT000001", "รหัส Material ที่มีอยู่จริงใน SAP; เก็บเป็น Text เพื่อรักษาเลขศูนย์นำหน้า")
COLORS = {
    "lookup": ("D9D9D9", "FFFFFF", "ค้นหา / ระบุรายการ"),
    "update": ("C6E0B4", "E2EFDA", "ค่าที่กรอกใน SAP"),
    "output": ("E7E6E6", "F2F2F2", "ผลลัพธ์จากระบบ"),
}


def _characteristic(title: str, format_name: str, example: str, guidance: str) -> InputTemplate:
    return InputTemplate(title, f"Template_{format_name}.xlsx", guidance + " · Status เว้นว่าง", {
        "Item": MATERIAL,
        VALUE_HEADERS[format_name]: Column(example, guidance, purpose="update"),
        "Status": STATUS,
    })


TEMPLATES = {
    ZPL1_FORMAT: InputTemplate(
        "ZPL1 – HPL-Prd.Type / Plate / Thickness / Width(Ft) / Length(Ft) / ColorGrp", "Template_ZPL1_HPL.xlsx",
        "ข้อมูลเริ่มแถว 11 · ใช้คีย์ HPL ทั้ง 6 ช่อง · ราคา 1 PC · กรอกครบแล้ว Save รวม",
        {
            "Product Type": Column("HPL", "รหัส Product Type ตาม SAP"),
            "HPL Plate": Column("26", "รหัส HPL Plate ตาม SAP; เก็บเป็น Text"),
            "HPL Thickness": Column("C", "รหัสความหนา เช่น C ตาม SAP"),
            "HPL Width (Ft.)": Column(4, "ความกว้างหน่วยฟุต เป็นตัวเลขมากกว่า 0", "number"),
            "HPL Length (Ft.)": Column(8, "ความยาวหน่วยฟุต เป็นตัวเลขมากกว่า 0", "number"),
            "HPL Color Grp": Column("H007", "รหัส Color Group ตาม SAP"),
            "Condition Amount": Column(3500, "ราคาตั้งแต่ 0 ต่อ 1 PC; ใช้ตัวเลข ไม่ใส่คั่นหลักพัน", "number", purpose="update"),
            "Condition currency": Column("THB", "รหัสสกุลเงินตาม SAP", purpose="update"),
            "Valid From": Column("01.01.2025", "วันเริ่ม DD.MM.YYYY หรือวันที่ Excel", purpose="update"),
            "Valid To": Column("31.12.2025", "วันสิ้นสุดต้องไม่ก่อนวันเริ่ม; คีย์ HPL ทั้ง 6 ช่องเหมือนกันต้องไม่มีช่วงวันทับกันในไฟล์", purpose="update"),
            "Upload Status": Column("", "ผลรันจากระบบ; เว้นว่าง", "output", False),
            "Upload Message": Column("", "ข้อความผลจาก SAP; ระบบกรอกให้", "output", False),
            "Upload Fingerprint": Column("", "ระบบใช้ตรวจ Success เมื่อรันซ้ำ; ห้ามแก้", "output", False),
        },
    ),
    ZPD6_FORMAT: InputTemplate(
        "ZPD6 – Customer / Reference", "Template_ZPD6_Upload.xlsx",
        "Customer ที่ B1 จำเป็น · ข้อมูลเริ่มแถว 4 · amount เป็นเปอร์เซ็นต์ เช่น 5 = 5% · กรอกครบแล้ว Save รวม",
        {
            "Ref.": Column("690513-AT-01", "Your Reference ของแต่ละรายการ; เก็บเป็น Text"),
            "Proc. Stat": Column("", "เว้นว่างเพื่อใช้ค่าเริ่มต้นของ SAP หรือระบุรหัส Processing Status", required=False, purpose="update"),
            "amount": Column(5, "ตัวเลขตั้งแต่ 0 เช่น 5 หมายถึง 5%; ไม่ใช้รูปแบบเปอร์เซ็นต์ใน Excel", "number", purpose="update"),
            "unit": Column("%", "เว้นว่างหรือกรอก %; ระบบใช้หน่วยเปอร์เซ็นต์", required=False, purpose="update"),
            "valid from": Column("13.05.2026", "วันเริ่ม DD.MM.YYYY หรือวันที่ Excel", purpose="update"),
            "valid to": Column("31.12.2026", "วันสิ้นสุดต้องไม่ก่อนวันเริ่ม; Reference เดียวกันต้องไม่มีช่วงวันทับกันในไฟล์", purpose="update"),
            "Upload Status": Column("", "ผลรันจากระบบ; เว้นว่าง", "output", False),
            "Upload Message": Column("", "ข้อความผลจาก SAP; ระบบกรอกให้", "output", False),
            "Upload Fingerprint": Column("", "ระบบใช้ตรวจ Success เมื่อรันซ้ำ; ห้ามแก้", "output", False),
        },
    ),
    PRICING_FORMAT: InputTemplate(
        "ZP02 – Export Price", "Template_ZP02_Upload.xlsx",
        "Customer ที่ B1 และ Reference ที่ B2 จำเป็น · ข้อมูลเริ่มแถว 4 · กรอกครบแล้ว Save ครั้งเดียว · Upload Status เป็นผลจากระบบ ห้ามแก้โดยไม่ตรวจ SAP",
        {
            "Material": MATERIAL,
            "Status": Column("", "ช่องตามตาราง SAP เดิม ไม่ใช้เป็นผลรัน; เว้นว่าง", "output", False),
            "Description": Column("", "ไม่ใช้เป็น Input; เว้นว่าง", "output", False),
            "Proc. Status": Column("", "ไม่ใช้เป็น Input; เว้นว่าง", "output", False),
            "Amount": Column(7.03, "ราคาตั้งแต่ 0 ใช้ตัวเลขตามปกติ ไม่ใส่คั่นหลักพัน", "number", purpose="update"),
            "Currency": Column("USD", "รหัสสกุลเงินตาม SAP", purpose="update"),
            "Per": Column(1, "จำนวนต่อหน่วยราคา เป็นจำนวนเต็มมากกว่า 0", "number", purpose="update"),
            "UoM": Column("KG", "หน่วยตาม SAP และ Material", purpose="update"),
            "Cal. Type": Column("", "ยังไม่รองรับการกรอกช่องนี้; เว้นว่าง", "output", False),
            "Scale": Column("", "ยังไม่รองรับการกรอกช่องนี้; เว้นว่าง", "output", False),
            "Valid From": Column("01.10.2026", "วันเริ่ม DD.MM.YYYY หรือวันที่ Excel", purpose="update"),
            "Valid To": Column("31.12.9999", "วันสิ้นสุดต้องไม่ก่อนวันเริ่ม; ช่วงวันของ Material เดียวกันต้องไม่ทับกันในไฟล์", purpose="update"),
            "Upload Status": Column("", "ผล Success / Error / Processing / Review Required; อย่าใช้ Status เดิมแทน", "output", False),
            "Upload Message": Column("", "ข้อความผลจาก SAP; ระบบกรอกให้", "output", False),
            "Upload Fingerprint": Column("", "ระบบใช้ตรวจข้อมูล Success เมื่อรันซ้ำ; ห้ามแก้", "output", False),
        },
    ),
    "paper": _characteristic("Paper Y/N", "paper", "Yes", "Paper ใช้ Yes / No / E ตามค่าที่ต้องการใน SAP"),
    "vendor": _characteristic("Vendor", "vendor", "00100509", "กรอก Vendor code เป็นรหัสผู้ขาย ไม่ใช่ชื่อบริษัท"),
    "edgeband_vendor": _characteristic("Edgeband Vendor", "edgeband_vendor", "00100509", "กรอก Vendor code เป็นรหัสผู้ขายสำหรับ Edgeband"),
    "country_region": _characteristic("Country/Region Key", "country_region", "TH", "กรอก Country code เช่น TH หรือ CN ไม่ใช่ชื่อประเทศ"),
    "melamine_color": _characteristic("Melamine Color", "melamine_color", "White", "กรอกชื่อสีใน Melamine Color ตามค่าที่ต้องการ"),
    "hpl_color_code": _characteristic("HPL Color code", "hpl_color_code", "PL 1114 T", "กรอกรหัส HPL Color code ให้ครบตามรายการใน SAP; ระบบค้นหาชื่อ characteristic และเลือกรหัสที่ตรงกัน"),
    INFO_RECORD_FORMAT: InputTemplate(
        "Info Record - Tolerance", "Template_Info_Record_Tolerance.xlsx",
        "Plnt เว้นว่างได้ · Tax Code ว่าง = คงค่าเดิมใน SAP · tolerance ต้องมีค่า รวมถึง 0",
        dict(zip(INFO_HEADERS, (
            Column("5300121689", "รหัส Info Record ที่มีอยู่จริงใน SAP"),
            MATERIAL,
            Column("00100509", "รหัส Supplier; เก็บเป็น Text เพื่อรักษาเลขศูนย์นำหน้า"),
            Column("SHO1", "รหัส Purchasing Organization"),
            Column("PPM1", "ต้องมีหัวคอลัมน์นี้; ค่าว่างจะล้าง Plant ในหน้าค้นหา SAP", required=False),
            Column(30, "ค่า Overdelivery ใหม่ เป็นตัวเลขตั้งแต่ 0; กรอก 30 หมายถึง 30% ไม่ต้องตั้งรูปแบบเปอร์เซ็นต์", "number", purpose="update"),
            Column(30, "ค่า Underdelivery ใหม่ เป็นตัวเลขตั้งแต่ 0; ห้ามเว้นว่าง", "number", purpose="update"),
        ))) | {
            "Tax Code": Column("V7", "กรอกเมื่อประสงค์เปลี่ยน Tax Code; ว่างจะคงค่าเดิมใน SAP", required=False, purpose="update"),
            "Status": STATUS,
        },
    ),
    INFO_RECORD_FLAG_FORMAT: InputTemplate(
        "Info Record - Flag", "Template_Info_Record_Flag.xlsx",
        "เลือกตั้ง / ยกเลิก / ไม่เปลี่ยน Flag บนหน้าเว็บต่อ task · ทำเฉพาะช่องที่มี · เปลี่ยนตัวเลือกแล้วแถว Success เดิมจะทำใหม่",
        {
            "Info Rec.": Column("5300147885", "รหัส Info Record ที่มีอยู่จริงใน SAP; ต้องกรอกทุกแถว"),
            "Material": Column("MAT000001", "รหัส Material; ไม่บังคับ ค่าว่างจะล้างช่องค้นหาใน SAP", required=False),
            "Supplier": Column("102779", "รหัส Supplier; ไม่บังคับ ค่าว่างจะล้างช่องค้นหาใน SAP", required=False),
            "POrg": Column("SHO1", "รหัส Purchasing Organization; ต้องกรอกทุกแถว"),
            "Plnt": Column("PPM1", "รหัส Plant; ไม่บังคับ ค่าว่างจะล้างช่องค้นหาใน SAP", required=False),
        } | {
            "Status": Column("", "เว้นว่างสำหรับงานใหม่; Success ข้ามเมื่อค่าที่เคยสั่งตรงกับ task นี้", "output", False),
        } | dict(zip(FLAG_RESULT_HEADERS, (
            Column("", "ผลลัพธ์ — ค่าที่สั่งสำหรับ Complete: on / off / keep; ห้ามกรอกหรือแก้เอง", "output", False),
            Column("", "ผลลัพธ์ — ค่าที่สั่งสำหรับ Purch. org.: on / off / keep; ห้ามกรอกหรือแก้เอง", "output", False),
            Column("", "ผลลัพธ์ — Complete ที่อ่านได้: on / off / not available; ดู Status ประกอบเพื่อยืนยัน Save", "output", False),
            Column("", "ผลลัพธ์ — Purch. org. ที่อ่านได้: on / off / not available; ดู Status ประกอบเพื่อยืนยัน Save", "output", False),
        ))),
    ),
    MIN_MAX_STOCK_FORMAT: InputTemplate(
        "Min-Max Stock", "Template_Min_Max_Stock.xlsx",
        "Material และ Plant ต้องมีค่าทุกแถว · Min / Max เป็นตัวเลขตั้งแต่ 0 · Status เว้นว่าง",
        dict(zip(STOCK_HEADERS, (
            MATERIAL,
            Column("PPM1", "Plant ของแต่ละแถว จำเป็นต้องกรอก; Material เดียวกันใส่หลาย Plant แยกแถวได้"),
            Column(50, "ค่า Min / Reorder Point เป็นตัวเลขตั้งแต่ 0; ห้ามเว้นว่าง", "number", purpose="update"),
            Column(150, "ค่า Max / Maximum Stock Level เป็นตัวเลขตั้งแต่ 0; ห้ามเว้นว่าง", "number", purpose="update"),
        ))) | {"Status": STATUS},
    ),
    "bom": InputTemplate(
        "SAP BOM Upload", "Template_BOM_Data.xlsx",
        "หนึ่งแถวต่อ Component · Material / Plant / BOM_Usage / Valid_From เดียวกันรวมเป็นหนึ่งกลุ่ม BOM",
        dict(zip(REQUIRED_COLUMNS, (
            MATERIAL,
            Column("PPM1", "Plant ที่สร้าง BOM"),
            Column("1", "รหัส BOM Usage"),
            Column("01.11.2026", "วันที่เริ่มใช้ รูปแบบ DD.MM.YYYY"),
            Column("COMP000001", "รหัส Component ที่มีอยู่จริงใน SAP", purpose="update"),
            Column(2, "จำนวน Component เป็นตัวเลข", "number", purpose="update"),
            Column("L", "รหัส Item Category ตาม SAP เช่น L", purpose="update"),
        ))) | {
            "Component_UOM": Column("PC", "หน่วยนับ Component ตาม SAP; เว้นว่างได้", required=False, purpose="update"),
        } | {name: Column("", "เว้นว่าง ระบบบันทึกผลให้", "output", False) for name in OUTPUT_COLUMNS},
    ),
}


TEMPLATES[ZPL3_MATERIAL_FORMAT] = InputTemplate(
    "ZPL3 – Material", "Template_ZPL3_Material.xlsx",
    "ชีต ZPL3-material · หัวคอลัมน์แถว 1 ข้อมูลเริ่ม A2 · ไม่ใช้ Customer/Ref · THB / 1 PC · กรอกครบแล้ว Save รวม",
    {
        "Material": Column("PRP300F4AA7", "รหัส Material สำหรับ SAP; เก็บเป็น Text"),
        "Amount": Column(499, "ราคาตั้งแต่ 0 บาท ต่อ 1 PC", "number", purpose="update"),
        "Unit": Column("THB", "สกุลเงิน THB; เว้นว่างเพื่อใช้ THB", required=False, purpose="update"),
        "Per": Column(1, "กรอก 1 หรือเว้นว่างเพื่อใช้ 1", "number", False, "update"),
        "UoM": Column("PC", "กรอก PC หรือเว้นว่างเพื่อใช้ PC", required=False, purpose="update"),
        "Valid From": TEMPLATES[ZPL1_FORMAT].columns["Valid From"],
        "Valid To": Column("31.12.9999", "วันสิ้นสุด DD.MM.YYYY หรือวันที่ Excel; Material เดิมซ้ำให้แยก task", purpose="update"),
        **{name: column for name, column in TEMPLATES[ZPL1_FORMAT].columns.items() if column.kind == "output"},
    },
)


TEMPLATES[ZPL3_FORMAT] = InputTemplate(
    "ZPL3 – HPL-Cust / Your Ref. / Prd.Type / Plate / Thick / W / L / ColGrp / SPC",
    "Template_ZPL3_HPL.xlsx",
    "ชีต adjust HPL · Customer B1 / Ref B2 จำเป็น · ข้อมูลเริ่ม A4 · PF Grade ว่างใช้ 0 · Special เว้นว่างได้ · THB / 1 PC",
    {
        "Prd.type": TEMPLATES[ZPL1_FORMAT].columns["Product Type"],
        "HPL PF Grade": Column("0", "รหัส HPL PF Grade; เว้นว่างใช้ 0", required=False),
        "HPL plate": Column("09", "รหัส HPL Plate สำหรับ SAP; เก็บเป็น Text เพื่อรักษาเลขศูนย์นำหน้า"),
        "thickness": TEMPLATES[ZPL1_FORMAT].columns["HPL Thickness"],
        "width": TEMPLATES[ZPL1_FORMAT].columns["HPL Width (Ft.)"],
        "length": TEMPLATES[ZPL1_FORMAT].columns["HPL Length (Ft.)"],
        "color group": TEMPLATES[ZPL1_FORMAT].columns["HPL Color Grp"],
        "special": Column("", "รหัส Special ของแต่ละรายการ; เว้นว่างได้", required=False),
        "amount": Column(585, "ราคาตั้งแต่ 0 บาท ต่อ 1 PC", "number", purpose="update"),
        "Currency": Column("THB", "กรอก THB หรือเว้นว่างเพื่อใช้ THB", required=False, purpose="update"),
        "Per": Column(1, "กรอก 1 หรือเว้นว่างเพื่อใช้ 1", "number", False, "update"),
        "UoM": Column("PC", "กรอก PC หรือเว้นว่างเพื่อใช้ PC", required=False, purpose="update"),
        "Calculation Type": Column("C", "กรอก C หรือเว้นว่างเพื่อใช้ค่าเริ่มต้น SAP", required=False, purpose="update"),
        "valid from": TEMPLATES[ZPL1_FORMAT].columns["Valid From"],
        "valid to": TEMPLATES[ZPL1_FORMAT].columns["Valid To"],
        **{name: column for name, column in TEMPLATES[ZPL1_FORMAT].columns.items() if column.kind == "output"},
    },
)


TEMPLATES[ZPDI_FORMAT] = InputTemplate(
    "ZPDI – Price Grp / Cust.Group / Prd.Type / Prd.Cat / Emission / Color.Grp",
    "Template_ZPDI.xlsx",
    "ชีต ZPDI · หัวคอลัมน์แถว 10 ข้อมูลเริ่มแถว 11 · Amount 30 = ส่วนลด 30% · SAP แสดงเครื่องหมายลบอัตโนมัติ",
    {
        "Price_G": Column("33", "รหัส Price Group; เก็บเป็น Text เพื่อรักษาเลขศูนย์นำหน้า"),
        "Cust_G": Column("PO", "รหัส Customer Group สำหรับ SAP"),
        "Pro_Type": Column("MFMDF", "รหัส Product Type สำหรับ SAP"),
        "Pro_Cat": Column("N", "รหัส Product Category สำหรับ SAP"),
        "Emission": Column("A", "รหัส Emission สำหรับ SAP"),
        "Color_G": Column("2001", "รหัส Color Group; เก็บเป็น Text"),
        "Amount": Column(30, "ขนาดส่วนลดตั้งแต่ 0; 30 = 30% ไม่ต้องใส่เครื่องหมายลบหรือใช้รูปแบบเปอร์เซ็นต์ใน Excel", "number", purpose="update"),
        "Valid_From": TEMPLATES[ZPL1_FORMAT].columns["Valid From"],
        "Valid_To": TEMPLATES[ZPL1_FORMAT].columns["Valid To"],
        **{name: column for name, column in TEMPLATES[ZPL1_FORMAT].columns.items() if column.kind == "output"},
    },
)


TEMPLATES[ZPDA_FORMAT] = InputTemplate(
    "ZPDA – Customer / Material", "Template_ZPDA.xlsx",
    "Customer ที่ B4 จำเป็น · ข้อมูลเริ่มแถว 11 · Amount 5 = ส่วนลด 5% · SAP เติมเครื่องหมายลบให้",
    {
        "Material": Column("P0AA00100912", "รหัส Material สำหรับ SAP; เก็บเป็น Text"),
        "Amount": Column(5, "ขนาดส่วนลดตั้งแต่ 0; 5 = 5% ไม่ต้องใส่เครื่องหมายลบหรือใช้รูปแบบเปอร์เซ็นต์ใน Excel", "number", purpose="update"),
        "Valid From": TEMPLATES[ZPL1_FORMAT].columns["Valid From"],
        "Valid To": TEMPLATES[ZPL1_FORMAT].columns["Valid To"],
        **{name: column for name, column in TEMPLATES[ZPL1_FORMAT].columns.items() if column.kind == "output"},
    },
)


TEMPLATES[ZPL1_MFB_FORMAT] = InputTemplate(
    "ZPL1 – Prd.Type / Prd.Cat / Emission / Thickness / W.(FT) / L.(FT) / Col.Grp",
    "Template_ZPL1_Product_Category.xlsx",
    "ชีต ZPL1 · หัวคอลัมน์แถว 10 ข้อมูลเริ่มแถว 11 · คีย์ 7 ช่อง · THB / 1 PC · ไม่ใช้ Customer/Ref/Special",
    {
        "PROD_TYPE": Column("MFC", "รหัส Product Type สำหรับ SAP"),
        "PROD_CAT": Column("A", "รหัส Product Category สำหรับ SAP"),
        "EMISSION": Column("D", "รหัส Emission สำหรับ SAP"),
        "THICKNESS": Column("P10", "รหัส Thickness เช่น P10 สำหรับ SAP"),
        "WIDTH_FT": TEMPLATES[ZPL1_FORMAT].columns["HPL Width (Ft.)"],
        "LENGTH_FT": TEMPLATES[ZPL1_FORMAT].columns["HPL Length (Ft.)"],
        "COLORGRP": Column("3002", "รหัส Color Group; เก็บเป็น Text เพื่อรักษาเลขศูนย์นำหน้า"),
        "AMOUNT": Column(1, "ราคาตั้งแต่ 0 บาท ต่อ 1 PC", "number", purpose="update"),
        "Valid_From": TEMPLATES[ZPL1_FORMAT].columns["Valid From"],
        "Valid_To": TEMPLATES[ZPL1_FORMAT].columns["Valid To"],
        **{name: column for name, column in TEMPLATES[ZPL1_FORMAT].columns.items() if column.kind == "output"},
    },
)


TEMPLATES[ZPL3_MFB_FORMAT] = InputTemplate(
    "ZPL3 – Cust / Your Ref. / Prd.Type / Prd.Cat / Emis / Thick / W. / L. / Col.Grp / SPC",
    "Template_ZPL3_MFB.xlsx",
    "ชีต adjust MFB · Customer B1 / Ref B2 จำเป็น · ข้อมูลเริ่มคอลัมน์ A แถว 4 · Special เว้นว่างได้ · THB / 1 PC",
    {
        "Prd.type": Column("MFMDF", "รหัส Product Type สำหรับ SAP"),
        "Prd.cat": Column("M", "รหัส Product Category สำหรับ SAP"),
        "emission": Column("A", "รหัส Emission สำหรับ SAP"),
        "thickness": Column("P08", "รหัส Thickness สำหรับ SAP เช่น P08"),
        **{name: TEMPLATES[ZPL3_FORMAT].columns[name] for name in ("width", "length")},
        "color group": Column("1002", "รหัส Color Group สำหรับ SAP; เก็บเป็น Text"),
        "special": Column("", "รหัส Special; เว้นว่างได้", required=False),
        **{name: column for name, column in TEMPLATES[ZPL3_FORMAT].columns.items()
           if name in {"amount", "Currency", "Per", "UoM", "Calculation Type", "valid from", "valid to"} or column.kind == "output"},
    },
)


def template_specs() -> dict:
    """The page and downloads use the same column descriptions."""
    return {
        key: {"title": spec.title, "summary": spec.summary, "headers": list(spec.columns)}
        for key, spec in TEMPLATES.items()
    }


@lru_cache(maxsize=1)
def build_logon_template() -> bytes:
    """Public defaults only; never copy credentials or read a user's config at runtime."""
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = "SAP Logon"
        rows = (
            ("SAP_LOGON_PATH", r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"),
            ("CONNECTION_NAME", "[91-QAS] SAP RISE S/4 HANA 1809"),
            ("CLIENT", "240"),
            ("USER", None),
            ("PASSWORD", None),
            ("LANGUAGE", "TH"),
        )
        for name, value in rows:
            sheet.append([name, value])
            key_cell, value_cell = sheet[sheet.max_row]
            for cell in (key_cell, value_cell):
                cell.font = Font(name="Calibri", size=11, color="000000")
                cell.number_format = "@"
                cell.alignment = Alignment(vertical="center", horizontal="left")
            key_cell.fill = PatternFill("solid", fgColor="D9D9D9")
            if name in {"USER", "PASSWORD"}:
                value_cell.fill = PatternFill("solid", fgColor="E2EFDA")
        sheet.column_dimensions["A"].width = 23
        sheet.column_dimensions["B"].width = 65
        sheet.sheet_format.defaultRowHeight = 15
        output = BytesIO()
        workbook.save(output)
        return output.getvalue()
    finally:
        workbook.close()


@lru_cache(maxsize=len(TEMPLATES))
def build_template(format_name: str) -> bytes:
    """Keep at most one small workbook per format in memory, never in task storage."""
    spec = TEMPLATES[format_name]
    workbook = Workbook()
    try:
        data = workbook.active
        data.title = "Data"
        data.append(list(spec.columns))
        data.freeze_panes = "A2"
        data.sheet_view.showGridLines = True
        data.sheet_format.defaultRowHeight = 15
        data.row_dimensions[1].height = 15
        border = Border(bottom=Side(style="hair", color="D9D9D9"), right=Side(style="hair", color="D9D9D9"))
        for index, (name, column) in enumerate(spec.columns.items(), 1):
            heading_color, body_color, _ = COLORS["output" if column.kind == "output" else column.purpose]
            letter = get_column_letter(index)
            header = data.cell(1, index)
            header.font = Font(name="Calibri", size=11, bold=column.purpose == "update", color="000000")
            header.fill = PatternFill("solid", fgColor=heading_color)
            header.alignment = Alignment(vertical="center", horizontal="left")
            header.border = border
            dimension = data.column_dimensions[letter]
            dimension.width = {
                "Item": 18, "Material": 18, "Component": 18,
                "Plant": 8, "Plnt": 8, "POrg": 8,
            }.get(name, max(10, min(22, len(name) + 3)))
            number_format = "0.########" if column.kind == "number" else "@"
            dimension.number_format = number_format
            dimension.fill = PatternFill("solid", fgColor=body_color)
            dimension.font = Font(name="Calibri", size=11, color="000000")
            alignment = Alignment(horizontal="center" if column.kind == "number" else "left", vertical="center")
            dimension.alignment = alignment
            # Explicit blank cells cover initial entry/paste; column defaults cover further rows.
            # No example data or instructions can accidentally be submitted as SAP input.
            for row in range(2, 202):
                cell = data.cell(row, index)
                cell.number_format = number_format
                cell.font = Font(name="Calibri", size=11, color="000000")
                cell.fill = PatternFill("solid", fgColor=body_color)
                cell.alignment = alignment
                cell.border = border

        guide = workbook.create_sheet("คำแนะนำ")
        guide.sheet_view.showGridLines = False
        guide.append([spec.title])
        guide.append(["วิธีใช้", "กรอกข้อมูลในชีต Data ตั้งแต่แถว 2; ก่อนบันทึกให้เลือกชีต Data เป็นชีตที่เปิดอยู่"])
        guide.append(["หัวคอลัมน์", "คงชื่อหัวคอลัมน์ตาม Template; แถวว่างจะถูกข้าม และเพิ่มข้อมูลได้เกิน 200 แถว"])
        guide.append(["รหัส", "ช่องรหัสตั้งเป็น Text; หากคัดลอกจากไฟล์อื่นให้วางเฉพาะค่า (Paste Values)"])
        guide.append(["ไฟล์", "บันทึกเป็น .xlsx ที่ระบบอ่านได้; ไฟล์ที่เข้ารหัส/จำกัดสิทธิ์ IRM อาจยังอ่านไม่ได้"])
        guide.append(["ก่อนเข้าคิว", "เลือกประเภทให้ตรง อัปโหลดไฟล์ Config และไฟล์ข้อมูล กดตรวจไฟล์ แล้วเพิ่มเข้าคิว"])
        guide.append(["ตัวอย่าง", "ค่าด้านล่างใช้ประกอบคำอธิบายเท่านั้น ต้องเปลี่ยนเป็นรหัสและค่าจริงของคุณ"])
        guide.append(["ข้อควรรู้", spec.summary])
        guide.append(["สีคอลัมน์", "เทา = ค้นหา / ระบุรายการ · เขียวอ่อน = ค่าที่กรอกใน SAP · เทาจาง = ผลลัพธ์จากระบบ"])
        guide.append([])
        guide.append(["คอลัมน์", "การใช้งาน", "ต้องกรอกค่า", "ตัวอย่างเท่านั้น", "คำอธิบาย"])
        for name, column in spec.columns.items():
            _, _, purpose = COLORS["output" if column.kind == "output" else column.purpose]
            guide.append([name, purpose, "ผลลัพธ์ — เว้นว่าง" if column.kind == "output" else "จำเป็น" if column.required else "เว้นว่างได้",
                          column.example, column.guidance])
        for row in guide:
            for cell in row:
                cell.font = Font(name="Calibri", size=11, color="000000")
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        guide.merge_cells("A1:E1")
        for row_number in range(2, 10):
            guide.merge_cells(start_row=row_number, start_column=2, end_row=row_number, end_column=5)
        for row_number in (1, 11):
            for cell in guide[row_number]:
                cell.fill = PatternFill("solid", fgColor="D9D9D9")
                cell.font = Font(name="Calibri", bold=True, color="000000", size=11)
        for row_number, column in enumerate(spec.columns.values(), 12):
            heading_color, body_color, _ = COLORS["output" if column.kind == "output" else column.purpose]
            for cell in guide[row_number]:
                cell.fill = PatternFill("solid", fgColor=heading_color if cell.column < 3 else body_color)
                cell.border = border
        for letter, width in {"A": 24, "B": 22, "C": 20, "D": 24, "E": 58}.items():
            guide.column_dimensions[letter].width = width
        for row_number in range(2, guide.max_row + 1):
            guide.row_dimensions[row_number].height = 24 if row_number < 11 else 32
        guide.row_dimensions[1].height = 18
        guide.row_dimensions[10].height = 8
        guide.freeze_panes = "A12"
        if format_name == ZPL3_MATERIAL_FORMAT:
            data.title = PRICING_SHEETS[format_name]
            data.freeze_panes = "A2"
            guide["B2"] = "ชีต ZPL3-material: หัวคอลัมน์แถว 1 ข้อมูลเริ่ม A2; ไม่ใช้ Customer/Ref; Unit / Per / UoM ว่างใช้ THB / 1 / PC"
            guide["B5"] = "รับ .xlsx/.xlsm ที่ไม่เข้ารหัสหรือจำกัดสิทธิ์ IRM; ระบบไม่รัน Macro; วางข้อมูลเฉพาะค่าใน Template นี้ได้"
        elif format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
            # Keep input columns adjacent, matching the other download templates.
            data.insert_rows(1, 2)
            data.title = PRICING_SHEETS[format_name]
            data.freeze_panes = "A4"
            guide["B2"] = "ชีต adjust HPL: Customer ที่ B1 / Ref ที่ B2 จำเป็น; หัวคอลัมน์แถว 3 ข้อมูลเริ่ม A4; PF Grade ว่างใช้ 0; Special เว้นว่างได้"
            guide["B5"] = "รับ .xlsx/.xlsm; ถ้าใช้สูตร ให้คำนวณใหม่และ Save ใน Excel ก่อนอัปโหลด; ระบบไม่รัน Macro"
            if format_name in {ZPL3_FORMAT, ZPL3_MFB_FORMAT}:
                data["A1"], data["A2"] = "Customer", "Ref"
                for coordinate in ("A1", "A2", "B1", "B2"):
                    data[coordinate].font = Font(name="Calibri", size=11)
                    data[coordinate].number_format = "@"
                    data[coordinate].fill = PatternFill("solid", fgColor="D9D9D9" if coordinate.startswith("A") else "FFFFFF")
                if format_name == ZPL3_MFB_FORMAT:
                    guide["B2"] = "ชีต adjust MFB: Customer ที่ B1 / Ref ที่ B2 จำเป็น; หัวคอลัมน์แถว 3 ข้อมูลเริ่ม A4 เรียงติดกัน"
                guide.append(["Customer (B1)", "ค้นหา / ระบุรายการ", "จำเป็น", "301955", "รหัส Customer สำหรับทุกรายการ"])
                guide.append(["Ref (B2)", "ค้นหา / ระบุรายการ", "จำเป็น", "RP20261001", "Your Reference สำหรับทุกรายการ; เก็บเป็น Text"])
                for row in guide.iter_rows(min_row=guide.max_row-1, max_row=guide.max_row):
                    for cell in row:
                        cell.font = Font(name="Calibri", size=11)
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
                        cell.fill = PatternFill("solid", fgColor="D9D9D9" if cell.column < 3 else "FFFFFF")
                    guide.row_dimensions[row[0].row].height = 32
        elif format_name in {ZPL1_FORMAT, ZPL1_MFB_FORMAT, ZPDI_FORMAT, ZPDA_FORMAT}:
            data.insert_rows(1, 9)
            data.title = PRICING_SHEETS[format_name]
            data.freeze_panes = "A11"
            condition = format_name.upper() if format_name in {ZPDI_FORMAT, ZPDA_FORMAT} else "ZPL1"
            for row_number, label, value in ((2, "Tcode", "/nVK11"), (3, "Condition Type", condition)):
                data.cell(row_number, 1, label)
                data.cell(row_number, 2, value)
                for cell in data[row_number][:2]:
                    cell.font = Font(name="Calibri", size=11)
                    cell.number_format = "@"
                    cell.fill = PatternFill("solid", fgColor="D9D9D9" if cell.column == 1 else "FFFFFF")
            guide["B2"] = "ชีต ZPL1: คง /nVK11 ที่ B2 และ ZPL1 ที่ B3; หัวคอลัมน์แถว 10 ข้อมูลเริ่มแถว 11"
            if format_name == ZPDI_FORMAT:
                guide["B2"] = "ชีต ZPDI: คง /nVK11 ที่ B2 และ ZPDI ที่ B3; หัวคอลัมน์แถว 10 ข้อมูลเริ่มแถว 11"
            if format_name == ZPDA_FORMAT:
                guide["B2"] = "ชีต ZPDA: /nVK11 ที่ B2 และ ZPDA ที่ B3; Customer ที่ B4 จำเป็น; หัวคอลัมน์แถว 10 ข้อมูลเริ่มแถว 11; ไม่ใช้ Agent"
                for row_number, label in ((4, "Customer No."),):
                    data.cell(row_number, 1, label)
                    for column in (1, 2):
                        cell = data.cell(row_number, column)
                        cell.font = Font(name="Calibri", size=11)
                        cell.number_format = "@"
                        cell.fill = PatternFill("solid", fgColor="D9D9D9" if column == 1 else "FFFFFF")
                    guide.append([f"{label} (B{row_number})", "ค้นหา / ระบุรายการ", "จำเป็น", "102860", "รหัส SAP สำหรับทุกรายการ; เก็บเป็น Text"])
                    for cell in guide[guide.max_row]:
                        cell.font = Font(name="Calibri", size=11)
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
                        cell.fill = PatternFill("solid", fgColor="D9D9D9" if cell.column < 3 else "FFFFFF")
                    guide.row_dimensions[guide.max_row].height = 32
            guide["B5"] = "รับ .xlsx และ .xlsm เฉพาะข้อมูล; ไม่รัน Macro และดาวน์โหลดผลเป็น .xlsx"
        elif format_name in PRICING_SHEETS:
            data.insert_rows(1, 2)
            data.title = PRICING_SHEETS[format_name]
            data.freeze_panes = "A4"
            headers = ((1, "Customer"), (2, "Reference")) if format_name == PRICING_FORMAT else ((1, "Customer"),)
            for row_number, name in headers:
                data.cell(row_number, 1, name)
                for column in (1, 2):
                    cell = data.cell(row_number, column)
                    cell.font = Font(name="Calibri", size=11, color="000000")
                    cell.number_format = "@"
                    cell.fill = PatternFill("solid", fgColor="D9D9D9" if column == 1 else "FFFFFF")
            guide["B2"] = "กรอก Customer ที่ B1 และ Reference ที่ B2 ในชีต ZP02_Upload; ข้อมูลเริ่มแถว 4"
            if format_name == ZPD6_FORMAT:
                guide["B2"] = "กรอก Customer ที่ B1 ในชีต ZPD6 - Cust - Ref; Reference อยู่แต่ละแถว เริ่มแถว 4"
            guide["B5"] = "รับ .xlsx และ .xlsm เฉพาะข้อมูล; ระบบไม่รัน Macro และดาวน์โหลดผลเป็น .xlsx"
            for name, example, guidance in (
                ("Customer (B1)", "301955", "รหัส Customer ตาม SAP; เก็บเป็น Text"),
                ("Reference (B2)", "RP20261002", "Your Reference สำหรับทุกรายการในไฟล์"),
            ):
                if format_name == ZPD6_FORMAT and name == "Reference (B2)":
                    continue
                guide.append([name, "ค้นหา / ระบุรายการ", "จำเป็น", example, guidance])
                for cell in guide[guide.max_row]:
                    cell.font = Font(name="Calibri", size=11)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    cell.fill = PatternFill("solid", fgColor="D9D9D9" if cell.column < 3 else "FFFFFF")
                guide.row_dimensions[guide.max_row].height = 32
        workbook.active = 0
        output = BytesIO()
        workbook.save(output)
        return output.getvalue()
    finally:
        workbook.close()
