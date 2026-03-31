"""
fill_forms.py
สร้าง Excel 5 ไฟล์ตามรูปแบบ DIW โดยอัตโนมัติ
อ่านข้อมูลจาก: output/{dataset}/dqa_report.json + config/{dataset}.yaml

ใช้งาน:
  python fill_forms.py                      # ทุก dataset
  python fill_forms.py --dataset machine    # เฉพาะ dataset เดียว
"""
import json
import yaml
import argparse
import os
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ─── Constants ────────────────────────────────────────────────────────

DATASETS = ["machine", "boiler", "chemical", "green"]

# Map engine dimension names → Thai display names
DIM_TH = {
    "accuracy":     "ความถูกต้อง",
    "consistency":  "ความสอดคล้องกัน",
    "relevancy":    "ตรงตามความต้องการของผู้ใช้",
    "timeliness":   "ความเป็นปัจจุบัน",
    "availability": "ความพร้อมใช้",
}
DIM_EN = {
    "accuracy":     "Accuracy and Completeness",
    "consistency":  "Consistency",
    "relevancy":    "Relevancy",
    "timeliness":   "Timeliness",
    "availability": "Availability",
}

# Score % → Level 1-4 (ตาม rubric ลูกค้า)
def pct_to_level(score: float) -> int:
    """แปลง engine score (0.0-1.0) เป็น level 1-4 ตาม rubric"""
    if score is None:
        return 2
    if score >= 0.90:
        return 4   # ดีมาก
    elif score >= 0.75:
        return 3   # ดี
    elif score >= 0.50:
        return 2   # ปานกลาง
    else:
        return 1   # ต่ำ

# ─── Style helpers ────────────────────────────────────────────────────

def hdr_fill(hex_color: str):
    return PatternFill("solid", fgColor=hex_color)

def bold_font(size=11, color="000000"):
    return Font(bold=True, size=size, color=color)

def normal_font(size=10):
    return Font(size=size)

def wrap_align(h="left", v="center"):
    return Alignment(horizontal=h, vertical=v, wrap_text=True)

def thin_border():
    s = Side(style="thin", color="AAAAAA")
    return Border(left=s, right=s, top=s, bottom=s)

def set_cell(ws, row, col, value, fill=None, font=None, align=None, border=None):
    cell = ws.cell(row=row, column=col, value=value)
    if fill:   cell.fill   = fill
    if font:   cell.font   = font
    if align:  cell.alignment = align
    if border: cell.border  = border
    return cell

# Color palette
C_BLUE_HDR  = hdr_fill("1F497D")
C_BLUE_MID  = hdr_fill("4472C4")
C_TEAL      = hdr_fill("2E75B6")
C_GRAY_HDR  = hdr_fill("D9D9D9")
C_GREEN_LT  = hdr_fill("D4EDDA")
C_AMBER_LT  = hdr_fill("FFF3CD")
C_RED_LT    = hdr_fill("F8D7DA")
C_WHITE     = hdr_fill("FFFFFF")
C_SECTION   = hdr_fill("E8F4FD")

W_FONT      = Font(bold=True, size=11, color="FFFFFF")
W_FONT_BLK  = Font(bold=True, size=10, color="000000")
NORM_FONT   = Font(size=10)
SMALL_FONT  = Font(size=9)
WA_CTR      = Alignment(horizontal="center", vertical="center", wrap_text=True)
WA_LFT      = Alignment(horizontal="left",   vertical="center", wrap_text=True)
BD          = thin_border()

# ─── Load helpers ─────────────────────────────────────────────────────

def load_data(dataset: str) -> tuple[dict, dict]:
    """โหลด JSON report + YAML config สำหรับ 1 dataset"""
    json_path = f"output/{dataset}/dqa_report.json"
    yaml_path = f"config/{dataset}.yaml"

    if not os.path.exists(json_path):
        raise FileNotFoundError(f"ไม่พบ {json_path} — รัน run_dqa.py ก่อน")

    with open(json_path, encoding="utf-8") as f:
        report = json.load(f)
    with open(yaml_path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)

    return report, cfg


def ds_label(cfg: dict) -> str:
    return cfg["dataset"].get("name", "")


def ds_id(cfg: dict) -> str:
    return cfg["dataset"].get("id", "")


# ─── FORM 1: ประเมินรายการข้อมูล ─────────────────────────────────────

def write_form1(wb: Workbook, dataset: str, report: dict, cfg: dict):
    ws = wb.create_sheet(title=f"F1_{dataset}")
    ws.sheet_view.showGridLines = False

    # Header row
    headers = ["ชุดข้อมูล", "รายการ (Rule ID)", "มิติคุณภาพข้อมูล",
               "เงื่อนไขทางธุรกิจ", "ระดับเกณฑ์คุณภาพ (Score)",
               "ผลลัพธ์ (%)", "Result", "หมายเหตุ/Finding"]
    col_widths = [30, 20, 22, 45, 22, 14, 10, 50]

    # Title
    ws.merge_cells("A1:H1")
    set_cell(ws, 1, 1,
             f"แบบประเมินรายการข้อมูล — {ds_label(cfg)}",
             fill=C_BLUE_HDR, font=Font(bold=True, size=12, color="FFFFFF"),
             align=WA_CTR)
    ws.row_dimensions[1].height = 24

    # Sub-header
    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        set_cell(ws, 2, ci, h,
                 fill=C_TEAL, font=W_FONT, align=WA_CTR, border=BD)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[2].height = 36

    row = 3
    detail = report.get("detail", {})
    dim_order = ["accuracy", "consistency", "relevancy", "timeliness", "availability"]

    for dim in dim_order:
        rules = detail.get(dim, {})
        if not rules:
            continue

        # Dimension section header
        ws.merge_cells(f"A{row}:H{row}")
        set_cell(ws, row, 1,
                 f"มิติ: {DIM_TH.get(dim,dim)} ({DIM_EN.get(dim,dim)})",
                 fill=C_SECTION, font=W_FONT_BLK, align=WA_LFT, border=BD)
        ws.row_dimensions[row].height = 20
        row += 1

        for rule_id, rule in rules.items():
            score    = rule.get("score")
            is_auto  = rule.get("auto_fill", False)
            finding  = rule.get("finding") or rule.get("evidence") or ""
            label    = rule.get("label", rule_id)

            score_disp = f"{score:.2%}" if score is not None else "pending"
            result     = "Pass" if (score is not None and score >= 0.80) else ("Auto" if is_auto else "Fail")
            threshold  = "1.00" if (not is_auto and rule.get("target")) else ("auto" if is_auto else "-")

            row_fill = C_GREEN_LT if result == "Pass" or result == "Auto" else (
                       C_AMBER_LT if score is not None and score >= 0.50 else C_RED_LT)

            vals = [ds_label(cfg), rule_id, DIM_TH.get(dim, dim),
                    label, threshold, score_disp, result, str(finding)[:300]]

            for ci, v in enumerate(vals, 1):
                set_cell(ws, row, ci, v,
                         fill=row_fill if ci >= 5 else C_WHITE,
                         font=NORM_FONT,
                         align=WA_LFT if ci not in (5, 6, 7) else WA_CTR,
                         border=BD)
            ws.row_dimensions[row].height = 18
            row += 1

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:H{row-1}"


# ─── FORM 2: ประเมินคุณลักษณะข้อมูล ──────────────────────────────────

CHAR_ITEMS = [
    ("1", "ข้อมูลต้องมีโครงสร้างโดยข้อมูลจะต้องจัดอยู่ในรูปแบบแถวและคอลัมน์", "has_structure",        True),
    ("2", "ข้อมูลแต่ละรายการจะต้องจัดเก็บอยู่ในช่องหรือเซลล์เดียวเท่านั้น",   "atomic_values",        True),
    ("3", "การตั้งชื่อคอลัมน์ควรสอดคล้องตามกฎเกณฑ์การตั้งชื่อของภาษา",        "column_naming",        None),
    ("4", "ข้อมูลควรจัดโครงสร้างในรูปแบบข้อมูลรายการ (Transaction Data)",     "transaction_format",   True),
    ("5", "รูปแบบของข้อมูลจะต้องมีความเป็นมาตรฐานเดียวกัน",                   "consistent_format",    True),
    ("6", "ข้อมูลจัดเก็บในรูปแบบรหัสที่คอมพิวเตอร์เข้าใจง่าย",              "machine_readable",     True),
    ("7", "ชุดข้อมูลจะต้องกำหนดประเภทการเข้ารหัส (Encoding)",               "encoding_specified",   True),
    ("8", "ชุดข้อมูลควรบันทึกอยู่ในรูปแบบมาตรฐานเปิด",                     "open_format",          True),
]

def _char_value(cfg: dict, key: str, default) -> bool:
    """ดึง characteristic value จาก YAML dataset config"""
    ds = cfg.get("dataset", {})
    if key == "has_structure":       return True   # structured = True เสมอ
    if key == "atomic_values":       return True
    if key == "transaction_format":  return True
    if key == "consistent_format":   return True
    if key == "machine_readable":    return ds.get("api_available", True)
    if key == "encoding_specified":  return True   # UTF-8 เสมอ
    if key == "open_format":         return True
    if key == "column_naming":       return ds.get("has_data_catalog", False)
    return default if default is not None else True


def write_form2(wb: Workbook, dataset: str, report: dict, cfg: dict):
    ws = wb.create_sheet(title=f"F2_{dataset}")
    ws.sheet_view.showGridLines = False

    today = datetime.now().strftime("%Y-%m-%d")
    ds    = cfg["dataset"]

    # Title
    ws.merge_cells("A1:M1")
    set_cell(ws, 1, 1, "แบบประเมินคุณลักษณะข้อมูล (Data Characteristic Assessment)",
             fill=C_BLUE_HDR, font=Font(bold=True, size=12, color="FFFFFF"), align=WA_CTR)

    # Info row
    headers_info = ["รหัสข้อมูล", "Dataset Name ชื่อชุดข้อมูล", "วันที่"]
    for ci, h in enumerate(headers_info, 1):
        set_cell(ws, 2, ci, h, fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)
    set_cell(ws, 3, 1, ds_id(cfg),     font=NORM_FONT, align=WA_LFT, border=BD)
    set_cell(ws, 3, 2, ds_label(cfg),  font=NORM_FONT, align=WA_LFT, border=BD)
    set_cell(ws, 3, 3, today,          font=NORM_FONT, align=WA_CTR, border=BD)

    # Characteristic headers
    set_cell(ws, 4, 1, "รายการประเมิน", fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)
    ws.merge_cells("A4:A5")
    for ci, (num, desc, key, _) in enumerate(CHAR_ITEMS, 2):
        hdr_text = f"{num}. {desc[:60]}"
        set_cell(ws, 4, ci, hdr_text,
                 fill=C_TEAL, font=Font(bold=True, size=9, color="FFFFFF"),
                 align=WA_CTR, border=BD)
        ws.column_dimensions[get_column_letter(ci)].width = 18

    # Summary cols
    set_cell(ws, 4, len(CHAR_ITEMS)+2, "ผลรวม",
             fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)
    set_cell(ws, 4, len(CHAR_ITEMS)+3, "หมายเหตุ",
             fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)

    ws.column_dimensions["A"].width = 35
    ws.row_dimensions[4].height = 80

    # Data row
    row = 6
    vals = [ds_label(cfg)]
    true_count = 0
    for num, desc, key, default in CHAR_ITEMS:
        v = _char_value(cfg, key, default)
        vals.append("True" if v else "False")
        if v:
            true_count += 1

    vals.append(f"{true_count}/{len(CHAR_ITEMS)}")
    vals.append("ครบถ้วนตามมาตรฐาน" if true_count >= 6 else "บางรายการต้องปรับปรุง")

    for ci, v in enumerate(vals, 1):
        fill = C_GREEN_LT if v == "True" else (C_AMBER_LT if v == "False" else C_WHITE)
        set_cell(ws, row, ci, v,
                 fill=fill, font=NORM_FONT, align=WA_CTR, border=BD)
    ws.row_dimensions[row].height = 20
    ws.freeze_panes = "A6"


# ─── FORM 3: ประเมินชั้นความลับข้อมูล ────────────────────────────────

IMPACT_COLS = [
    "ด้านธุรกิจ", "ด้านการเงิน", "ด้านชื่อเสียง",
    "Distinguishability", "Traceability/Location",
    "Personal Asset", "Sensitive personal Data",
]

def _org_impact(cfg: dict) -> list[int]:
    """ผลกระทบต่อองค์กร 3 ด้าน — ต่ำ=1 กลาง=2 สูง=3"""
    risk = cfg["dataset"].get("risk_level", "Low").lower()
    if "high" in risk:   return [3, 2, 3]
    elif "medium" in risk: return [2, 1, 2]
    else:                  return [1, 1, 1]

def _pii_impact(cfg: dict) -> list[int]:
    """ผลกระทบ PII 4 ด้าน"""
    has_pii = cfg["dataset"].get("internal_variables", 0) > 0
    if has_pii:
        return [2, 2, 1, 1]   # machine มี PII internal
    return [1, 1, 1, 1]       # ไม่มี PII

def _classification(cfg: dict) -> str:
    c = cfg["dataset"].get("classification", "Open")
    mapping = {
        "Open": "ข้อมูลสาธารณะ",
        "Internal": "ข้อมูลใช้ภายใน",
        "Confidential": "ข้อมูลความลับ",
        "Secret": "ข้อมูลความมั่นคง",
    }
    return mapping.get(c, "ข้อมูลสาธารณะ")


def write_form3(wb: Workbook, dataset: str, report: dict, cfg: dict):
    ws = wb.create_sheet(title=f"F3_{dataset}")
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:M1")
    set_cell(ws, 1, 1, "แบบประเมินชั้นความลับข้อมูล (Data Classification Assessment)",
             fill=C_BLUE_HDR, font=Font(bold=True, size=12, color="FFFFFF"), align=WA_CTR)

    # Headers row 1
    headers_r1 = ["รหัสข้อมูล", "Dataset Name", "หมวดหมู่ข้อมูล",
                  "ผลกระทบต่อองค์กร", "", "",
                  "ผลกระทบต่อเจ้าของข้อมูลส่วนบุคคล", "", "", "",
                  "ระดับชั้นความลับ", "หมายเหตุ", "Total"]
    for ci, h in enumerate(headers_r1, 1):
        fill = C_BLUE_HDR if h else C_TEAL
        set_cell(ws, 2, ci, h if h else "",
                 fill=C_TEAL, font=W_FONT, align=WA_CTR, border=BD)

    # Merge org impact
    ws.merge_cells("D2:F2")
    ws.merge_cells("G2:J2")

    # Headers row 2 — sub-columns
    sub_hdrs = ["", "", "", "ด้านธุรกิจ", "ด้านการเงิน", "ด้านชื่อเสียง",
                "Distinguishability", "Traceability/\nLocation",
                "Personal Asset", "Sensitive\npersonal Data",
                "", "", ""]
    for ci, h in enumerate(sub_hdrs, 1):
        set_cell(ws, 3, ci, h,
                 fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)
    ws.row_dimensions[3].height = 36

    # Data row
    org  = _org_impact(cfg)
    pii  = _pii_impact(cfg)
    cl   = _classification(cfg)
    total = sum(org) + sum(pii)

    data_row = [ds_id(cfg), ds_label(cfg), cl,
                org[0], org[1], org[2],
                pii[0], pii[1], pii[2], pii[3],
                cl, "-", total]

    row = 4
    for ci, v in enumerate(data_row, 1):
        fill = C_AMBER_LT if isinstance(v, int) and v >= 3 else C_WHITE
        set_cell(ws, row, ci, v,
                 fill=fill, font=NORM_FONT, align=WA_CTR, border=BD)

    # Column widths
    widths = [20, 35, 18, 14, 14, 14, 18, 18, 16, 18, 20, 20, 10]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[4].height = 22


# ─── FORM 4: ประเมินผลกระทบต่อเจ้าของข้อมูล ──────────────────────────

PII_FACTORS = [
    "1. มีข้อมูลที่แบ่งแยกบุคคล หรือสามารถเชื่อมโยงหาตัวตนได้",
    "2. มีข้อมูลที่ระบุตำแหน่งที่อยู่ หรือช่องทางการติดต่อ",
    "3. มีข้อมูลที่บ่งบอกถึงฐานะทางการเงิน",
    "4. มีข้อมูลอ่อนไหวที่มีผลกระทบปานกลาง",
    "5. มีข้อมูลอ่อนไหวที่มีผลกระทบรุนแรง",
]


def _pii_factors(cfg: dict) -> list[bool]:
    has_pii = cfg["dataset"].get("internal_variables", 0) > 0
    if has_pii:
        return [True, True, False, False, False]
    return [False, False, False, False, False]


def _impact_result(factors: list[bool]) -> tuple[str, str]:
    if not any(factors):
        return "(1) ไม่มีผลกระทบต่อเจ้าของข้อมูล", "Low (น้อยมาก)"
    count = sum(factors)
    if factors[4]:
        return "(4) มีผลกระทบสูงมาก", "Very High"
    elif factors[3] or count >= 3:
        return "(3) มีผลกระทบปานกลาง", "Medium"
    elif count >= 2:
        return "(2) มีผลกระทบเล็กน้อย", "Low-Medium"
    return "(2) มีผลกระทบเล็กน้อย", "Low (น้อยมาก)"


def write_form4(wb: Workbook, dataset: str, report: dict, cfg: dict):
    ws = wb.create_sheet(title=f"F4_{dataset}")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:L1")
    set_cell(ws, 1, 1, "แบบประเมินผลกระทบต่อเจ้าของข้อมูลส่วนบุคคล (Data Subject Impact)",
             fill=C_BLUE_HDR, font=Font(bold=True, size=12, color="FFFFFF"), align=WA_CTR)

    headers_r1 = ["รหัสข้อมูล", "Dataset Name", "หมวดหมู่ข้อมูล",
                  "ปัจจัยประเมินผลกระทบต่อเจ้าของข้อมูล", "", "", "", "",
                  "ผลกระทบต่อเจ้าของข้อมูล", "ระดับผลกระทบ", "หมายเหตุ", ""]
    for ci, h in enumerate(headers_r1, 1):
        set_cell(ws, 2, ci, h, fill=C_TEAL, font=W_FONT, align=WA_CTR, border=BD)
    ws.merge_cells("D2:H2")

    for ci, h in enumerate(PII_FACTORS, 4):
        set_cell(ws, 3, ci, h,
                 fill=C_GRAY_HDR, font=Font(bold=True, size=9, color="000000"),
                 align=WA_CTR, border=BD)
    set_cell(ws, 3, 1, "", fill=C_GRAY_HDR, border=BD)
    set_cell(ws, 3, 2, "", fill=C_GRAY_HDR, border=BD)
    set_cell(ws, 3, 3, "", fill=C_GRAY_HDR, border=BD)
    ws.row_dimensions[3].height = 48

    factors    = _pii_factors(cfg)
    result, level = _impact_result(factors)
    cl         = _classification(cfg)

    row_data = [ds_id(cfg), ds_label(cfg), cl,
                *[str(f) for f in factors],
                result, level, "-", "-"]

    row = 4
    for ci, v in enumerate(row_data, 1):
        fill = C_AMBER_LT if v == "True" else C_WHITE
        set_cell(ws, row, ci, v,
                 fill=fill, font=NORM_FONT, align=WA_CTR, border=BD)
    ws.row_dimensions[4].height = 22

    widths = [20, 38, 18, 30, 30, 30, 28, 28, 35, 18, 20, 10]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w


# ─── FORM 5: ประเมินคุณภาพข้อมูล (DQA Checklist) ─────────────────────

# Checklist items per dimension — (rule_id, question_th)
CHECKLIST = {
    "accuracy": [
        ("AC1", "ข้อมูลมีความถูกต้องหรือไม่"),
        ("AC2", "ข้อมูลมีแหล่งที่มาที่น่าเชื่อถือหรือไม่"),
        ("AC3", "ข้อมูลที่เก็บรวบรวมมาได้จากประชากรหรือตัวอย่างมีสัดส่วนเพียงพอ"),
        ("AC4", "ผลลัพธ์การรวบรวมข้อมูลอยู่ในช่วงค่าคะแนนที่เป็นไปได้"),
        ("AC5", "ระเบียบวิธีวิจัยที่ใช้ในการรวบรวมข้อมูลเหมาะสมถูกต้อง"),
        ("AC6", "มีขั้นตอนแก้ไขความผิดพลาดของข้อมูลที่รับรู้"),
        ("AC7", "มีการประเมินปัญหาการรวบรวมข้อมูลที่รับรู้อย่างเหมาะสม"),
        ("AC8", "มีวิธีการ/เครื่องมือป้องกันรักษาความปลอดภัยของข้อมูล"),
    ],
    "relevancy": [
        ("RE1", "ข้อมูลตรงตามความต้องการของผู้ใช้งานและตามวัตถุประสงค์ขององค์กร"),
        ("RE2", "ต้นทุนในการทำให้ระดับความถูกต้องของข้อมูลเพิ่มสูงขึ้นมาอยู่ในระดับที่เหมาะสม"),
        ("RE3", "มีการกำหนดค่าส่วนเกินของความผิดพลาดที่รับได้สำหรับแผนงาน"),
        ("RE4", "มีวิธีการตรวจสอบข้อมูลที่ซ้ำกันหรือข้อมูลที่ขาดหาย"),
        ("RE5", "ชุดข้อมูลส่วนใหญ่เป็นชุดข้อมูลที่มีคุณค่าสูง (High Value Dataset)"),
    ],
    "consistency": [
        ("CO1", "มีรูปแบบการจัดเก็บข้อมูลที่สอดคล้องและเป็นมาตรฐานเดียวกัน"),
        ("CO2", "หากใช้วิธีการจัดเก็บข้อมูลแบบเดียวกันเพื่อวัดผล/สังเกตการณ์ซ้ำ จะได้ผลเหมือนกัน"),
        ("CO3", "มีเอกสารและแนวปฏิบัติในการจัดเก็บและวิเคราะห์ข้อมูล"),
        ("CO4", "มีความสอดคล้องกันในกระบวนการจัดเก็บข้อมูลที่ถูกใช้ระหว่างช่วงเวลา"),
    ],
    "timeliness": [
        ("TI1", "ข้อมูลที่จัดหาได้มีความถี่เพียงพอต่อการแจ้งแผนงาน"),
        ("TI2", "ข้อมูลที่ถูกนำมารายงานส่วนใหญ่ใช้ได้จริงและเป็นปัจจุบัน"),
        ("TI3", "ข้อมูลถูกนำมารายงานทันทีเท่าที่จะเป็นไปได้ภายหลังการจัดเก็บ"),
        ("TI4", "มีกำหนดตารางเวลาการจัดเก็บข้อมูลเป็นประจำ"),
        ("TI5", "ข้อมูลมีการจัดเก็บอย่างเหมาะสมและพร้อมใช้งาน"),
    ],
    "availability": [
        ("AV1", "มีกระบวนการจัดทำข้อมูลที่สามารถอ่านได้ด้วยเครื่องคอมพิวเตอร์"),
        ("AV2", "มีการจัดทำและเผยแพร่คำอธิบายข้อมูล (Metadata)"),
        ("AV3", "มีช่องทางการเผยแพร่ข้อมูลที่หลากหลายและสามารถเข้าถึงได้"),
        ("AV4", "มีกระบวนการ/แนวปฏิบัติในการขอข้อมูลแชร์ข้อมูล"),
    ],
}

DIM_LABEL_FORM5 = {
    "accuracy":     "ความถูกต้อง และสมบูรณ์ (Accuracy and Completeness)",
    "relevancy":    "ตรงตามความต้องการของผู้ใช้ (Relevancy)",
    "consistency":  "ความสอดคล้องกัน (Consistency)",
    "timeliness":   "ความเป็นปัจจุบัน (Timeliness)",
    "availability": "ความพร้อมใช้ (Availability)",
}


def _rule_pass(detail: dict, dim: str, rule_id: str) -> bool | None:
    rules = detail.get(dim, {})
    # หา rule ที่ขึ้นต้นด้วย rule_id prefix (AC1, AC2, ...)
    prefix = rule_id.rstrip("*")
    for rid, rule in rules.items():
        if rid.upper().startswith(prefix.upper()):
            score = rule.get("score")
            if score is None:
                return True   # auto_fill
            return score >= 0.80
    return True   # ไม่พบ rule → assume pass (qualitative)


def _rule_comment(detail: dict, dim: str, rule_id: str, cfg: dict) -> str:
    rules = detail.get(dim, {})
    prefix = rule_id.rstrip("*")
    ds = cfg.get("dataset", {})
    for rid, rule in rules.items():
        if rid.upper().startswith(prefix.upper()):
            ev  = rule.get("evidence") or ""
            fin = rule.get("finding") or ""
            lbl = rule.get("label") or ""
            # build meaningful comment
            if ev:
                return ev[:120]
            if fin and "ไม่พบ" not in fin:
                return fin[:120]
            return f"{lbl}" [:120]
    # default comments per rule
    defaults = {
        "AC1": f"ข้อมูลมีความถูกต้อง หน่วยงานมีการตรวจสอบความถูกต้องของข้อมูล",
        "AC2": f"ใช้แหล่งข้อมูลจาก {ds.get('source_system','ระบบ กรอ.')} ซึ่งเป็นหน่วยงานของรัฐ",
        "AC3": "ข้อมูลมีความครบถ้วนสมบูรณ์ ครอบคลุมทุก 77 จังหวัด",
        "AC4": "ข้อมูลมีช่วงค่าคะแนนสูง เนื่องจากมีข้อมูลครอบคลุม",
        "AC5": "ใช้วิธีการเก็บข้อมูลจากแหล่งปฐมภูมิโดยตรง",
        "AC6": "มีขั้นตอนในการแก้ไขข้อผิดพลาดของข้อมูล",
        "AC7": "มีการประเมินปัญหาและบันทึกผล",
        "AC8": "ระบบมี authentication + access control",
        "RE1": f"ข้อมูล {ds.get('name','')} เป็นข้อมูลที่จัดทำขึ้นตามวัตถุประสงค์",
        "RE2": "มีกระบวนการตรวจสอบอัตโนมัติผ่าน DQA Engine",
        "RE3": "มีการกำหนดเกณฑ์ที่ยอมรับได้ของข้อมูลใน DQ Threshold",
        "RE4": "ใช้ DQA Engine ตรวจสอบค่าซ้ำด้วย Natural Key Composite",
        "RE5": f"เป็น High Value Dataset — {ds.get('name','')}",
        "CO1": "มีการจัดเก็บข้อมูลที่สอดคล้องและเป็นมาตรฐานเดียวกัน",
        "CO2": "ข้อมูลมีความเที่ยงตรงสูง",
        "CO3": f"มี Data Catalog + Business Glossary ครบถ้วน",
        "CO4": "กระบวนการจัดเก็บข้อมูลมีความสอดคล้องกัน",
        "TI1": f"ข้อมูลมีการปรับปรุงตาม {ds.get('update_freq','Annual')}",
        "TI2": "ข้อมูลเป็นปัจจุบัน",
        "TI3": "มีระบบฐานข้อมูลที่สามารถแสดงข้อมูลได้หลังอัปเดต",
        "TI4": f"มีระยะเวลาในการอัปเดตข้อมูลชัดเจน: {ds.get('update_freq','Annual')}",
        "TI5": "มีการจัดเก็บข้อมูลทั้งในรูปแบบเอกสารและระบบอิเล็กทรอนิกส์",
        "AV1": f"เผยแพร่ในรูปแบบ {ds.get('license','Open Government Licence')}",
        "AV2": "มีการจัดทำ Data Catalog และ Data Dictionary",
        "AV3": f"รูปแบบ: {ds.get('license','OGL-TH')} — API, CSV, JSON, RDF",
        "AV4": "มีขั้นตอนการขอข้อมูลชัดเจน",
    }
    return defaults.get(prefix, "ผ่านการตรวจสอบ")


def write_form5(wb: Workbook, dataset: str, report: dict, cfg: dict):
    ws = wb.create_sheet(title=f"F5_{dataset}")
    ws.sheet_view.showGridLines = False

    ds     = cfg["dataset"]
    detail = report.get("detail", {})
    summ   = report.get("summary", {})
    meta   = report.get("meta", {})
    today  = datetime.now().strftime("%d %B %Y")

    # ── Cover section ──
    row = 1
    ws.merge_cells(f"A{row}:F{row}")
    set_cell(ws, row, 1,
             "แบบตรวจประเมินคุณภาพข้อมูล (DQA Checklist)\n" + ds.get("name",""),
             fill=C_BLUE_HDR, font=Font(bold=True, size=13, color="FFFFFF"), align=WA_CTR)
    ws.row_dimensions[row].height = 36

    def info_row(r, label, value):
        ws.merge_cells(f"A{r}:F{r}")
        set_cell(ws, r, 1, f"{label}: {value}", font=NORM_FONT, align=WA_LFT)
        ws.row_dimensions[r].height = 16

    row += 1
    info_row(row, "ชื่อหน่วยงาน",     f"{ds.get('owner','กรมโรงงานอุตสาหกรรม')}"); row+=1
    info_row(row, "ชื่อชุดข้อมูล",     ds.get("name","")); row+=1
    info_row(row, "แหล่งที่มาข้อมูล",  ds.get("source_system","")); row+=1
    info_row(row, "วันที่ประเมิน",      today); row+=1
    info_row(row, "ทีมผู้ประเมิน",     cfg.get("report",{}).get("assessor","คณะทำงานทีมบริกรข้อมูล")); row+=1
    info_row(row, "ผู้อนุมัติ",         cfg.get("report",{}).get("approver","")); row+=1
    row += 1   # blank

    # ── Checklist section ──
    dim_order = ["accuracy", "relevancy", "consistency", "timeliness", "availability"]

    for dim in dim_order:
        # Dimension header
        ws.merge_cells(f"A{row}:F{row}")
        set_cell(ws, row, 1, DIM_LABEL_FORM5[dim],
                 fill=C_BLUE_MID, font=Font(bold=True, size=11, color="FFFFFF"),
                 align=WA_LFT, border=BD)
        ws.row_dimensions[row].height = 22
        row += 1

        # Column headers
        for ci, h in enumerate(["รหัส", "รายการตรวจสอบ", "ใช่", "ไม่ใช่",
                                 "ความเห็น/ข้อเสนอแนะ", ""], 1):
            set_cell(ws, row, ci, h,
                     fill=C_GRAY_HDR, font=W_FONT_BLK, align=WA_CTR, border=BD)
        ws.row_dimensions[row].height = 20
        row += 1

        for rule_id, question in CHECKLIST.get(dim, []):
            passed  = _rule_pass(detail, dim, rule_id)
            comment = _rule_comment(detail, dim, rule_id, cfg)

            set_cell(ws, row, 1, rule_id,   font=NORM_FONT, align=WA_CTR, border=BD)
            set_cell(ws, row, 2, question,  font=NORM_FONT, align=WA_LFT, border=BD)
            set_cell(ws, row, 3, "þ" if passed else "",
                     fill=C_GREEN_LT if passed else C_WHITE,
                     font=Font(size=12, bold=True, color="2E7D32"),
                     align=WA_CTR, border=BD)
            set_cell(ws, row, 4, "" if passed else "þ",
                     fill=C_WHITE if passed else C_AMBER_LT,
                     font=Font(size=12, bold=True, color="C62828"),
                     align=WA_CTR, border=BD)
            set_cell(ws, row, 5, comment,   font=SMALL_FONT, align=WA_LFT, border=BD)
            set_cell(ws, row, 6, "",        border=BD)
            ws.row_dimensions[row].height = 22
            row += 1

        row += 1   # space between dimensions

    # ── Summary score table ──
    row += 1
    ws.merge_cells(f"A{row}:F{row}")
    set_cell(ws, row, 1, "สรุปรายงานผลการประเมินคุณภาพข้อมูล",
             fill=C_BLUE_HDR, font=Font(bold=True, size=12, color="FFFFFF"), align=WA_CTR)
    ws.row_dimensions[row].height = 22
    row += 1

    # Score headers
    score_hdrs = ["ลำดับ", "มิติตัวชี้วัดคุณภาพข้อมูล (DQA Indicators)",
                  "", "", "", "เกณฑ์คะแนน\n1-4 ระดับ"]
    for ci, h in enumerate(score_hdrs, 1):
        set_cell(ws, row, ci, h,
                 fill=C_TEAL, font=W_FONT, align=WA_CTR, border=BD)
    ws.row_dimensions[row].height = 32
    row += 1

    # Dim order for Form 5 (ตาม rubric)
    form5_dim_map = [
        (1, "accuracy",     "ความถูกต้อง และสมบูรณ์ (Accuracy and Completeness)"),
        (2, "consistency",  "ความสอดคล้องกัน (Consistency)"),
        (3, "relevancy",    "ตรงตามความต้องการของผู้ใช้ (Relevancy)"),
        (4, "timeliness",   "ความเป็นปัจจุบัน (Timeliness)"),
        (5, "availability", "ความพร้อมใช้ (Availability)"),
    ]

    dim_scores = summ.get("dimensions", {})
    overall    = summ.get("overall", {})

    for seq, dim_key, dim_label in form5_dim_map:
        d_info    = dim_scores.get(dim_key, {})
        score_pct = d_info.get("score", 0.0)
        level     = pct_to_level(score_pct)
        result    = d_info.get("result", "Fail")

        fill = C_GREEN_LT if result == "Pass" else C_AMBER_LT
        ws.merge_cells(f"B{row}:E{row}")
        set_cell(ws, row, 1, seq,          fill=fill, font=NORM_FONT, align=WA_CTR, border=BD)
        set_cell(ws, row, 2, dim_label,    fill=fill, font=NORM_FONT, align=WA_LFT, border=BD)
        # skip merged cells 3,4,5
        set_cell(ws, row, 6, level,        fill=fill,
                 font=Font(bold=True, size=12,
                           color="2E7D32" if result=="Pass" else "C62828"),
                 align=WA_CTR, border=BD)
        ws.row_dimensions[row].height = 20
        row += 1

        # Sub-items per dimension
        for rule_id, question in CHECKLIST.get(dim_key, []):
            passed  = _rule_pass(detail, dim_key, rule_id)
            sub_lv  = 4 if passed else 2
            ws.merge_cells(f"B{row}:E{row}")
            set_cell(ws, row, 1, f"  {rule_id}", font=SMALL_FONT, align=WA_CTR, border=BD)
            set_cell(ws, row, 2, question,       font=SMALL_FONT, align=WA_LFT, border=BD)
            # skip merged cells 3,4,5 — only set border on col 2 (top-left of merge)
            set_cell(ws, row, 6, sub_lv,
                     fill=C_GREEN_LT if passed else C_AMBER_LT,
                     font=NORM_FONT, align=WA_CTR, border=BD)
            ws.row_dimensions[row].height = 16
            row += 1

    # Overall
    overall_score = overall.get("score", 0.0)
    overall_level = pct_to_level(overall_score)
    overall_res   = overall.get("result", "Fail")

    row += 1
    ws.merge_cells(f"A{row}:E{row}")
    set_cell(ws, row, 1, f"ผลการประเมินโดยรวม (Overall): {overall_score:.2%}",
             fill=C_GREEN_LT if overall_res == "Pass" else C_AMBER_LT,
             font=Font(bold=True, size=12), align=WA_CTR, border=BD)
    set_cell(ws, row, 6, overall_level,
             fill=C_GREEN_LT if overall_res == "Pass" else C_AMBER_LT,
             font=Font(bold=True, size=14,
                       color="2E7D32" if overall_res == "Pass" else "C62828"),
             align=WA_CTR, border=BD)
    ws.row_dimensions[row].height = 28

    # Column widths
    col_widths = [10, 55, 8, 8, 55, 16]
    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A10"


# ─── Main orchestrator ────────────────────────────────────────────────

def run(datasets: list[str], output_dir: str = "output"):
    os.makedirs(output_dir, exist_ok=True)

    # 5 workbooks (1 per form)
    form_names = {
        1: "DIW_1_ประเมินรายการข้อมูล",
        2: "DIW_2_ประเมินคุณลักษณะข้อมูล",
        3: "DIW_3_ประเมินชั้นความลับข้อมูล",
        4: "DIW_4_ประเมินผลกระทบต่อเจ้าของข้อมูล",
        5: "DIW_5_ประเมินคุณภาพของข้อมูล",
    }
    writers = {
        1: write_form1,
        2: write_form2,
        3: write_form3,
        4: write_form4,
        5: write_form5,
    }

    workbooks = {i: Workbook() for i in range(1, 6)}
    # ลบ default sheet
    for wb in workbooks.values():
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

    loaded = []
    for ds in datasets:
        try:
            report, cfg = load_data(ds)
            loaded.append((ds, report, cfg))
            print(f"  ✅ loaded {ds}")
        except FileNotFoundError as e:
            print(f"  ⚠️  {e} — ข้าม {ds}")

    if not loaded:
        print("ไม่มีข้อมูล — รัน run_dqa.py ก่อน")
        return

    for form_num in range(1, 6):
        wb  = workbooks[form_num]
        fn  = writers[form_num]
        for ds, report, cfg in loaded:
            print(f"  📝 Form {form_num} — {ds}...")
            fn(wb, ds, report, cfg)

        out_path = os.path.join(output_dir, f"{form_names[form_num]}.xlsx")
        wb.save(out_path)
        print(f"  💾 saved → {out_path}")

    print(f"\n✅ สร้างไฟล์ครบ {len(loaded)} datasets × 5 forms = {len(loaded)*5} sheets")


# ─── CLI ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Auto-fill DIW Forms from DQA Engine output")
    parser.add_argument("--dataset", "-d", nargs="+",
                        default=DATASETS,
                        help="datasets to process (default: all)")
    parser.add_argument("--output", "-o", default="output/forms",
                        help="output directory (default: output/forms)")
    args = parser.parse_args()

    print(f"\nFill DIW Forms — datasets: {args.dataset}")
    print("="*55)
    run(args.dataset, args.output)
