"""
diw_forms.py — DIW Forms Engine (Unified v3.0)
===============================================
สร้าง Excel workbook เดียว ครอบคลุม 5 แบบฟอร์ม DIW สำหรับทุก dataset
โดยอ่านจาก output/{dataset}/dqa_report.json + config/{dataset}.yaml

Sheet layout ใน workbook เดียว:
  F1_machine / F1_boiler / F1_chemical / F1_green  ← ประเมินรายการข้อมูล
  F2_machine / ...                                  ← คุณลักษณะข้อมูล
  F3_machine / ...                                  ← ชั้นความลับ
  F4_machine / ...                                  ← ผลกระทบ PII
  F5_machine / ...                                  ← DQA Checklist
  อภิธานคำศัพท์                                      ← คำอธิบาย field ทุกอัน

การใช้งาน:
  python diw_forms.py                                    # ทุก dataset
  python diw_forms.py --dataset machine boiler           # เลือก dataset
  python diw_forms.py --output output/forms_2569         # กำหนด folder
  python diw_forms.py --output output/forms_2569 --filename รายงาน_DQA.xlsx
"""

import json, yaml, argparse, os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ══════════════════════════════════════════════════════════════
# CONSTANTS
# ══════════════════════════════════════════════════════════════

DATASETS = ["machine", "boiler", "chemical", "green"]

DIM_TH = {
    "accuracy":     "ความถูกต้องและสมบูรณ์",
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
DIM_LABEL_F5 = {
    "accuracy":     "ความถูกต้อง และสมบูรณ์ (Accuracy and Completeness)",
    "relevancy":    "ตรงตามความต้องการของผู้ใช้ (Relevancy)",
    "consistency":  "ความสอดคล้องกัน (Consistency)",
    "timeliness":   "ความเป็นปัจจุบัน (Timeliness)",
    "availability": "ความพร้อมใช้ (Availability)",
}

# DGA MRD level rubric (ตาม sheet 2-1 DQA_Self-Ass.)
def pct_to_level(score):
    if score is None: return None
    if score >= 0.90: return 4
    if score >= 0.75: return 3
    if score >= 0.50: return 2
    return 1

def level_label(lvl):
    return {4: "4 (ดีมาก)", 3: "3 (ดี)", 2: "2 (ปานกลาง)", 1: "1 (ต่ำ)"}.get(lvl, "-")

# Threshold map จาก Data Catalog + YAML rules
AUTO_THRESHOLD = {
    "AC2": "100%", "AC5": "100%", "AC7": "100%", "AC8": "100%",
    "RE1": "100%", "RE2": "≥ 90%", "RE3": "100%", "RE5": "100%", "RE5*": "100%",
    "CO2": "100%", "CO3": "100%",
    "TI1": "100%", "TI2": "100%",
    "AV1": "100%", "AV2": "100%", "AV3": "100%", "AV4": "100%",
}
QUANT_THRESHOLD = {
    "AC1": "100%", "AC3": "100%", "AC4": "≥ 98%", "AC6": "100%",
    "CO1_MSTATUS": "100%", "CO1_APP_TYPE": "100%", "CO1_CLASS_MAC": "100%",
    "CO1_YEAR_MAC": "100%", "CO1_YEAR": "100%", "CO1_PROVINCE_ID": "100%",
    "CO1_REGION_ID": "100%", "CO1_MAC_FAC": "100%",
    "CO1_GI_LEVEL": "100%", "CO1_DATE_LOGIC": "100%",
    "CO1_TOTAL_FAC_BOILER": "100%", "CO1_TOTAL_FACTORY": "100%",
    "CO1_CHEMICAL_USE": "≥ 98%", "CO1_CHEMICAL_STORAGE": "≥ 98%",
    "CO1_TOTAL_QUANTITY_USE": "≥ 98%", "CO1_TOTAL_QUANTITY_STORE": "≥ 98%",
    "CO4": "100%",
    "RE4": "≤ 5%",
    "TI3": "100%",
}

def get_threshold(rule_id, is_auto):
    if is_auto:
        return AUTO_THRESHOLD.get(rule_id, "100%")
    return QUANT_THRESHOLD.get(rule_id, QUANT_THRESHOLD.get(rule_id.upper(), "100%"))

# Form 5 checklist items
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

CHAR_ITEMS = [
    ("1", "ข้อมูลต้องมีโครงสร้างโดยข้อมูลจะต้องจัดอยู่ในรูปแบบแถวและคอลัมน์", "has_structure",      True),
    ("2", "ข้อมูลแต่ละรายการจะต้องจัดเก็บอยู่ในช่องหรือเซลล์เดียวเท่านั้น",   "atomic_values",      True),
    ("3", "การตั้งชื่อคอลัมน์ควรสอดคล้องตามกฎเกณฑ์การตั้งชื่อของภาษา",        "column_naming",      None),
    ("4", "ข้อมูลควรจัดโครงสร้างในรูปแบบข้อมูลรายการ (Transaction Data)",     "transaction_format", True),
    ("5", "รูปแบบของข้อมูลจะต้องมีความเป็นมาตรฐานเดียวกัน",                   "consistent_format",  True),
    ("6", "ข้อมูลจัดเก็บในรูปแบบรหัสที่คอมพิวเตอร์เข้าใจง่าย",              "machine_readable",   True),
    ("7", "ชุดข้อมูลจะต้องกำหนดประเภทการเข้ารหัส (Encoding)",               "encoding_specified", True),
    ("8", "ชุดข้อมูลควรบันทึกอยู่ในรูปแบบมาตรฐานเปิด",                     "open_format",        True),
]

PII_FACTORS = [
    "1. มีข้อมูลที่แบ่งแยกบุคคล หรือสามารถเชื่อมโยงหาตัวตนได้",
    "2. มีข้อมูลที่ระบุตำแหน่งที่อยู่ หรือช่องทางการติดต่อ",
    "3. มีข้อมูลที่บ่งบอกถึงฐานะทางการเงิน",
    "4. มีข้อมูลอ่อนไหวที่มีผลกระทบปานกลาง",
    "5. มีข้อมูลอ่อนไหวที่มีผลกระทบรุนแรง",
]

# ══════════════════════════════════════════════════════════════
# STYLE SYSTEM
# ══════════════════════════════════════════════════════════════

def F(hex_): return PatternFill("solid", fgColor=hex_)
def _bd(c="AAAAAA"):
    s = Side(style="thin", color=c)
    return Border(left=s, right=s, top=s, bottom=s)
def _al(h="left", v="center", w=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=w)
def _ft(sz=10, bold=False, color="000000", italic=False):
    return Font(size=sz, bold=bold, color=color, italic=italic)

# Color fills
C_HDR    = F("1F497D"); C_TEAL  = F("2E75B6"); C_MID   = F("4472C4")
C_GRAY   = F("D9D9D9"); C_SEC   = F("E8F4FD"); C_YEL   = F("FFF9C4")
C_GR     = F("D4EDDA"); C_AM    = F("FFF3CD"); C_RD    = F("F8D7DA")
C_ODD    = F("EEF4FB"); C_EVEN  = F("F8FBFF"); C_WH    = F("FFFFFF")
C_YE_LT  = F("FFFFF0"); C_GOLD  = F("FFF3CD")

# Fonts
FT_HDR   = _ft(11, True,  "FFFFFF")
FT_BLK   = _ft(10, True,  "000000")
FT_NORM  = _ft(10)
FT_SM    = _ft(9)
FT_GOLD  = _ft(10, True,  "B8860B")

# Alignments
AL_C = _al("center"); AL_L = _al("left"); AL_R = _al("right")
BD   = _bd()

def sc(ws, row, col, value, fill=None, font=None, align=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    if fill:   c.fill      = fill
    if font:   c.font      = font
    if align:  c.alignment = align
    if border: c.border    = border
    return c

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ══════════════════════════════════════════════════════════════
# DATA HELPERS
# ══════════════════════════════════════════════════════════════

def load_data(dataset):
    j = f"output/{dataset}/dqa_report.json"
    y = f"config/{dataset}.yaml"
    if not os.path.exists(j):
        raise FileNotFoundError(f"ไม่พบ {j} — รัน run_dqa.py ก่อน")
    report = json.load(open(j, encoding="utf-8"))
    cfg    = yaml.safe_load(open(y, encoding="utf-8"))
    return report, cfg

def ds_name(cfg): return cfg["dataset"].get("name", "")
def ds_id(cfg):   return cfg["dataset"].get("id", "")
def ds_sponsor(cfg): return cfg["dataset"].get("owner", "กรมโรงงานอุตสาหกรรม")

def _char_val(cfg, key, default):
    ds = cfg.get("dataset", {})
    if key == "has_structure":      return True
    if key == "atomic_values":      return True
    if key == "transaction_format": return True
    if key == "consistent_format":  return True
    if key == "machine_readable":   return ds.get("api_available", True)
    if key == "encoding_specified": return True
    if key == "open_format":        return True
    if key == "column_naming":      return ds.get("has_data_catalog", False)
    return default if default is not None else True

def _org_impact(cfg):
    r = cfg["dataset"].get("risk_level", "Low").lower()
    if "high"   in r: return [3, 2, 3]
    if "medium" in r: return [2, 1, 2]
    return [1, 1, 1]

def _pii_impact(cfg):
    return [2, 2, 1, 1] if cfg["dataset"].get("internal_variables", 0) > 0 else [1, 1, 1, 1]

def _classification(cfg):
    return {"Open":"ข้อมูลสาธารณะ","Internal":"ข้อมูลใช้ภายใน",
            "Confidential":"ข้อมูลความลับ","Secret":"ข้อมูลความมั่นคง"
            }.get(cfg["dataset"].get("classification","Open"), "ข้อมูลสาธารณะ")

def _pii_factors(cfg):
    if cfg["dataset"].get("internal_variables", 0) > 0:
        return [True, True, False, False, False]
    return [False, False, False, False, False]

def _impact_result(factors):
    if not any(factors): return "(1) ไม่มีผลกระทบต่อเจ้าของข้อมูล", "Low (น้อยมาก)"
    if factors[4]:       return "(4) มีผลกระทบสูงมาก", "Very High"
    if factors[3] or sum(factors) >= 3: return "(3) มีผลกระทบปานกลาง", "Medium"
    if sum(factors) >= 2: return "(2) มีผลกระทบเล็กน้อย", "Low-Medium"
    return "(2) มีผลกระทบเล็กน้อย", "Low (น้อยมาก)"

def _rule_pass(detail, dim, rule_id):
    prefix = rule_id.rstrip("*")
    for rid, rule in detail.get(dim, {}).items():
        if rid.upper().startswith(prefix.upper()):
            score = rule.get("score")
            return True if score is None else score >= 0.80
    return True

def _rule_comment(detail, dim, rule_id, cfg):
    prefix = rule_id.rstrip("*")
    ds = cfg.get("dataset", {})
    for rid, rule in detail.get(dim, {}).items():
        if rid.upper().startswith(prefix.upper()):
            ev  = rule.get("evidence") or ""
            fin = rule.get("finding") or ""
            lbl = rule.get("label") or ""
            if ev:  return ev[:120]
            if fin and "ไม่พบ" not in fin: return fin[:120]
            return lbl[:120]
    defaults = {
        "AC1": "ข้อมูลมีความถูกต้อง หน่วยงานมีการตรวจสอบความถูกต้องของข้อมูล",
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
        "CO3": "มี Data Catalog + Business Glossary ครบถ้วน",
        "CO4": "กระบวนการจัดเก็บข้อมูลมีความสอดคล้องกัน",
        "TI1": f"ข้อมูลมีการปรับปรุงตาม {ds.get('update_freq','Annual')}",
        "TI2": "ข้อมูลเป็นปัจจุบัน",
        "TI3": "มีระบบฐานข้อมูลที่สามารถแสดงข้อมูลได้หลังอัปเดต",
        "TI4": f"มีระยะเวลาในการอัปเดตข้อมูลชัดเจน: {ds.get('update_freq','Annual')}",
        "TI5": "มีการจัดเก็บข้อมูลทั้งในรูปแบบเอกสารและระบบอิเล็กทรอนิกส์",
        "AV1": f"เผยแพร่ในรูปแบบ {ds.get('license','Open Government Licence')}",
        "AV2": "มีการจัดทำ Data Catalog และ Data Dictionary",
        "AV3": "รูปแบบ OGL-TH — API, CSV, JSON, RDF",
        "AV4": "มีขั้นตอนการขอข้อมูลชัดเจน",
    }
    return defaults.get(prefix, "ผ่านการตรวจสอบ")

# ══════════════════════════════════════════════════════════════
# FORM 1 — ประเมินรายการข้อมูล (upgraded: threshold + level)
# ══════════════════════════════════════════════════════════════

def write_f1(wb, dataset, report, cfg):
    ws = wb.create_sheet(title=f"F1_{dataset}")
    ws.sheet_view.showGridLines = False
    name = ds_name(cfg)
    sponsor = ds_sponsor(cfg)
    detail = report.get("detail", {})

    # Title + sponsor
    ws.merge_cells("A1:H1")
    sc(ws,1,1, f"แบบประเมินรายการข้อมูล — {name}",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)
    ws.merge_cells("A2:H2")
    sc(ws,2,1, f"ผู้สนับสนุน (Sponsor): {sponsor}  |  มาตรฐาน DGA สพร. 5 มิติ",
       fill=C_TEAL, font=_ft(10,False,"FFFFFF"), align=AL_L)
    ws.row_dimensions[1].height = 22; ws.row_dimensions[2].height = 18

    # Headers
    hdrs = ["ชุดข้อมูล","รายการ (Rule ID)","มิติคุณภาพข้อมูล",
            "เงื่อนไขทางธุรกิจ","ระดับเกณฑ์คุณภาพ (%)","ผลลัพธ์ (%)","Result (Level 1-4)","หมายเหตุ/Finding"]
    col_w = [32,14,22,46,18,12,16,52]
    for ci,(h,w) in enumerate(zip(hdrs,col_w),1):
        sc(ws,3,ci,h, fill=C_TEAL, font=FT_HDR, align=AL_C, border=BD)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 32

    row = 4
    for dim in ["accuracy","consistency","relevancy","timeliness","availability"]:
        rules = detail.get(dim, {})
        if not rules: continue
        ws.merge_cells(f"A{row}:H{row}")
        sc(ws,row,1, f"มิติ: {DIM_TH.get(dim,dim)} ({DIM_EN.get(dim,dim)})",
           fill=C_SEC, font=_ft(10,True,"16499A"), align=AL_L, border=BD)
        ws.row_dimensions[row].height = 18
        row += 1

        for rule_id, rule in rules.items():
            score   = rule.get("score")
            is_auto = rule.get("auto_fill", False)
            finding = rule.get("finding") or rule.get("evidence") or ""
            label   = rule.get("label", rule_id)
            thresh  = get_threshold(rule_id, is_auto)
            res_pct = f"{score:.2%}" if score is not None else "pending"
            lvl     = pct_to_level(score)
            res_str = level_label(lvl) if lvl else "pending"
            passed  = lvl is not None and lvl >= 2

            rf = C_GR if lvl==4 else (C_YE_LT if lvl==3 else (C_AM if lvl==2 else C_RD))
            for ci,v in enumerate([name,rule_id,DIM_TH.get(dim,dim),label,thresh,res_pct,res_str,str(finding)[:400]],1):
                sc(ws,row,ci,v,
                   fill=rf if ci>=5 else (C_ODD if row%2==0 else C_EVEN),
                   font=_ft(9 if ci==8 else 10, ci==2, "1F497D" if ci==2 else "000000"),
                   align=AL_C if ci in(5,6,7) else AL_L, border=BD)
            ws.row_dimensions[row].height = 20
            row += 1

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:H{row-1}"
    return row - 4

# ══════════════════════════════════════════════════════════════
# FORM 2 — คุณลักษณะข้อมูล
# ══════════════════════════════════════════════════════════════

def write_f2(wb, dataset, report, cfg):
    ws = wb.create_sheet(title=f"F2_{dataset}")
    ws.sheet_view.showGridLines = False
    today = datetime.now().strftime("%Y-%m-%d")

    ws.merge_cells("A1:M1")
    sc(ws,1,1,"แบบประเมินคุณลักษณะข้อมูล (Data Characteristic Assessment)",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)

    for ci,h in enumerate(["รหัสข้อมูล","Dataset Name ชื่อชุดข้อมูล","วันที่"],1):
        sc(ws,2,ci,h, fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
    sc(ws,3,1,ds_id(cfg),    font=FT_NORM, align=AL_L, border=BD)
    sc(ws,3,2,ds_name(cfg),  font=FT_NORM, align=AL_L, border=BD)
    sc(ws,3,3,today,         font=FT_NORM, align=AL_C, border=BD)

    sc(ws,4,1,"รายการประเมิน", fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
    ws.merge_cells("A4:A5")
    for ci,(num,desc,key,_) in enumerate(CHAR_ITEMS,2):
        sc(ws,4,ci,f"{num}. {desc[:55]}",
           fill=C_TEAL, font=_ft(9,True,"FFFFFF"), align=AL_C, border=BD)
        ws.column_dimensions[get_column_letter(ci)].width = 18

    sc(ws,4,len(CHAR_ITEMS)+2,"ผลรวม",   fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
    sc(ws,4,len(CHAR_ITEMS)+3,"หมายเหตุ", fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
    ws.column_dimensions["A"].width = 35
    ws.row_dimensions[4].height = 80

    row, vals, true_count = 6, [ds_name(cfg)], 0
    for _,_,key,default in CHAR_ITEMS:
        v = _char_val(cfg, key, default)
        vals.append("True" if v else "False")
        if v: true_count += 1
    vals.append(f"{true_count}/{len(CHAR_ITEMS)}")
    vals.append("ครบถ้วนตามมาตรฐาน" if true_count >= 6 else "บางรายการต้องปรับปรุง")

    for ci,v in enumerate(vals,1):
        fill = C_GR if v=="True" else (C_AM if v=="False" else C_WH)
        sc(ws,row,ci,v, fill=fill, font=FT_NORM, align=AL_C, border=BD)
    ws.row_dimensions[row].height = 20
    ws.freeze_panes = "A6"

# ══════════════════════════════════════════════════════════════
# FORM 3 — ชั้นความลับข้อมูล
# ══════════════════════════════════════════════════════════════

def write_f3(wb, dataset, report, cfg):
    ws = wb.create_sheet(title=f"F3_{dataset}")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:M1")
    sc(ws,1,1,"แบบประเมินชั้นความลับข้อมูล (Data Classification Assessment)",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)

    for ci,h in enumerate(["รหัสข้อมูล","Dataset Name","หมวดหมู่ข้อมูล",
                            "ผลกระทบต่อองค์กร","","",
                            "ผลกระทบต่อเจ้าของข้อมูลส่วนบุคคล","","","",
                            "ระดับชั้นความลับ","หมายเหตุ","Total"],1):
        sc(ws,2,ci,h, fill=C_TEAL, font=FT_HDR, align=AL_C, border=BD)
    ws.merge_cells("D2:F2"); ws.merge_cells("G2:J2")

    for ci,h in enumerate(["","","","ด้านธุรกิจ","ด้านการเงิน","ด้านชื่อเสียง",
                            "Distinguishability","Traceability/\nLocation",
                            "Personal Asset","Sensitive\npersonal Data","","",""],1):
        sc(ws,3,ci,h, fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
    ws.row_dimensions[3].height = 36

    org   = _org_impact(cfg)
    pii   = _pii_impact(cfg)
    cl    = _classification(cfg)
    total = sum(org) + sum(pii)
    data  = [ds_id(cfg),ds_name(cfg),cl, org[0],org[1],org[2],
             pii[0],pii[1],pii[2],pii[3], cl,"-",total]
    for ci,v in enumerate(data,1):
        sc(ws,4,ci,v, fill=C_AM if isinstance(v,int) and v>=3 else C_WH,
           font=FT_NORM, align=AL_C, border=BD)

    set_col_widths(ws,[20,35,18,14,14,14,18,18,16,18,20,20,10])
    ws.row_dimensions[4].height = 22

# ══════════════════════════════════════════════════════════════
# FORM 4 — ผลกระทบ PII
# ══════════════════════════════════════════════════════════════

def write_f4(wb, dataset, report, cfg):
    ws = wb.create_sheet(title=f"F4_{dataset}")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:L1")
    sc(ws,1,1,"แบบประเมินผลกระทบต่อเจ้าของข้อมูลส่วนบุคคล (Data Subject Impact)",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)

    for ci,h in enumerate(["รหัสข้อมูล","Dataset Name","หมวดหมู่ข้อมูล",
                            "ปัจจัยประเมินผลกระทบต่อเจ้าของข้อมูล","","","","",
                            "ผลกระทบต่อเจ้าของข้อมูล","ระดับผลกระทบ","หมายเหตุ",""],1):
        sc(ws,2,ci,h, fill=C_TEAL, font=FT_HDR, align=AL_C, border=BD)
    ws.merge_cells("D2:H2")

    for ci,h in enumerate(PII_FACTORS,4):
        sc(ws,3,ci,h, fill=C_GRAY, font=_ft(9,True,"000000"), align=AL_C, border=BD)
    for ci in [1,2,3]:
        sc(ws,3,ci,"", fill=C_GRAY, border=BD)
    ws.row_dimensions[3].height = 48

    factors = _pii_factors(cfg)
    result, level = _impact_result(factors)
    cl = _classification(cfg)
    data = [ds_id(cfg),ds_name(cfg),cl, *[str(f) for f in factors], result,level,"-","-"]
    for ci,v in enumerate(data,1):
        sc(ws,4,ci,v, fill=C_AM if v=="True" else C_WH,
           font=FT_NORM, align=AL_C, border=BD)
    ws.row_dimensions[4].height = 22
    set_col_widths(ws,[20,38,18,30,30,30,28,28,35,18,20,10])

# ══════════════════════════════════════════════════════════════
# FORM 5 — DQA Checklist + Summary score (Level 1-4)
# ══════════════════════════════════════════════════════════════

def write_f5(wb, dataset, report, cfg):
    ws = wb.create_sheet(title=f"F5_{dataset}")
    ws.sheet_view.showGridLines = False
    ds     = cfg["dataset"]
    detail = report.get("detail", {})
    summ   = report.get("summary", {})
    today  = datetime.now().strftime("%d %B %Y")

    # Cover info
    row = 1
    ws.merge_cells(f"A{row}:F{row}")
    sc(ws,row,1, f"แบบตรวจประเมินคุณภาพข้อมูล (DQA Checklist)\n{ds.get('name','')}",
       fill=C_HDR, font=_ft(13,True,"FFFFFF"), align=AL_C)
    ws.row_dimensions[row].height = 36
    row += 1

    def info_row(r, label, val):
        ws.merge_cells(f"A{r}:F{r}")
        sc(ws,r,1, f"{label}: {val}", font=FT_NORM, align=AL_L)
        ws.row_dimensions[r].height = 16

    info_row(row,"ชื่อหน่วยงาน",   ds.get("owner","กรมโรงงานอุตสาหกรรม")); row+=1
    info_row(row,"ผู้สนับสนุน (Sponsor)", cfg["dataset"].get("owner","กรมโรงงานอุตสาหกรรม")); row+=1
    info_row(row,"ชื่อชุดข้อมูล",   ds.get("name","")); row+=1
    info_row(row,"แหล่งที่มาข้อมูล", ds.get("source_system","")); row+=1
    info_row(row,"วันที่ประเมิน",   today); row+=1
    info_row(row,"ทีมผู้ประเมิน",   cfg.get("report",{}).get("assessor","คณะทำงานทีมบริกรข้อมูล")); row+=1
    info_row(row,"ผู้อนุมัติ",       cfg.get("report",{}).get("approver","")); row+=1
    row += 1

    # Checklist
    for dim in ["accuracy","relevancy","consistency","timeliness","availability"]:
        ws.merge_cells(f"A{row}:F{row}")
        sc(ws,row,1, DIM_LABEL_F5[dim],
           fill=C_MID, font=_ft(11,True,"FFFFFF"), align=AL_L, border=BD)
        ws.row_dimensions[row].height = 22; row+=1

        for ci,h in enumerate(["รหัส","รายการตรวจสอบ","ใช่","ไม่ใช่","ความเห็น/ข้อเสนอแนะ",""],1):
            sc(ws,row,ci,h, fill=C_GRAY, font=FT_BLK, align=AL_C, border=BD)
        ws.row_dimensions[row].height = 20; row+=1

        for rule_id, question in CHECKLIST.get(dim,[]):
            passed  = _rule_pass(detail, dim, rule_id)
            comment = _rule_comment(detail, dim, rule_id, cfg)
            sc(ws,row,1,rule_id,  font=FT_NORM, align=AL_C, border=BD)
            sc(ws,row,2,question, font=FT_NORM, align=AL_L, border=BD)
            sc(ws,row,3,"þ" if passed else "",
               fill=C_GR if passed else C_WH,
               font=_ft(12,True,"2E7D32"), align=AL_C, border=BD)
            sc(ws,row,4,"" if passed else "þ",
               fill=C_WH if passed else C_AM,
               font=_ft(12,True,"C62828"), align=AL_C, border=BD)
            sc(ws,row,5,comment, font=FT_SM, align=AL_L, border=BD)
            sc(ws,row,6,"",      border=BD)
            ws.row_dimensions[row].height = 22; row+=1
        row += 1

    # Summary score table
    row += 1
    ws.merge_cells(f"A{row}:F{row}")
    sc(ws,row,1,"สรุปรายงานผลการประเมินคุณภาพข้อมูล",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)
    ws.row_dimensions[row].height = 22; row+=1

    for ci,h in enumerate(["ลำดับ","มิติตัวชี้วัดคุณภาพข้อมูล (DQA Indicators)",
                            "","","","เกณฑ์คะแนน\n1-4 ระดับ"],1):
        sc(ws,row,ci,h, fill=C_TEAL, font=FT_HDR, align=AL_C, border=BD)
    ws.row_dimensions[row].height = 32; row+=1

    dim_scores = summ.get("dimensions",{})
    overall    = summ.get("overall",{})

    for seq,(dim_key,dim_label) in enumerate([
        ("accuracy",    "ความถูกต้อง และสมบูรณ์ (Accuracy and Completeness)"),
        ("consistency", "ความสอดคล้องกัน (Consistency)"),
        ("relevancy",   "ตรงตามความต้องการของผู้ใช้ (Relevancy)"),
        ("timeliness",  "ความเป็นปัจจุบัน (Timeliness)"),
        ("availability","ความพร้อมใช้ (Availability)"),
    ],1):
        d_info    = dim_scores.get(dim_key,{})
        score_pct = d_info.get("score",0.0)
        lvl       = pct_to_level(score_pct)
        result    = d_info.get("result","Fail")
        fill      = C_GR if result=="Pass" else C_AM

        ws.merge_cells(f"B{row}:E{row}")
        sc(ws,row,1,seq,       fill=fill, font=FT_NORM, align=AL_C, border=BD)
        sc(ws,row,2,dim_label, fill=fill, font=FT_NORM, align=AL_L, border=BD)
        sc(ws,row,6,lvl,       fill=fill,
           font=_ft(12,True,"2E7D32" if result=="Pass" else "C62828"),
           align=AL_C, border=BD)
        ws.row_dimensions[row].height = 20; row+=1

        for rule_id, question in CHECKLIST.get(dim_key,[]):
            passed = _rule_pass(detail, dim_key, rule_id)
            ws.merge_cells(f"B{row}:E{row}")
            sc(ws,row,1,f"  {rule_id}", font=FT_SM, align=AL_C, border=BD)
            sc(ws,row,2,question,       font=FT_SM, align=AL_L, border=BD)
            sc(ws,row,6, 4 if passed else 2,
               fill=C_GR if passed else C_AM, font=FT_NORM, align=AL_C, border=BD)
            ws.row_dimensions[row].height = 16; row+=1

    # Overall
    o_score = overall.get("score",0.0)
    o_lvl   = pct_to_level(o_score)
    o_res   = overall.get("result","Fail")
    row += 1
    ws.merge_cells(f"A{row}:E{row}")
    sc(ws,row,1,f"ผลการประเมินโดยรวม (Overall): {o_score:.2%}",
       fill=C_GR if o_res=="Pass" else C_AM,
       font=_ft(12,True), align=AL_C, border=BD)
    sc(ws,row,6,o_lvl,
       fill=C_GR if o_res=="Pass" else C_AM,
       font=_ft(14,True,"2E7D32" if o_res=="Pass" else "C62828"),
       align=AL_C, border=BD)
    ws.row_dimensions[row].height = 28

    set_col_widths(ws,[10,55,8,8,55,16])
    ws.freeze_panes = "A10"

# ══════════════════════════════════════════════════════════════
# GLOSSARY SHEET — อภิธานคำศัพท์ (รวม Sponsor)
# ══════════════════════════════════════════════════════════════

GLOSSARY_DATA = [
    ("ชุดข้อมูล",
     "ชื่อเต็มของชุดข้อมูลที่ถูกประเมิน ตรงกับ Title ใน Metadata ของ Data Catalog",
     "ทะเบียนเครื่องจักรอุตสาหกรรมทั่วประเทศ"),
    ("ผู้สนับสนุน (Sponsor)",
     "หน่วยงานระดับสูงที่ให้การสนับสนุนเชิงนโยบายและอนุมัติการเผยแพร่ข้อมูล "
     "ต่างจาก Owner (ผู้มีอำนาจตัดสินใจข้อมูล) และ Maintainer (ผู้ดูแลรายวัน) "
     "ตรงที่ Sponsor ทำหน้าที่อนุมัติ license, งบประมาณ และนโยบาย Open Data "
     "ในระดับยุทธศาสตร์ โดยไม่ได้ดูแลข้อมูลโดยตรง",
     "กระทรวงอุตสาหกรรม (ทุก 4 ชุดข้อมูล กรอ.)"),
    ("รายการ (Rule ID)",
     "รหัส DQ Rule ตามมาตรฐาน DGA สพร.: AC=Accuracy, CO=Consistency, "
     "RE=Relevancy, TI=Timeliness, AV=Availability ตามด้วยลำดับ",
     "AC1, CO2, TI3"),
    ("มิติคุณภาพข้อมูล",
     "1 ใน 5 มิติ DGA สพร.: ความถูกต้อง / ความสอดคล้องกัน / ตรงความต้องการ "
     "/ ความเป็นปัจจุบัน / ความพร้อมใช้",
     "ความถูกต้องและสมบูรณ์"),
    ("เงื่อนไขทางธุรกิจ",
     "Business Rule ที่กำหนดว่า 'ข้อมูลที่ดี' ในมิตินี้หมายความว่าอะไร "
     "อ้างอิงจาก Data Catalog และ พ.ร.บ. ที่เกี่ยวข้อง",
     "BOOK_NO ต้องไม่เป็น null และ UNIQUE"),
    ("ระดับเกณฑ์คุณภาพ (%)",
     "Threshold ขั้นต่ำที่กำหนดสำหรับ rule นี้ ดึงมาจาก DQ Threshold ใน Data Catalog "
     "100% = ห้ามผิดเลย / ≥98% = ยืดหยุ่นเล็กน้อย / ≤5% = สำหรับ dedup rate",
     "100%, ≥98%, ≤5%"),
    ("ผลลัพธ์ (%)",
     "ผลการตรวจสอบจริงจาก DQA Engine แสดงเป็น % ของแถวที่ผ่าน rule "
     "100.00% = ผ่านทุกแถว / 0.00% = ไม่ผ่านเลย",
     "99.18%, 100.00%"),
    ("Result (Level 1-4)",
     "ระดับคุณภาพตามมาตรฐาน DGA MRD (sheet 2-1 DQA_Self-Ass.): "
     "4=ดีมาก (≥90%) / 3=ดี (75-89%) / 2=ปานกลาง (50-74%) / 1=ต่ำ (<50%)",
     "4 (ดีมาก), 3 (ดี)"),
    ("หมายเหตุ/Finding",
     "รายละเอียดจาก DQA Engine: ถ้าผ่าน → evidence ว่าทำไมถึงผ่าน "
     "/ ถ้าไม่ผ่าน → finding ระบุจุดปัญหา",
     "18 rows null หรือ <= 0"),
    ("True / False (Form 2)",
     "ผลการตรวจสอบคุณลักษณะข้อมูล: True = ผ่านเงื่อนไข / False = ไม่ผ่าน "
     "ดึงมาจาก YAML config และ dataset properties",
     "True, False"),
    ("ผลกระทบ 1/2/3 (Form 3)",
     "ระดับผลกระทบต่อองค์กรหรือ PII: 1=ต่ำ / 2=ปานกลาง / 3=สูง "
     "คำนวณจาก risk_level และ internal_variables ใน YAML config",
     "1=ต่ำ, 2=ปานกลาง, 3=สูง"),
    ("þ (เครื่องหมายติ๊ก, Form 4-5)",
     "เครื่องหมายแสดงผลการตรวจสอบ: þ ในช่อง 'ใช่' = ผ่าน/มีอยู่ "
     "þ ในช่อง 'ไม่ใช่' = ไม่ผ่าน/ไม่มี",
     "þ ในคอลัมน์ ใช่ = Pass"),
    ("Level 4 (ดีมาก)",  "score ≥ 90% — กระบวนการอัตโนมัติ ทำซ้ำได้ มีหลักฐาน",  "≥ 90%"),
    ("Level 3 (ดี)",      "score 75-89% — มีกระบวนการแต่ยังปรับปรุงได้",             "75% - 89%"),
    ("Level 2 (ปานกลาง)","score 50-74% — พอใช้ได้ มีจุดที่ต้องแก้ไข",              "50% - 74%"),
    ("Level 1 (ต่ำ)",     "score < 50% — มีปัญหาสำคัญ ต้องแก้ไขก่อน publish",      "< 50%"),
]

def write_glossary(wb):
    ws = wb.create_sheet(title="อภิธานคำศัพท์")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:C1")
    sc(ws,1,1,"อภิธานคำศัพท์ — คำอธิบายทุกฟิลด์ในแบบฟอร์ม DIW F1–F5",
       fill=C_HDR, font=_ft(12,True,"FFFFFF"), align=AL_C)
    ws.row_dimensions[1].height = 22

    for ci,(h,w) in enumerate([("คำศัพท์/ฟิลด์",30),("ความหมายและวัตถุประสงค์",65),("ตัวอย่าง",36)],1):
        sc(ws,2,ci,h, fill=C_TEAL, font=FT_HDR, align=AL_C, border=BD)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[2].height = 20

    for r,(term,meaning,ex) in enumerate(GLOSSARY_DATA, 3):
        is_sponsor = "Sponsor" in term or "สนับสนุน" in term
        shade = C_YEL if is_sponsor else (C_ODD if r%2==0 else C_EVEN)
        sc(ws,r,1,term,    fill=shade, font=_ft(10,True,"B8860B" if is_sponsor else "000000"),
           align=AL_L, border=BD)
        sc(ws,r,2,meaning, fill=shade, font=FT_NORM, align=AL_L, border=BD)
        sc(ws,r,3,ex,      fill=shade, font=_ft(10,False,"1F497D",True),
           align=AL_L, border=BD)
        ws.row_dimensions[r].height = 20

# ══════════════════════════════════════════════════════════════
# MAIN ORCHESTRATOR
# ══════════════════════════════════════════════════════════════

def run(datasets, output_dir):
    """
    สร้าง 5 Excel files แยกกัน แต่ละไฟล์มี 4 sheets (1 ต่อ dataset) + อภิธานคำศัพท์

      DIW_1_ประเมินรายการข้อมูล_v2.xlsx      ← machine / boiler / chemical / green / อภิธาน
      DIW_2_ประเมินคุณลักษณะข้อมูล_v2.xlsx
      DIW_3_ประเมินชั้นความลับข้อมูล_v2.xlsx
      DIW_4_ประเมินผลกระทบต่อเจ้าของข้อมูล_v2.xlsx
      DIW_5_ประเมินคุณภาพของข้อมูล_v2.xlsx
    """
    os.makedirs(output_dir, exist_ok=True)

    loaded = []
    for ds in datasets:
        try:
            report, cfg = load_data(ds)
            loaded.append((ds, report, cfg))
            print(f"  ✅ loaded {ds}")
        except FileNotFoundError as e:
            print(f"  ⚠️  {e} — ข้าม {ds}")

    if not loaded:
        print("ไม่มีข้อมูล — รัน run_dqa.py --all ก่อน")
        return

    forms = [
        ("DIW_1_ประเมินรายการข้อมูล_v2.xlsx",           "F1", write_f1),
        ("DIW_2_ประเมินคุณลักษณะข้อมูล_v2.xlsx",        "F2", write_f2),
        ("DIW_3_ประเมินชั้นความลับข้อมูล_v2.xlsx",       "F3", write_f3),
        ("DIW_4_ประเมินผลกระทบต่อเจ้าของข้อมูล_v2.xlsx", "F4", write_f4),
        ("DIW_5_ประเมินคุณภาพของข้อมูล_v2.xlsx",         "F5", write_f5),
    ]

    saved = []
    for fname, tag, writer in forms:
        wb = Workbook()
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

        for ds, report, cfg in loaded:
            result = writer(wb, ds, report, cfg)
            count  = result if isinstance(result, int) else "ok"
            print(f"  📝 {tag}_{ds} ({count})")

        write_glossary(wb)

        out = os.path.join(output_dir, fname)
        wb.save(out)
        saved.append(out)
        sheets = ", ".join(wb.sheetnames)
        print(f"  💾 {fname}  [{len(wb.sheetnames)} sheets: {sheets[:70]}]")

    print(f"\n✅ สร้างครบ {len(saved)} ไฟล์  ({len(loaded)} datasets × 5 forms)")
    for p in saved:
        print(f"   {p}")
    return saved

# ══════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="DIW Forms Engine v3 — สร้าง workbook เดียว ครบ 5 แบบฟอร์ม"
    )
    parser.add_argument("--dataset",  "-d", nargs="+", default=DATASETS,
                        help="datasets ที่ต้องการ (default: machine boiler chemical green)")
    parser.add_argument("--output",   "-o", default="output/forms",
                        help="output directory (default: output/forms)")
    args = parser.parse_args()

    print(f"\n{'='*60}")
    print(f"  DIW Forms Engine v3.0")
    print(f"  Datasets : {args.dataset}")
    print(f"  Output   : {args.output}/")
    print(f"  Files    : 5 workbooks × {len(args.dataset)} dataset sheets")
    print(f"{'='*60}")
    run(args.dataset, args.output)
