"""
fix_form1.py — แก้ไข DIW Form 1 (ประเมินรายการข้อมูล) 3 จุด:
  1. เพิ่ม "Sponsor" ในอภิธานคำศัพท์ / Glossary sheet ใหม่
  2. เปลี่ยน "auto" → threshold % จริงจาก Data Catalog / YAML
  3. ใช้ scoring level 1-4 จาก DGA MRD rubric
"""
import json, yaml, os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Styles ──────────────────────────────────────────────────
def fill(hex_): return PatternFill("solid", fgColor=hex_)
def font(sz=10, bold=False, color="000000", italic=False):
    return Font(size=sz, bold=bold, color=color, italic=italic,
                name="TH SarabunPSK")
def align(h="left", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def border():
    s = Side(style="thin", color="AAAAAA")
    return Border(left=s, right=s, top=s, bottom=s)

HDR   = fill("1F497D");  HDR_F  = font(11, True, "FFFFFF")
BLUE  = fill("2E75B6");  BLUE_F = font(10, True, "FFFFFF")
GR_LT = fill("D4EDDA");  AM_LT  = fill("FFF3CD");  RD_LT = fill("F8D7DA")
ODD   = fill("EEF4FB");  EVEN   = fill("F8FBFF");   SEC   = fill("E8F4FD")
WH    = fill("FFFFFF");  YE_LT  = fill("FFFFF0")

BD = border()
WA_C = align("center"); WA_L = align("left"); WA_R = align("right")

def sc(ws, row, col, value, fill_=None, font_=None, align_=None, border_=None, width=None):
    c = ws.cell(row=row, column=col, value=value)
    if fill_:   c.fill      = fill_
    if font_:   c.font      = font_
    if align_:  c.alignment = align_
    if border_: c.border    = border_
    if width:   ws.column_dimensions[get_column_letter(col)].width = width
    return c

# ─── DGA MRD Scoring Rubric 4 Levels ────────────────────────
# แปลง % score จาก engine → level 1-4 ตาม DGA MRD
def score_to_level(score_pct):
    if score_pct is None:    return None
    if score_pct >= 0.90:    return 4   # ดีมาก
    elif score_pct >= 0.75:  return 3   # ดี
    elif score_pct >= 0.50:  return 2   # ปานกลาง
    else:                    return 1   # ต่ำ

def level_label(lvl):
    return {4:"4 (ดีมาก)", 3:"3 (ดี)", 2:"2 (ปานกลาง)", 1:"1 (ต่ำ)"}.get(lvl, "-")

# ─── Threshold map จาก Data Catalog + YAML ──────────────────
# "auto" rules → threshold จริงตาม DQ Rules ของแต่ละ dataset
# กำหนดจาก business rule จริง (ไม่ใช่ % จาก engine)
AUTO_THRESHOLD = {
    # Accuracy qualitative rules
    "AC2":  "100%",    # แหล่งที่มาน่าเชื่อถือ (หน่วยงานรัฐ — 100% ตามนโยบาย)
    "AC5":  "100%",    # วิธีรวบรวมข้อมูล (มาตรฐาน พ.ร.บ.)
    "AC7":  "100%",    # ประเมินปัญหา
    "AC8":  "100%",    # ความปลอดภัย (isingleform มี auth)
    # Relevancy
    "RE1":  "100%",    # ตรงความต้องการ (High Value Dataset)
    "RE2":  "≥ 90%",   # ต้นทุนสมเหตุสมผล
    "RE3":  "100%",    # เกณฑ์ความผิดพลาด (กำหนดใน DQ Rules)
    "RE5":  "100%",    # HVD (Master Data กรอ.)
    "RE5*": "100%",
    # Consistency qualitative
    "CO2":  "100%",    # วิธีเก็บซ้ำ (ระบบเดียวกัน)
    "CO3":  "100%",    # เอกสาร (Data Catalog มีอยู่)
    # Timeliness
    "TI2":  "100%",    # อัปเดตตาม schedule
    # Availability
    "AV1":  "100%",    # license ชัดเจน (OGL-TH)
    "AV2":  "100%",    # รูปแบบมาตรฐาน (API/CSV/JSON/RDF)
    "AV3":  "100%",    # มี API
    "AV4":  "100%",    # มี Catalog + Glossary
    # Boiler specific
    "TI1":  "100%",    # snapshot ปีเดียว
}

# Quantitative rules threshold จาก Data Catalog
QUANT_THRESHOLD = {
    # Machine
    "AC1":  "100%",   # NOT NULL
    "AC3":  "100%",   # not_null_and_positive
    "AC4":  "≥ 98%",  # non_negative_if_present (Nullable อนุญาตบางกรณี)
    "AC6":  "100%",   # required_fields_not_null
    "CO1_MSTATUS":   "100%",  # ENUM
    "CO1_APP_TYPE":  "100%",  # ENUM
    "CO1_CLASS_MAC": "100%",  # TSIC format
    "CO1_YEAR_MAC":  "100%",  # range
    "CO4":  "100%",   # no whitespace
    "RE4":  "≤ 5%",   # dedup threshold
    "TI1":  "100%",   # year range
    "TI3":  "100%",   # not future
    # Boiler
    "CO1_REGION_ID":    "100%",
    "CO1_YEAR":         "100%",
    "CO1_PROVINCE_ID":  "100%",
    "CO1_MAC_FAC":      "100%",
    "CO1_TOTAL_FAC_BOILER": "100%",
    "CO1_TOTAL_FACTORY": "100%",
    "CO1_TOTAL_QUANTITY_USE":    "≥ 98%",
    "CO1_TOTAL_QUANTITY_STORE":  "≥ 98%",
    # Green
    "CO1_GI_LEVEL":  "100%",
    "CO1_DATE_LOGIC": "100%",
    "CO1_TOTAL_FAC": "100%",
    "CO1_CHEMICAL_USE":  "≥ 98%",
    "CO1_CHEMICAL_STORAGE": "≥ 98%",
}

def get_threshold(rule_id, is_auto):
    rid = rule_id.upper()
    if is_auto:
        return AUTO_THRESHOLD.get(rule_id, AUTO_THRESHOLD.get(rid, "100%"))
    return QUANT_THRESHOLD.get(rule_id, QUANT_THRESHOLD.get(rid, "100%"))

# ─── Build Form 1 ────────────────────────────────────────────
def build_form1(datasets, output_dir="output/forms"):
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    for ds in datasets:
        json_path = f"output/{ds}/dqa_report.json"
        yaml_path = f"config/{ds}.yaml"
        if not os.path.exists(json_path):
            print(f"  ⚠️  {json_path} not found — skip")
            continue

        report = json.load(open(json_path, encoding="utf-8"))
        cfg    = yaml.safe_load(open(yaml_path, encoding="utf-8"))
        ds_name = cfg["dataset"].get("name", ds)
        sponsor = cfg["dataset"].get("owner", "กรมโรงงานอุตสาหกรรม")

        ws = wb.create_sheet(title=f"F1_{ds}")
        ws.sheet_view.showGridLines = False

        # ── Title ──
        ws.merge_cells("A1:H1")
        sc(ws, 1, 1,
           f"แบบประเมินรายการข้อมูล — {ds_name}",
           fill_=HDR, font_=Font(size=12, bold=True, color="FFFFFF", name="TH SarabunPSK"),
           align_=WA_C)
        ws.merge_cells("A2:H2")
        sc(ws, 2, 1,
           f"ผู้สนับสนุน (Sponsor): {sponsor}  |  ประเมินตามมาตรฐาน DGA สพร. 5 มิติ",
           fill_=BLUE, font_=Font(size=10, bold=False, color="FFFFFF", name="TH SarabunPSK"),
           align_=WA_L)
        ws.row_dimensions[1].height = 22
        ws.row_dimensions[2].height = 18

        # ── Column headers ──
        hdrs = ["ชุดข้อมูล", "รายการ (Rule ID)", "มิติคุณภาพข้อมูล",
                "เงื่อนไขทางธุรกิจ", "ระดับเกณฑ์คุณภาพ (%)",
                "ผลลัพธ์ (%)", "Result (Level 1-4)", "หมายเหตุ/Finding"]
        col_w = [32, 14, 22, 46, 18, 12, 16, 52]
        for ci, (h, w) in enumerate(zip(hdrs, col_w), 1):
            sc(ws, 3, ci, h, fill_=BLUE, font_=HDR_F, align_=WA_C, border_=BD)
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.row_dimensions[3].height = 32

        # ── Data rows ──
        row = 4
        detail = report.get("detail", {})
        dim_order = ["accuracy","consistency","relevancy","timeliness","availability"]
        DIM_TH = {
            "accuracy":     "ความถูกต้องและสมบูรณ์",
            "consistency":  "ความสอดคล้องกัน",
            "relevancy":    "ตรงตามความต้องการของผู้ใช้",
            "timeliness":   "ความเป็นปัจจุบัน",
            "availability": "ความพร้อมใช้",
        }

        for dim in dim_order:
            rules = detail.get(dim, {})
            if not rules:
                continue

            # Section band
            ws.merge_cells(f"A{row}:H{row}")
            sc(ws, row, 1,
               f"มิติ: {DIM_TH.get(dim, dim)}",
               fill_=SEC, font_=font(10, True, "16499A"), align_=WA_L, border_=BD)
            ws.row_dimensions[row].height = 18
            row += 1

            for rule_id, rule in rules.items():
                score    = rule.get("score")
                is_auto  = rule.get("auto_fill", False)
                finding  = rule.get("finding") or rule.get("evidence") or ""
                label    = rule.get("label", rule_id)

                # Threshold
                threshold = get_threshold(rule_id, is_auto)

                # Result %
                if score is None:
                    result_pct = "pending"
                    lvl = None
                else:
                    result_pct = f"{score:.2%}"
                    lvl = score_to_level(score)

                result_str = level_label(lvl) if lvl else ("pending" if score is None else "1 (ต่ำ)")
                pass_fail  = "Pass" if (lvl and lvl >= 2) else "Fail"

                # Row color
                if pass_fail == "Pass":
                    rf = GR_LT if lvl == 4 else (YE_LT if lvl == 3 else AM_LT)
                else:
                    rf = RD_LT

                vals = [ds_name, rule_id, DIM_TH.get(dim, dim),
                        label, threshold, result_pct, result_str,
                        str(finding)[:400]]

                for ci, v in enumerate(vals, 1):
                    row_fill = rf if ci >= 5 else (ODD if row % 2 == 0 else EVEN)
                    sc(ws, row, ci, v,
                       fill_=row_fill,
                       font_=font(9 if ci == 8 else 10, bold=(ci==2),
                                  color="1F497D" if ci==2 else "000000"),
                       align_=WA_C if ci in (5, 6, 7) else WA_L,
                       border_=BD)
                ws.row_dimensions[row].height = 20
                row += 1

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:H{row-1}"
        print(f"  ✅ F1_{ds}: {row-4} rows")

    # ── Glossary sheet (อภิธานคำศัพท์ + Sponsor) ──
    wg = wb.create_sheet(title="อภิธานคำศัพท์")
    wg.sheet_view.showGridLines = False
    wg.merge_cells("A1:C1")
    sc(wg, 1, 1, "อภิธานคำศัพท์ — คำอธิบายทุกคอลัมน์ในแบบฟอร์มนี้",
       fill_=HDR, font_=Font(size=12, bold=True, color="FFFFFF", name="TH SarabunPSK"),
       align_=WA_C)
    for ci, (h, w) in enumerate([("คำศัพท์", 28), ("ความหมาย", 60), ("ตัวอย่าง", 36)], 1):
        sc(wg, 2, ci, h, fill_=BLUE, font_=HDR_F, align_=WA_C, border_=BD)
        wg.column_dimensions[get_column_letter(ci)].width = w

    glossary = [
        ["ชุดข้อมูล", "ชื่อเต็มของชุดข้อมูลที่ถูกประเมิน ตรงกับ Title ใน Metadata", "ทะเบียนเครื่องจักรอุตสาหกรรมทั่วประเทศ"],
        ["ผู้สนับสนุน (Sponsor)", "หน่วยงานระดับสูงที่ให้การสนับสนุนและอนุมัตินโยบายการเผยแพร่ข้อมูลชุดนี้ — โดยทั่วไปคือกระทรวงหรือหน่วยงานต้นสังกัด ทำหน้าที่อนุมัติ license, งบประมาณ, และนโยบาย Open Data", "กระทรวงอุตสาหกรรม"],
        ["รายการ (Rule ID)", "รหัสของ DQ Rule ตามมาตรฐาน DGA สพร.: AC=Accuracy, CO=Consistency, RE=Relevancy, TI=Timeliness, AV=Availability ตามด้วยลำดับ", "AC1, CO2, TI3"],
        ["มิติคุณภาพข้อมูล", "1 ใน 5 มิติ DGA สพร.: ความถูกต้อง / ความสอดคล้องกัน / ตรงความต้องการ / ความเป็นปัจจุบัน / ความพร้อมใช้", "ความถูกต้องและสมบูรณ์"],
        ["เงื่อนไขทางธุรกิจ", "Business Rule ที่กำหนดว่า 'ข้อมูลที่ดี' ในมิตินี้หมายความว่าอะไร อ้างอิงจาก Data Catalog และ พ.ร.บ. ที่เกี่ยวข้อง", "BOOK_NO ต้องไม่เป็น null และ UNIQUE"],
        ["ระดับเกณฑ์คุณภาพ (%)", "Threshold ขั้นต่ำที่กำหนดสำหรับ rule นี้ ดึงมาจาก DQ Threshold Reference ใน Data Catalog — 100% = ห้ามผิดเลย / ≥98% = ยืดหยุ่นเล็กน้อย / auto = ประเมินเชิงคุณภาพ (ใส่ threshold 100% สำหรับ qualitative rules)", "100%, ≥95%, ≥98%"],
        ["ผลลัพธ์ (%)", "ผลการตรวจสอบจริงจาก DQA Engine แสดงเป็น % ของแถวที่ผ่าน rule — 100.00% = ผ่านทุกแถว / 0.00% = ไม่ผ่านเลย", "99.18%, 100.00%"],
        ["Result (Level 1-4)", "ระดับคุณภาพตามมาตรฐาน DGA MRD: 1=ต่ำ (<50%) / 2=ปานกลาง (50-74%) / 3=ดี (75-89%) / 4=ดีมาก (≥90%)", "4 (ดีมาก), 3 (ดี)"],
        ["หมายเหตุ/Finding", "รายละเอียดจาก DQA Engine: ถ้าผ่าน → evidence ว่าทำไมถึงผ่าน / ถ้าไม่ผ่าน → finding ระบุจุดปัญหา เช่น 'พบ 18 rows ที่ null'", "18 rows null หรือ <= 0"],
        ["Level 4 (ดีมาก)", "score ≥ 90% — ข้อมูลมีคุณภาพสูงมาก กระบวนการตรวจสอบเป็นระบบอัตโนมัติ ทำซ้ำได้ และมีหลักฐานอ้างอิงชัดเจน", "≥ 90%"],
        ["Level 3 (ดี)", "score 75-89% — ข้อมูลมีคุณภาพดี มีกระบวนการตรวจสอบแต่ยังมีจุดที่ปรับปรุงได้", "75% - 89%"],
        ["Level 2 (ปานกลาง)", "score 50-74% — ข้อมูลพอใช้ได้ มีบางส่วนที่ต้องปรับปรุง ควรมีแผน action", "50% - 74%"],
        ["Level 1 (ต่ำ)", "score < 50% — ข้อมูลมีปัญหาสำคัญ ต้องแก้ไขก่อน publish", "< 50%"],
    ]

    for r, (term, meaning, ex) in enumerate(glossary, 3):
        shade = ODD if r % 2 == 0 else EVEN
        special = (term == "ผู้สนับสนุน (Sponsor)")
        sc(wg, r, 1, term, fill_=fill("FFF9C4") if special else shade,
           font_=font(10, True, "C62828" if special else "000000"),
           align_=WA_L, border_=BD)
        sc(wg, r, 2, meaning, fill_=fill("FFF9C4") if special else shade,
           font_=font(10), align_=WA_L, border_=BD)
        sc(wg, r, 3, ex, fill_=fill("FFF9C4") if special else shade,
           font_=font(10, italic=True, color="1F497D"),
           align_=WA_L, border_=BD)
        wg.row_dimensions[r].height = 20

    print(f"  ✅ อภิธานคำศัพท์: {len(glossary)} entries (รวม Sponsor)")

    os.makedirs(output_dir, exist_ok=True)
    out = os.path.join(output_dir, "DIW_1_ประเมินรายการข้อมูล_v2.xlsx")
    wb.save(out)
    print(f"\n💾 saved → {out}")
    return out

# ─── CLI ─────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(
        description="สร้าง DIW Form 1 (ประเมินรายการข้อมูล) จาก DQA Engine output"
    )
    parser.add_argument(
        "--dataset", "-d", nargs="+",
        default=["machine", "boiler", "chemical", "green"],
        help="datasets ที่ต้องการ (default: ทั้ง 4 ชุด)"
    )
    parser.add_argument(
        "--output", "-o", default="output/forms",
        help="output directory (default: output/forms)"
    )
    args = parser.parse_args()

    print(f"\nBuilding DIW Form 1 — datasets: {args.dataset}")
    print(f"Output → {args.output}")
    print("="*55)
    build_form1(args.dataset, args.output)
