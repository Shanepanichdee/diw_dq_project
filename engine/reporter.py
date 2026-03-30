"""
engine/reporter.py
สร้าง output ทุกรูปแบบ: JSON, DOCX, CSV enriched
"""
import json
import os
from datetime import datetime
from pathlib import Path


# ── JSON ──────────────────────────────────────────────────
def write_json(report: dict, out_dir: str) -> str:
    Path(out_dir).mkdir(parents=True, exist_ok=True)
    path = os.path.join(out_dir, "dqa_report.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2, default=str)
    return path


# ── CSV enriched ──────────────────────────────────────────
def write_csv(df, out_dir: str) -> str:
    Path(out_dir).mkdir(parents=True, exist_ok=True)
    path = os.path.join(out_dir, "enriched.csv")
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return path


# ── DOCX ──────────────────────────────────────────────────
def write_docx(report: dict, cfg: dict, out_dir: str) -> str:
    """
    สร้าง Word report ทางการ — โครงสร้าง 5 ส่วนตาม DGA สพร.
    ใช้ python-docx (pip install python-docx)
    """
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        print("  [reporter] python-docx ไม่ได้ติดตั้ง — ข้าม DOCX output")
        print("  pip install python-docx")
        return None

    rpt_cfg = cfg.get("report", {})
    ds_cfg  = cfg.get("dataset", {})
    summary = report["summary"]
    dedup   = report["dedup"]
    detail  = report["detail"]
    meta    = report["meta"]

    doc = Document()

    # ── Page margins ──
    for section in doc.sections:
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(3.0)
        section.right_margin  = Cm(2.5)

    # ── Styles ──
    style = doc.styles["Normal"]
    style.font.name = "TH SarabunPSK"
    style.font.size = Pt(14)

    def h1(text):
        p = doc.add_heading(text, level=1)
        p.runs[0].font.size = Pt(18)
        p.runs[0].font.bold = True
        return p

    def h2(text):
        p = doc.add_heading(text, level=2)
        p.runs[0].font.size = Pt(16)
        p.runs[0].font.bold = True
        return p

    def body(text, bold=False):
        p = doc.add_paragraph(text)
        if bold:
            for run in p.runs:
                run.bold = True
        return p

    def _set_cell_bg(cell, hex_color):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hex_color)
        tcPr.append(shd)

    def _score_color(score):
        if score is None: return "FFF3CD"
        if score >= 0.80: return "D4EDDA"
        return "F8D7DA"

    # ══════════════════════════════════════════════════════
    # ปกหน้า
    # ══════════════════════════════════════════════════════
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("แบบประเมินคุณภาพข้อมูลด้วยตนเอง (DQA Self-Assessment)")
    run.font.size = Pt(20)
    run.font.bold = True

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(rpt_cfg.get("title", ds_cfg.get("name", "")))
    run2.font.size = Pt(16)
    run2.font.bold = True

    doc.add_paragraph()
    info_table = doc.add_table(rows=5, cols=2)
    info_table.style = "Table Grid"
    rows_data = [
        ("หน่วยงาน",       rpt_cfg.get("agency", ds_cfg.get("owner", ""))),
        ("ผู้ประเมิน",     rpt_cfg.get("assessor", "")),
        ("ผู้อนุมัติ",     rpt_cfg.get("approver", "")),
        ("มาตรฐานที่ใช้",  rpt_cfg.get("standard", "DGA สพร. 5 มิติ")),
        ("วันที่ประเมิน",  meta.get("evaluated_at", "")[:10]),
    ]
    for i, (k, v) in enumerate(rows_data):
        info_table.rows[i].cells[0].text = k
        info_table.rows[i].cells[1].text = str(v)
        _set_cell_bg(info_table.rows[i].cells[0], "E8F4FD")

    doc.add_page_break()

    # ══════════════════════════════════════════════════════
    # ส่วนที่ 1 — ข้อมูลทั่วไปชุดข้อมูล
    # ══════════════════════════════════════════════════════
    h1("ส่วนที่ 1 — ข้อมูลทั่วไปของชุดข้อมูล")
    meta_table = doc.add_table(rows=10, cols=2)
    meta_table.style = "Table Grid"
    meta_rows = [
        ("ชื่อชุดข้อมูล",          ds_cfg.get("name", "")),
        ("รหัสชุดข้อมูล",          ds_cfg.get("id", "")),
        ("เจ้าของข้อมูล",          ds_cfg.get("owner", "")),
        ("ผู้ดูแลข้อมูล",           ds_cfg.get("maintainer", "")),
        ("ระบบต้นทาง",             ds_cfg.get("source_system", "")),
        ("ความถี่การอัปเดต",        ds_cfg.get("update_freq", "")),
        ("สัญญาอนุญาต",           ds_cfg.get("license", "")),
        ("ชั้นความลับ",             ds_cfg.get("classification", "")),
        ("จำนวนแถวข้อมูล",         f"{meta.get('total_rows', 0):,} rows"),
        ("เวอร์ชัน Engine",         meta.get("engine_version", "")),
    ]
    for i, (k, v) in enumerate(meta_rows):
        meta_table.rows[i].cells[0].text = k
        meta_table.rows[i].cells[1].text = str(v)
        _set_cell_bg(meta_table.rows[i].cells[0], "EAF3DE")

    doc.add_page_break()

    # ══════════════════════════════════════════════════════
    # ส่วนที่ 2 — ผล Dedup Analysis
    # ══════════════════════════════════════════════════════
    h1("ส่วนที่ 2 — การวิเคราะห์ข้อมูลซ้ำ (Dedup Analysis)")

    if dedup.get("status") == "skipped":
        body(f"⚠️  {dedup.get('reason', 'skipped')}")
    else:
        nk_str = " + ".join(dedup.get("natural_key_columns", []))
        body(f"Natural Key: {nk_str}", bold=True)
        body(f"สถานะ: {'Pending Confirm' if dedup.get('status') == 'pending_confirm' else 'Confirmed'}")
        body(f"Recommendation: {dedup.get('recommendation', '')}")
        doc.add_paragraph()

        dup_table = doc.add_table(rows=5, cols=2)
        dup_table.style = "Table Grid"
        dup_rows = [
            ("จำนวนแถวทั้งหมด",          f"{dedup.get('total_rows', 0):,}"),
            ("Unique Natural Keys",      f"{dedup.get('unique_natural_keys', 0):,}"),
            ("แถวซ้ำ (Duplicates)",      f"{dedup.get('true_duplicate_rows', 0):,}"),
            ("Duplicate Rate",           f"{dedup.get('duplicate_rate', 0):.1%}"),
            ("แถว Clean หลัง Dedup",     f"{dedup.get('clean_rows_after_dedup', 0):,}"),
        ]
        for i, (k, v) in enumerate(dup_rows):
            dup_table.rows[i].cells[0].text = k
            dup_table.rows[i].cells[1].text = v
            _set_cell_bg(dup_table.rows[i].cells[0], "FFF3E0")

    doc.add_page_break()

    # ══════════════════════════════════════════════════════
    # ส่วนที่ 3 — ผลประเมิน 5 มิติ (ตารางสรุป)
    # ══════════════════════════════════════════════════════
    h1("ส่วนที่ 3 — ผลประเมินคุณภาพข้อมูล 5 มิติ")

    overall_score = summary["overall"]["score"]
    overall_result = summary["overall"]["result"]
    body(f"คะแนนรวม: {overall_score:.2%}  |  ผล: {overall_result}  |  เกณฑ์ผ่าน: {summary['threshold']:.0%}")
    doc.add_paragraph()

    dim_table = doc.add_table(rows=1 + len(summary["dimensions"]), cols=4)
    dim_table.style = "Table Grid"
    headers = ["มิติคุณภาพข้อมูล", "ชื่อมิติ (ไทย)", "คะแนน", "ผล"]
    for i, h in enumerate(headers):
        cell = dim_table.rows[0].cells[i]
        cell.text = h
        _set_cell_bg(cell, "1F497D")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        cell.paragraphs[0].runs[0].font.bold = True

    dim_order = ["accuracy", "consistency", "relevancy", "timeliness", "availability"]
    dim_th_names = {
        "accuracy":     "ความถูกต้องและสมบูรณ์",
        "consistency":  "ความสอดคล้องกัน",
        "relevancy":    "ตรงตามความต้องการของผู้ใช้",
        "timeliness":   "ความเป็นปัจจุบัน",
        "availability": "ความพร้อมใช้",
    }
    for row_i, dim in enumerate(dim_order, 1):
        d = summary["dimensions"].get(dim, {})
        sc = d.get("score", 0)
        cells = dim_table.rows[row_i].cells
        cells[0].text = dim.capitalize()
        cells[1].text = dim_th_names.get(dim, "")
        cells[2].text = f"{sc:.2%}"
        cells[3].text = d.get("result", "")
        _set_cell_bg(cells[3], "D4EDDA" if d.get("result") == "Pass" else "F8D7DA")

    doc.add_page_break()

    # ══════════════════════════════════════════════════════
    # ส่วนที่ 4 — รายละเอียด Rule-by-Rule
    # ══════════════════════════════════════════════════════
    h1("ส่วนที่ 4 — รายละเอียดผลประเมินแต่ละกฎ")

    for dim in dim_order:
        if dim not in detail:
            continue
        h2(f"{dim.capitalize()} — {dim_th_names.get(dim, '')}")
        rules = detail[dim]

        tbl = doc.add_table(rows=1 + len(rules), cols=5)
        tbl.style = "Table Grid"
        col_headers = ["Rule ID", "เงื่อนไข", "Pass/Total", "Score", "Finding"]
        for ci, ch in enumerate(col_headers):
            cell = tbl.rows[0].cells[ci]
            cell.text = ch
            _set_cell_bg(cell, "4472C4")
            cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            cell.paragraphs[0].runs[0].font.bold = True

        for ri, (rule_id, rule) in enumerate(rules.items(), 1):
            sc = rule.get("score")
            is_auto = rule.get("auto_fill", False)
            pt = rule.get("pass_count", 0)
            tot = rule.get("total", 0)
            finding = rule.get("finding") or rule.get("evidence") or ""

            cells = tbl.rows[ri].cells
            cells[0].text = rule_id
            cells[1].text = rule.get("label", "")
            cells[2].text = f"{pt}/{tot}" if (not is_auto and tot > 0) else "auto-fill"
            cells[3].text = f"{sc:.2%}" if sc is not None else "pending"
            cells[4].text = str(finding)[:200]  # truncate long text

            bg = _score_color(sc)
            _set_cell_bg(cells[3], bg)

        doc.add_paragraph()

    doc.add_page_break()

    # ══════════════════════════════════════════════════════
    # ส่วนที่ 5 — ข้อเสนอแนะ
    # ══════════════════════════════════════════════════════
    h1("ส่วนที่ 5 — ข้อเสนอแนะและ Action Items")

    findings = _collect_findings(detail, dedup)
    for severity, items in findings.items():
        if not items:
            continue
        color_map = {"CRITICAL": "F8D7DA", "WARNING": "FFF3CD", "INFO": "D4EDDA"}
        h2(severity)
        for item in items:
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(item)

    # ── Save ──
    Path(out_dir).mkdir(parents=True, exist_ok=True)
    path = os.path.join(out_dir, "dqa_report.docx")
    doc.save(path)
    return path


def _collect_findings(detail: dict, dedup: dict) -> dict:
    findings = {"CRITICAL": [], "WARNING": [], "INFO": []}

    # Dedup findings
    dup_rate = dedup.get("duplicate_rate", 0)
    if dup_rate > 0.50:
        findings["CRITICAL"].append(
            f"Duplicate rate สูงถึง {dup_rate:.1%} — ต้องยืนยันกับเจ้าของข้อมูลก่อนใช้งาน"
        )
    elif dup_rate > 0.05:
        findings["WARNING"].append(
            f"Duplicate rate {dup_rate:.1%} — ควร dedup ก่อนวิเคราะห์"
        )

    # Rule findings
    for dim, rules in detail.items():
        for rule_id, rule in rules.items():
            sc = rule.get("score")
            finding = rule.get("finding")
            if sc is not None and sc < 0.80 and finding:
                severity = "CRITICAL" if sc < 0.50 else "WARNING"
                findings[severity].append(
                    f"[{dim.upper()}] {rule_id}: {rule.get('label', '')} — {finding}"
                )
            elif sc is None and finding:
                findings["WARNING"].append(
                    f"[{dim.upper()}] {rule_id}: {finding}"
                )

    if not any(findings.values()):
        findings["INFO"].append(
            "ไม่พบ issue ที่ต้องแก้ไข — คุณภาพข้อมูลอยู่ในระดับที่ยอมรับได้"
        )

    return findings
