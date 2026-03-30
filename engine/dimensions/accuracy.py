"""engine/dimensions/accuracy.py — มิติที่ 1: ความถูกต้องและสมบูรณ์"""
import re
import pandas as pd
from ._base import score_ratio, auto_fill_result, RuleResult


def evaluate(df: pd.DataFrame, rules_cfg: dict) -> dict:
    results = {}
    n = len(df)

    for rule_id, rule in rules_cfg.items():
        rtype = rule.get("type")
        label = rule.get("label", rule_id)

        # ── Qualitative (auto-fill จาก metadata) ──
        if rtype == "auto_fill":
            results[rule_id] = auto_fill_result(rule_id, label, rule)
            continue

        # ── AC: not_null ──
        if rtype == "not_null":
            col = rule["column"]
            if col not in df.columns:
                results[rule_id] = _col_missing(rule_id, label, col)
                continue
            p = int(df[col].notna().sum())
            results[rule_id] = RuleResult(rule_id, label, p, n,
                score_ratio(p, n), None if p == n else f"{n-p} rows มีค่า null")

        # ── AC: not_null_and_non_negative (>= 0, สำหรับ Statistical data) ──
        elif rtype == "not_null_and_non_negative":
            col = rule["column"]
            if col not in df.columns:
                results[rule_id] = _col_missing(rule_id, label, col); continue
            p = int(((df[col].notna()) & (pd.to_numeric(df[col], errors="coerce") >= 0)).sum())
            results[rule_id] = RuleResult(rule_id, label, p, n,
                score_ratio(p, n), None if p == n else f"{n-p} rows null หรือ < 0")

        # ── AC: not_null_and_positive (> 0) ──
        elif rtype == "not_null_and_positive":
            col = rule["column"]
            if col not in df.columns:
                results[rule_id] = _col_missing(rule_id, label, col); continue
            p = int(((df[col].notna()) & (pd.to_numeric(df[col], errors="coerce") > 0)).sum())
            results[rule_id] = RuleResult(rule_id, label, p, n,
                score_ratio(p, n), None if p == n else f"{n-p} rows null หรือ <= 0")

        # ── AC: non_negative_if_present ──
        elif rtype == "non_negative_if_present":
            col = rule["column"]
            if col not in df.columns:
                results[rule_id] = _col_missing(rule_id, label, col); continue
            present = df[df[col].notna()]
            null_count = int(df[col].isna().sum())
            if len(present) == 0:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, 1.0,
                    f"ทุก row เป็น null ({null_count}/{n}) — nullable field")
            else:
                p = int((pd.to_numeric(present[col], errors="coerce") >= 0).sum())
                results[rule_id] = RuleResult(rule_id, label, p, len(present),
                    score_ratio(p, len(present)),
                    f"null: {null_count}/{n} rows (nullable ตาม business rule)" +
                    (f" | ติดลบ: {len(present)-p} rows" if p < len(present) else ""))

        # ── AC: required_fields_not_null ──
        elif rtype == "required_fields_not_null":
            cols = rule.get("columns", [])
            cols_present = [c for c in cols if c in df.columns]
            cols_missing = [c for c in cols if c not in df.columns]
            null_detail = {}
            total_cells = n * len(cols_present)
            total_null = 0
            for col in cols_present:
                null_n = int(df[col].isna().sum())
                if null_n > 0:
                    null_detail[col] = null_n
                total_null += null_n
            p = total_cells - total_null
            finding = None
            if cols_missing:
                finding = f"columns ไม่พบใน data: {cols_missing}"
            elif null_detail:
                finding = f"null detail: {null_detail}"
            results[rule_id] = RuleResult(rule_id, label, p, total_cells,
                score_ratio(p, total_cells), finding)

        else:
            results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                f"unknown rule type: {rtype}")

    return {k: v.__dict__ for k, v in results.items()}


def _col_missing(rule_id, label, col):
    return RuleResult(rule_id, label, 0, 0, None,
        f"column '{col}' ไม่พบใน DataFrame — ตรวจสอบชื่อ column ใน config")
