"""engine/dimensions/timeliness.py — มิติที่ 4: ความเป็นปัจจุบัน"""
import pandas as pd
from datetime import datetime
from ._base import score_ratio, auto_fill_result, RuleResult


def _current_phosa_yy() -> int:
    """ปีปัจจุบัน พ.ศ. แบบ 2-digit เช่น 2568 → 68"""
    return (datetime.now().year + 543) % 100


def _current_phosa_yyyy() -> int:
    """ปีปัจจุบัน พ.ศ. แบบ 4-digit เช่น ค.ศ. 2026 → พ.ศ. 2569"""
    return datetime.now().year + 543


def evaluate(df: pd.DataFrame, rules_cfg: dict) -> dict:
    results = {}
    n = len(df)

    current_yy   = _current_phosa_yy()    # เช่น 68
    current_yyyy = _current_phosa_yyyy()   # เช่น 2569

    for rule_id, rule in rules_cfg.items():
        rtype = rule.get("type")
        label = rule.get("label", rule_id)

        if rtype == "auto_fill":
            results[rule_id] = auto_fill_result(rule_id, label, rule)
            continue

        if rtype == "range":
            col = rule["column"]
            lo, hi = rule.get("min"), rule.get("max")
            if col not in df.columns:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                    f"column '{col}' ไม่พบ"); continue
            numeric = pd.to_numeric(df[col], errors="coerce")
            valid = numeric.notna()
            p = int(numeric[valid].between(lo, hi).sum())
            total = int(valid.sum())
            # นับ NaN เป็น fail ด้วย
            score = score_ratio(p, n)
            finding = None
            if p < n:
                nan_count = int(numeric.isna().sum())
                out_range  = n - p - nan_count
                parts = []
                if nan_count: parts.append(f"NaN: {nan_count}")
                if out_range: parts.append(f"out of range: {out_range}")
                min_v = int(numeric.min()) if not numeric.isna().all() else "N/A"
                max_v = int(numeric.max()) if not numeric.isna().all() else "N/A"
                parts.append(f"actual range: {min_v}–{max_v}, expected: {lo}–{hi}")
                finding = " | ".join(parts)
            else:
                min_v = int(numeric.min()) if not numeric.isna().all() else "N/A"
                max_v = int(numeric.max()) if not numeric.isna().all() else "N/A"
                finding = f"range: {min_v}–{max_v} ✓"
            results[rule_id] = RuleResult(rule_id, label, p, n, score, finding)

        elif rtype == "not_future":
            col = rule["column"]
            if col not in df.columns:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                    f"column '{col}' ไม่พบ"); continue
            numeric = pd.to_numeric(df[col], errors="coerce")
            # auto-detect format: 2-digit (<=100) หรือ 4-digit (>100)
            non_null = numeric.dropna()
            if len(non_null) == 0:
                results[rule_id] = RuleResult(rule_id, label, 0, n, 0.0,
                    "ทุก row เป็น NaN"); continue
            max_val = non_null.max()
            if max_val <= 100:
                # 2-digit พ.ศ. (เช่น 68 = พ.ศ. 2568)
                max_valid = current_yy
                fmt = "2-digit พ.ศ."
            else:
                # 4-digit พ.ศ. (เช่น 2568)
                max_valid = current_yyyy
                fmt = "4-digit พ.ศ."
            future = int((numeric > max_valid).sum())
            nan_count = int(numeric.isna().sum())
            p = n - future - nan_count
            finding = None
            if future > 0:
                finding = f"พบ {future} rows ปีในอนาคต (> {max_valid}) [{fmt}]"
            elif nan_count > 0:
                finding = f"NaN: {nan_count} rows (นับเป็น fail)"
            results[rule_id] = RuleResult(rule_id, label, p, n,
                score_ratio(p, n), finding)

        else:
            results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                f"unknown rule type: {rtype}")

    return {k: v.__dict__ for k, v in results.items()}
