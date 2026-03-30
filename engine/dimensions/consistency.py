"""engine/dimensions/consistency.py — มิติที่ 3: ความสอดคล้องกัน"""
import re
import pandas as pd
from ._base import score_ratio, auto_fill_result, RuleResult


def evaluate(df: pd.DataFrame, rules_cfg: dict) -> dict:
    results = {}
    n = len(df)

    for rule_id, rule in rules_cfg.items():
        rtype = rule.get("type")
        label = rule.get("label", rule_id)

        if rtype == "auto_fill":
            results[rule_id] = auto_fill_result(rule_id, label, rule)
            continue

        if rtype == "value_set":
            col = rule["column"]
            allowed = set(str(v) for v in rule.get("allowed", []))
            if col not in df.columns:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                    f"column '{col}' ไม่พบ"); continue
            p = int(df[col].apply(
                lambda x: str(x) in allowed if pd.notna(x) else False
            ).sum())
            found = df[col].value_counts().to_dict()
            invalid = {str(k): v for k, v in found.items()
                       if str(k) not in allowed}
            results[rule_id] = RuleResult(rule_id, label, p, n,
                score_ratio(p, n),
                f"values_found: {found}" + (f" | invalid: {invalid}" if invalid else ""),
                note=rule.get("note"))

        elif rtype == "regex":
            col = rule["column"]
            pattern = rule["pattern"]
            if col not in df.columns:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                    f"column '{col}' ไม่พบ"); continue
            p = int(df[col].apply(
                lambda x: bool(re.match(pattern, str(int(x)) if isinstance(x, float) else str(x)))
                if pd.notna(x) else False
            ).sum())
            results[rule_id] = RuleResult(rule_id, label, p, n, score_ratio(p, n),
                None if p == n else f"{n-p} rows ไม่ match pattern '{pattern}'")

        elif rtype == "no_whitespace":
            cols = rule.get("columns", [])
            total_cells, bad = 0, 0
            bad_detail = {}
            for col in cols:
                if col not in df.columns: continue
                col_bad = int(df[col].apply(
                    lambda x: (str(x) != re.sub(r"[\xa0\s]+", " ", str(x)).strip())
                    if pd.notna(x) else False
                ).sum())
                bad_detail[col] = col_bad
                bad += col_bad
                total_cells += n
            p = total_cells - bad
            results[rule_id] = RuleResult(rule_id, label, p, total_cells,
                score_ratio(p, total_cells),
                f"whitespace detail: {bad_detail}" if bad > 0 else None)

        elif rtype == "range":
            col = rule["column"]
            lo, hi = rule.get("min"), rule.get("max")
            if col not in df.columns:
                results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                    f"column '{col}' ไม่พบ"); continue
            numeric = pd.to_numeric(df[col], errors="coerce")
            p = int(numeric.between(lo, hi).sum())
            results[rule_id] = RuleResult(rule_id, label, p, n, score_ratio(p, n),
                f"range found: {numeric.min()}–{numeric.max()}, expected: {lo}–{hi}"
                if p < n else f"range: {numeric.min()}–{numeric.max()}")

        else:
            results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                f"unknown rule type: {rtype}")

    return {k: v.__dict__ for k, v in results.items()}
