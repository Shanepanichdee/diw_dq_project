"""engine/dimensions/relevancy.py — มิติที่ 2: ตรงตามความต้องการผู้ใช้"""
import pandas as pd
from ._base import score_ratio, auto_fill_result, RuleResult


def evaluate(df: pd.DataFrame, rules_cfg: dict, dedup_report: dict = None) -> dict:
    results = {}
    n = len(df)
    dedup_report = dedup_report or {}

    for rule_id, rule in rules_cfg.items():
        rtype = rule.get("type")
        label = rule.get("label", rule_id)
        pending = rule.get("pending_confirm", False)

        if rtype == "auto_fill":
            results[rule_id] = auto_fill_result(rule_id, label, rule)
            continue

        if rtype == "dedup_rate":
            threshold = rule.get("threshold", 0.05)
            dup_rate = dedup_report.get("duplicate_rate", 0)
            dup_rows = dedup_report.get("true_duplicate_rows", 0)
            clean_rows = dedup_report.get("clean_rows_after_dedup", n)
            status = dedup_report.get("status", "unknown")

            if pending or status == "pending_confirm":
                # ยังไม่ confirm natural key — ใช้ pending score
                sc = None   # scorer.py จะใช้ config.scoring.pending_score แทน
                finding = (f"PENDING: {dedup_report.get('recommendation', '')} "
                           f"| duplicate rate: {dup_rate:.1%}")
            elif dup_rate <= threshold:
                sc = 1.0
                finding = f"duplicate rate {dup_rate:.1%} ≤ threshold {threshold:.0%} ✓"
            else:
                sc = score_ratio(clean_rows, n)
                finding = (f"duplicate rate {dup_rate:.1%} > threshold {threshold:.0%} "
                           f"| clean rows: {clean_rows}/{n}")

            results[rule_id] = RuleResult(rule_id, label,
                pass_count=clean_rows, total=n, score=sc, finding=finding)
        else:
            results[rule_id] = RuleResult(rule_id, label, 0, 0, None,
                f"unknown rule type: {rtype}")

    return {k: v.__dict__ for k, v in results.items()}
