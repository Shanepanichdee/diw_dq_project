"""engine/dimensions/availability.py — มิติที่ 5: ความพร้อมใช้"""
import pandas as pd
from ._base import auto_fill_result, RuleResult


def evaluate(df: pd.DataFrame, rules_cfg: dict) -> dict:
    """Availability rules ทั้งหมดเป็น auto_fill จาก metadata"""
    results = {}
    for rule_id, rule in rules_cfg.items():
        label = rule.get("label", rule_id)
        results[rule_id] = auto_fill_result(rule_id, label, rule)
    return {k: v.__dict__ for k, v in results.items()}
