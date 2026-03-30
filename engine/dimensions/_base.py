# engine/dimensions/_base.py
"""Shared helpers สำหรับทุก dimension"""
from dataclasses import dataclass, field
from typing import Optional


@dataclass
class RuleResult:
    rule_id: str
    label: str
    pass_count: int
    total: int
    score: Optional[float]
    finding: Optional[str] = None
    auto_fill: bool = False
    evidence: Optional[str] = None
    note: Optional[str] = None


def score_ratio(p: int, total: int) -> float:
    return round(p / total, 4) if total > 0 else 0.0


def auto_fill_result(rule_id: str, label: str, rule: dict) -> RuleResult:
    return RuleResult(
        rule_id=rule_id,
        label=label,
        pass_count=0,
        total=0,
        score=float(rule.get("score", 1.0)),
        auto_fill=True,
        evidence=rule.get("evidence"),
        note=rule.get("note"),
    )
