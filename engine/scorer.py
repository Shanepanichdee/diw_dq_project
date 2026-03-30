"""
engine/scorer.py
Aggregate scores จากทุก dimension → summary + overall
"""


DIMENSION_LABELS_TH = {
    "accuracy":     "ความถูกต้องและสมบูรณ์",
    "relevancy":    "ตรงตามความต้องการของผู้ใช้",
    "consistency":  "ความสอดคล้องกัน",
    "timeliness":   "ความเป็นปัจจุบัน",
    "availability": "ความพร้อมใช้",
}


def aggregate(all_results: dict, cfg: dict) -> dict:
    """
    รับ all_results = {dim_name: {rule_id: rule_dict}}
    คืน summary dict + per-dimension breakdown
    """
    scoring_cfg = cfg.get("scoring", {})
    threshold = scoring_cfg.get("threshold_pass", 0.80)
    pending_score = scoring_cfg.get("pending_score", 0.50)

    dim_scores = {}
    dim_details = {}

    for dim_name, rules in all_results.items():
        scores = []
        for rule_id, rule in rules.items():
            sc = rule.get("score")
            if sc is None:
                # pending rule — ใช้ pending_score
                sc = pending_score
            scores.append(sc)

        dim_score = round(sum(scores) / len(scores), 4) if scores else 0.0
        dim_scores[dim_name] = dim_score
        dim_details[dim_name] = {
            "score": dim_score,
            "result": "Pass" if dim_score >= threshold else "Fail",
            "label_th": DIMENSION_LABELS_TH.get(dim_name, dim_name),
            "rule_count": len(scores),
        }

    overall = round(sum(dim_scores.values()) / len(dim_scores), 4) if dim_scores else 0.0

    return {
        "threshold": threshold,
        "overall": {
            "score": overall,
            "result": "Pass" if overall >= threshold else "Fail",
        },
        "dimensions": dim_details,
    }
