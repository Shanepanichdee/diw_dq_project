"""
engine/dedup.py
สร้าง Composite Natural Key + Surrogate Key + Dedup flags
"""
import hashlib
import pandas as pd


def run(df: pd.DataFrame, cfg: dict) -> tuple[pd.DataFrame, dict]:
    """
    รับ DataFrame + config.dedup
    คืน (df_enriched, dedup_report)

    Columns ที่เพิ่ม:
      mac_nk       — Natural Key string (concatenate จาก natural_key columns)
      mac_sk       — Surrogate Key (SHA-256[:16] ของ mac_nk)
      dedup_rank   — ลำดับภายใน group (1 = keep, 2+ = duplicate)
      is_duplicate — True ถ้า rank > 1
    """
    dedup_cfg = cfg.get("dedup", {})
    nk_cols = dedup_cfg.get("natural_key", [])
    pending = dedup_cfg.get("pending_confirm", False)
    threshold_warn = dedup_cfg.get("threshold_warn", 0.50)

    df = df.copy()
    n = len(df)

    # ── ถ้ายังไม่กำหนด natural_key ให้ skip และ return warning ──
    if not nk_cols:
        dedup_report = {
            "status": "skipped",
            "reason": "natural_key ยังไม่ได้กำหนดใน config.dedup — ต้องอ่าน Data Catalog ก่อน",
            "total_rows": n,
        }
        df["mac_nk"] = None
        df["mac_sk"] = None
        df["dedup_rank"] = 1
        df["is_duplicate"] = False
        return df, dedup_report

    # ── Step 1: สร้าง Natural Key string ──
    def _make_nk(row):
        parts = []
        for col in nk_cols:
            val = row.get(col)
            parts.append("NULL" if pd.isna(val) else str(val))
        return "_".join(parts)

    df["mac_nk"] = df.apply(_make_nk, axis=1)

    # ── Step 2: Surrogate Key (SHA-256 → 16 hex chars) ──
    df["mac_sk"] = df["mac_nk"].apply(
        lambda nk: hashlib.sha256(nk.encode("utf-8")).hexdigest()[:16]
    )

    # ── Step 3: Rank ภายใน group ──
    df["dedup_rank"] = df.groupby("mac_nk").cumcount() + 1

    # ── Step 4: Flag ──
    df["is_duplicate"] = df["dedup_rank"] > 1

    # ── Build report ──
    n_unique_nk = df["mac_nk"].nunique()
    n_unique_sk = df["mac_sk"].nunique()
    n_dup = int(df["is_duplicate"].sum())
    dup_rate = n_dup / n if n > 0 else 0.0
    sk_collision = n_unique_sk != n_unique_nk

    top_dups = (
        df[df["is_duplicate"]]
        .groupby("mac_nk").size()
        .sort_values(ascending=False)
        .head(5)
        .reset_index()
        .rename(columns={0: "dup_count"})
        .to_dict(orient="records")
    )

    if dup_rate > threshold_warn:
        recommendation = (
            f"CRITICAL: duplicate rate {dup_rate:.1%} สูงเกิน {threshold_warn:.0%} "
            f"— ต้องยืนยันกับเจ้าของข้อมูลว่าเป็น export pattern ปกติหรือ error"
        )
    elif dup_rate > 0.05:
        recommendation = f"WARNING: duplicate rate {dup_rate:.1%} — ควร dedup ก่อนใช้งาน"
    else:
        recommendation = f"OK: duplicate rate {dup_rate:.1%} — อยู่ในระดับที่ยอมรับได้"

    dedup_report = {
        "status": "pending_confirm" if pending else "confirmed",
        "natural_key_columns": nk_cols,
        "total_rows": n,
        "unique_natural_keys": int(n_unique_nk),
        "unique_surrogate_keys": int(n_unique_sk),
        "true_duplicate_rows": n_dup,
        "duplicate_rate": round(float(dup_rate), 4),
        "clean_rows_after_dedup": n - n_dup,
        "sk_hash_collision_detected": bool(sk_collision),
        "top_duplicated_groups": top_dups,
        "recommendation": recommendation,
    }

    return df, dedup_report
