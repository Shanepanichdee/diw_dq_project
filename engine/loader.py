"""
engine/loader.py
โหลด Excel และทำความสะอาด — รองรับ double-header (TH/EN)
"""
import re
import pandas as pd


def load(cfg: dict) -> pd.DataFrame:
    """
    โหลด Excel ตาม config.input
    - รองรับ double-header: header_row=0, skip_rows=[1]
    - Normalize column names: strip \xa0/whitespace + uppercase
    - Strip whitespace + \xa0 ทุก string cell value
    - Drop trailing None column ถ้ามี
    """
    inp = cfg["input"]
    filepath = inp["file"]
    header_row = inp.get("header_row", 0)
    skip_rows  = inp.get("skip_rows", [])
    sheet      = inp.get("sheet") or 0

    df = pd.read_excel(
        filepath,
        sheet_name=sheet,
        header=header_row,
        skiprows=skip_rows,
    )

    # ── 1. Drop columns ที่ชื่อเป็น None ──
    df = df.loc[:, df.columns.notna()]

    # ── 2. Normalize column names ──
    #    strip \xa0 + whitespace ทั้งหน้าหลัง แล้ว UPPERCASE
    #    เพื่อให้ YAML rules (ซึ่งเขียนเป็น UPPER) match เสมอ
    df.columns = [
        re.sub(r"[\xa0\s]+", "_", str(c).strip().strip("\xa0")).upper().strip("_")
        for c in df.columns
    ]

    # ── 3. Strip whitespace + \xa0 ทุก string cell ──
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].apply(_clean_str)

    # ── 4. Drop blank rows ──
    df = df.dropna(how="all").reset_index(drop=True)

    return df


def _clean_str(val):
    if pd.isna(val):
        return val
    return re.sub(r"[\xa0\s]+", " ", str(val)).strip()
