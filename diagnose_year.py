# diagnose_year.py
import pandas as pd

datasets = {
    "boiler":   ("data/input/02_ตารางที่ 2 ข้อมูลหม้อน้ำและหม้อต้ม.xlsx",  "YEAR"),
    "chemical": ("data/input/03_ตารางที่ 3 ข้อมูลสารเคมี.xlsx",            "YEAR"),
    "green":    ("data/input/04_ตารางที่4_ข้อมูลอุตสาหกรรมสีเขียว.xlsx",  "P_YEAR_A"),
}

for ds, (path, col) in datasets.items():
    df = pd.read_excel(path, header=0, skiprows=[1])
    if col in df.columns:
        vals = sorted(df[col].dropna().unique())
        print(f"{ds} | {col} | dtype={df[col].dtype} | values={vals[:5]}")
    else:
        print(f"{ds} | column '{col}' ไม่พบ | columns={list(df.columns)}")
