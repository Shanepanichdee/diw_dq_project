# verify_headers.py — รันก่อน run_dqa.py เสมอ
import pandas as pd, yaml, pathlib

checks = {
    "config/boiler.yaml":   ["REGION_ID","REGION_NAME","PROVINCE_ID","PROVINCE_NAME","YEAR","FAC_POT","MAC_MAX_STREAM_PROD"],
    "config/chemical.yaml": ["PROVINCE_ID","PROVINCE_NAME","YEAR","FAC_CHEMICAL","CHEMICAL_USE","CHEMICAL_STORAGE","CHEMICAL_RGT"],
    "config/green.yaml":    ["P_YEAR_A","GI_LEVEL","GI_APPROVE","DATE_APPROVE","END_APPROVE","FID","DISPFACREG"],
}

for cfg_path, expected_cols in checks.items():
    cfg = yaml.safe_load(open(cfg_path, encoding="utf-8"))
    excel_path = cfg["input"]["file"]
    df = pd.read_excel(excel_path, header=0, skiprows=[1], nrows=0)
    actual = list(df.columns)
    missing = [c for c in expected_cols if c not in actual]
    extra   = [c for c in actual if c not in expected_cols]
    status  = "✅ OK" if not missing else "❌ MISSING"
    print(f"{status}  {cfg_path}")
    if missing: print(f"     Missing in Excel : {missing}")
    if extra:   print(f"     Extra in Excel   : {extra}")
