#!/usr/bin/env python3
"""
run_dqa.py — DQA Engine Entry Point
กรมโรงงานอุตสาหกรรม (กรอ.) | DGA สพร. 5 มิติ

การใช้งาน:
  python run_dqa.py --config config/machine.yaml
  python run_dqa.py --all
  python run_dqa.py --list
"""
import argparse
import json
import sys
import os
from datetime import datetime
from pathlib import Path

# ── เพิ่ม project root เข้า Python path ──
sys.path.insert(0, str(Path(__file__).parent))

import yaml

from engine import loader, dedup, scorer, reporter
from engine.dimensions import accuracy as _acc_dim
from engine.dimensions import consistency as _con_dim
from engine.dimensions import timeliness as _tim_dim
from engine.dimensions import relevancy as _rel_dim
from engine.dimensions import availability as _ava_dim
import engine.dimensions.accuracy as acc_mod
import engine.dimensions.consistency as con_mod
import engine.dimensions.timeliness as tim_mod
import engine.dimensions.relevancy as rel_mod
import engine.dimensions.availability as ava_mod


# ══════════════════════════════════════════════════════════
# Core runner
# ══════════════════════════════════════════════════════════

def run_single(config_path: str, verbose: bool = True) -> dict:
    """รัน DQA pipeline สำหรับ 1 dataset"""

    # ── 1. โหลด config ──
    with open(config_path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)

    ds_name = cfg["dataset"].get("name", Path(config_path).stem)

    if verbose:
        print(f"\n{'═'*62}")
        print(f"  DQA Engine v2.0  |  {ds_name}")
        print(f"  Config: {config_path}")
        print(f"{'═'*62}")

    # ── 2. Load data ──
    if verbose: print("[1/5] Loading data...")
    df = loader.load(cfg)
    if verbose: print(f"      Rows: {len(df):,}  |  Columns: {len(df.columns)}")

    # ── 3. Dedup ──
    if verbose: print("[2/5] Running dedup module...")
    df_enriched, dedup_report = dedup.run(df, cfg)
    if verbose:
        st = dedup_report.get("status", "")
        nk = dedup_report.get("natural_key_columns", [])
        if st == "skipped":
            print(f"      SKIPPED — natural_key ยังไม่ได้กำหนดใน config")
        else:
            print(f"      Natural key  : {nk}")
            print(f"      Duplicate rate: {dedup_report.get('duplicate_rate', 0):.1%}  "
                  f"({dedup_report.get('true_duplicate_rows', 0):,} rows)")
            print(f"      {dedup_report.get('recommendation', '')}")

    # ── 4. Evaluate 5 dimensions ──
    if verbose: print("[3/5] Evaluating 5 DQ dimensions...")
    rules_cfg = cfg.get("rules", {})

    all_results = {
        "accuracy":    acc_mod.evaluate(df_enriched, rules_cfg.get("accuracy", {})),
        "relevancy":   rel_mod.evaluate(df_enriched, rules_cfg.get("relevancy", {}),
                                          dedup_report=dedup_report),
        "consistency": con_mod.evaluate(df_enriched, rules_cfg.get("consistency", {})),
        "timeliness":  tim_mod.evaluate(df_enriched, rules_cfg.get("timeliness", {})),
        "availability":ava_mod.evaluate(df_enriched, rules_cfg.get("availability", {})),
    }

    # ── 5. Score ──
    if verbose: print("[4/5] Aggregating scores...")
    summary = scorer.aggregate(all_results, cfg)

    # ── 6. Build report object ──
    report = {
        "meta": {
            "dataset":        ds_name,
            "dataset_id":     cfg["dataset"].get("id", ""),
            "config_file":    config_path,
            "evaluated_at":   datetime.now().isoformat(),
            "total_rows":     len(df),
            "engine_version": "2.0",
        },
        "dedup":   dedup_report,
        "summary": summary,
        "detail":  all_results,
    }

    # ── 7. Write outputs ──
    if verbose: print("[5/5] Writing outputs...")
    out_cfg = cfg.get("output", {})
    out_dir = out_cfg.get("dir", f"output/{Path(config_path).stem}")

    paths_written = []

    if out_cfg.get("json", True):
        p = reporter.write_json(report, out_dir)
        paths_written.append(p)
        if verbose: print(f"      JSON   → {p}")

    if out_cfg.get("csv_enriched", True):
        p = reporter.write_csv(df_enriched, out_dir)
        paths_written.append(p)
        if verbose: print(f"      CSV    → {p}")

    if out_cfg.get("docx", True):
        p = reporter.write_docx(report, cfg, out_dir)
        if p:
            paths_written.append(p)
            if verbose: print(f"      DOCX   → {p}")

    # ── 8. Print summary ──
    if verbose:
        _print_summary(summary, ds_name)

    return report


def _print_summary(summary: dict, name: str):
    threshold = summary.get("threshold", 0.80)
    overall   = summary["overall"]
    print(f"\n{'─'*62}")
    print(f"  SUMMARY — {name}")
    print(f"  เกณฑ์ผ่าน: {threshold:.0%}")
    print(f"{'─'*62}")
    for dim, d in summary["dimensions"].items():
        sc = d["score"]
        icon = "✅" if d["result"] == "Pass" else "❌"
        bar = "█" * int(sc * 20) + "░" * (20 - int(sc * 20))
        print(f"  {icon}  {dim:<14} {bar}  {sc:.2%}")
    print(f"{'─'*62}")
    ov_icon = "✅" if overall["result"] == "Pass" else "❌"
    print(f"  {ov_icon}  {'OVERALL':<14} {'█'*int(overall['score']*20)}{'░'*(20-int(overall['score']*20))}  {overall['score']:.2%}")
    print(f"{'─'*62}\n")


# ══════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="DQA Engine v2.0 — กรมโรงงานอุตสาหกรรม"
    )
    parser.add_argument(
        "--config", "-c",
        help="path ของ config YAML (เช่น config/machine.yaml)"
    )
    parser.add_argument(
        "--all", "-a",
        action="store_true",
        help="รันทุก config ใน config/ folder"
    )
    parser.add_argument(
        "--list", "-l",
        action="store_true",
        help="แสดงรายการ config ที่มี"
    )
    parser.add_argument(
        "--quiet", "-q",
        action="store_true",
        help="ไม่แสดง progress output"
    )
    args = parser.parse_args()

    # ── --list ──
    if args.list:
        configs = sorted(Path("config").glob("*.yaml"))
        if not configs:
            print("ไม่พบ config files ใน config/ folder")
        else:
            print(f"\nพบ {len(configs)} config files:")
            for c in configs:
                try:
                    with open(c, encoding="utf-8") as f:
                        cfg = yaml.safe_load(f)
                    ds = cfg.get("dataset", {})
                    print(f"  {c.name:<25} → {ds.get('name', '?')}")
                except Exception as e:
                    print(f"  {c.name:<25} → ERROR: {e}")
        return

    # ── --all ──
    if args.all:
        configs = sorted(Path("config").glob("*.yaml"))
        if not configs:
            print("ไม่พบ config files ใน config/ folder")
            return
        print(f"\nรัน {len(configs)} datasets...")
        all_reports = {}
        for cfg_path in configs:
            try:
                report = run_single(str(cfg_path), verbose=not args.quiet)
                all_reports[cfg_path.stem] = {
                    "overall": report["summary"]["overall"],
                    "evaluated_at": report["meta"]["evaluated_at"],
                }
            except Exception as e:
                print(f"\n❌ ERROR: {cfg_path.name} — {e}")
                import traceback; traceback.print_exc()
                all_reports[cfg_path.stem] = {"error": str(e)}

        # สรุปทุก dataset
        print(f"\n{'═'*62}")
        print("  MULTI-DATASET SUMMARY")
        print(f"{'═'*62}")
        for ds, result in all_reports.items():
            if "error" in result:
                print(f"  ❌  {ds:<20} ERROR: {result['error']}")
            else:
                ov = result["overall"]
                icon = "✅" if ov["result"] == "Pass" else "❌"
                print(f"  {icon}  {ds:<20} {ov['score']:.2%}  [{ov['result']}]")
        print(f"{'═'*62}\n")
        return

    # ── --config ──
    if args.config:
        if not os.path.exists(args.config):
            print(f"❌ ไม่พบ config file: {args.config}")
            sys.exit(1)
        run_single(args.config, verbose=not args.quiet)
        return

    parser.print_help()


if __name__ == "__main__":
    main()
