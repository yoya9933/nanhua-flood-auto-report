"""Single entry point to run Module 2 (ETL), Module 3 (Charts), and Module 4 (Report)."""
from __future__ import annotations

import sys
from pathlib import Path

# Allow running as `python auto_report/run_all.py` from workspace root
if __package__ is None:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from auto_report.build_template import build_report_template
from auto_report.charts import generate_all_charts
from auto_report.etl import (
    build_event_dataset,
    export_outputs,
    load_rainfall_comparison,
    validate_against_reference,
)
from auto_report.pptx_extract import extract_all_briefing_figures
from auto_report.report_builder import build_report
from auto_report.stats import compute_event_summary, export_event_summary


def main() -> int:
    print("[1/6] Running Module 2 (ETL) on 2.資料/ ...")
    df_op, df_stations = build_event_dataset()
    out_csv, coord_dat = export_outputs(df_op, df_stations)
    print(f"  Exported: {out_csv} ({len(df_op)} rows)")
    print(f"  Exported: {coord_dat} ({len(df_stations)} stations)")

    print("\n[2/6] Validating ETL against 5.繪圖/output.csv & coordinates.dat ...")
    val = validate_against_reference(df_op, df_stations)
    print(f"  Rows: ETL={val['etl_rows']}, Ref={val['ref_rows']}, Matched={val['matched_rows']}")
    for col, diff in val["max_col_diffs"].items():
        print(f"  Max diff [{col}]: {diff:.4f}")
    for st, diff in val["station_rain_diffs"].items():
        print(f"  Max diff [Station {st}]: {diff:.2f} mm")

    print("\n[3/6] Running Module 3 (Chart Generation) ...")
    df_rain_cmp = load_rainfall_comparison()
    figs = generate_all_charts(df_op, df_stations, df_rain_cmp)
    for p in figs:
        print(f"  Generated: {p}")

    print("\n[4/6] Running Module 4a/4b (PPTX Extract & Event Stats) ...")
    pptx_figs = extract_all_briefing_figures()
    for p in pptx_figs:
        print(f"  Extracted: {p}")
    summary = compute_event_summary(df_op)
    summary_path = export_event_summary(summary)
    print(f"  Exported: {summary_path}")

    print("\n[5/6] Running Module 4c (Build Jinja2 Report Template) ...")
    tpl_path = build_report_template()
    print(f"  Template: {tpl_path}")

    print("\n[6/6] Running Module 4d (Render DOCX & Export PDF) ...")
    docx_path, pdf_path = build_report(summary=summary, template_path=tpl_path)
    print(f"  Generated DOCX: {docx_path} ({docx_path.stat().st_size} bytes)")
    if pdf_path is not None:
        print(f"  Generated PDF:  {pdf_path} ({pdf_path.stat().st_size} bytes)")
    else:
        print("  WARNING: PDF export via Word COM failed or timed out.")

    print("\nDone!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
