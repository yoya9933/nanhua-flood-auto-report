"""Single entry point to run Module 2 (ETL), Module 3 (Charts), and Module 4 (Report)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

# Allow running as `python auto_report/run_all.py` from workspace root
if __package__ is None:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from auto_report.build_template import build_report_template
from auto_report.charts import generate_all_charts
from auto_report.config import PLOT_REF_DIR
from auto_report.etl import (
    build_event_dataset,
    detect_event_date_range,
    export_outputs,
    load_rainfall_comparison,
    validate_against_reference,
)
from auto_report.pptx_extract import extract_all_briefing_figures
from auto_report.report_builder import build_report
from auto_report.stats import compute_event_summary, export_event_summary


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run Nanhua Reservoir flood event ETL, chart generation, and Word/PDF report."
    )
    parser.add_argument("--start", default=None, help="Event start date (YYYY-MM-DD). Omit to auto-detect.")
    parser.add_argument("--end", default=None, help="Event end date (YYYY-MM-DD). Omit to auto-detect.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    auto_start, auto_end = detect_event_date_range()
    start_date = args.start or auto_start
    end_date = args.end or auto_end
    mode = "CLI override" if (args.start or args.end) else "auto-detected from 2.資料/水庫運轉/"
    print(f"Event date range: {start_date} ~ {end_date} ({mode})\n")

    print("[1/6] Running Module 2 (ETL) on 2.資料/ ...")
    df_op, df_stations = build_event_dataset(start_date=start_date, end_date=end_date)
    out_csv, coord_dat = export_outputs(df_op, df_stations)
    print(f"  Exported: {out_csv} ({len(df_op)} rows)")
    print(f"  Exported: {coord_dat} ({len(df_stations)} stations)")

    print("\n[2/6] Validating ETL against 5.繪圖/output.csv & coordinates.dat ...")
    if (PLOT_REF_DIR / "output.csv").exists() and (PLOT_REF_DIR / "coordinates.dat").exists():
        val = validate_against_reference(df_op, df_stations)
        print(f"  Rows: ETL={val['etl_rows']}, Ref={val['ref_rows']}, Matched={val['matched_rows']}")
        for col, diff in val["max_col_diffs"].items():
            print(f"  Max diff [{col}]: {diff:.4f}")
        for st, diff in val["station_rain_diffs"].items():
            print(f"  Max diff [Station {st}]: {diff:.2f} mm")
    else:
        print("  Skipped (no 5.繪圖/output.csv reference found for this event).")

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
