"""Single entry point to run Module 1 (auto-download if missing), 2 (ETL), 3 (Charts), and 4 (Report)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

# Allow running as `python auto_report/run_all.py` from workspace root
if __package__ is None:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd

from auto_report.build_template import BASE_REPORT_PATH, build_base_report_docx, build_report_template
from auto_report.charts import generate_all_charts
from auto_report.config import DATA_DIR, EVENT_END, EVENT_START, OUTPUT_DIR, PLOT_REF_DIR, TANK_DIR
from auto_report.crawler.codis_rain import download_codis_rainfall
from auto_report.crawler.nanhua_web import download_nanhua_reports
from auto_report.etl import (
    build_event_dataset,
    detect_event_date_range,
    export_outputs,
    has_all_daily_op_files,
    load_rainfall_comparison,
    validate_against_reference,
)
from auto_report.pptx_extract import extract_all_briefing_figures
from auto_report.report_builder import build_report
from auto_report.stats import compute_event_summary, export_event_summary
from auto_report.tank_runner import run_tank_model


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run Nanhua Reservoir flood event ETL, chart generation, and Word/PDF report."
    )
    parser.add_argument("--start", default=None, help="Event start date (YYYY-MM-DD). Omit to auto-detect.")
    parser.add_argument("--end", default=None, help="Event end date (YYYY-MM-DD). Omit to auto-detect.")
    parser.add_argument("--event-name", default=None, help="Optional custom event name for report title/captions.")
    parser.add_argument(
        "--no-auto-download",
        action="store_true",
        help="Do not automatically run Module 1 crawlers if requested dates are missing from 2.資料/.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    auto_start, auto_end = detect_event_date_range()
    start_date = args.start or auto_start
    end_date = args.end or auto_end
    mode = "CLI override" if (args.start or args.end) else "auto-detected from 2.資料/水庫運轉/"
    print(f"Event date range: {start_date} ~ {end_date} ({mode})")

    report_dir = OUTPUT_DIR / f"{start_date}_{end_date}"
    figures_dir = report_dir / "figures"
    report_dir.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)
    (OUTPUT_DIR / ".last_report_dir.txt").write_text(str(report_dir), encoding="utf-8")
    print(f"Report folder: {report_dir}\n")

    data_dir = DATA_DIR
    if not has_all_daily_op_files(DATA_DIR / "水庫運轉", start_date, end_date):
        if args.no_auto_download:
            raise FileNotFoundError(
                f"2.資料/水庫運轉/ 缺少 {start_date} ~ {end_date} 之日報表，且已停用自動下載。"
            )
        event_data_dir = report_dir / "raw_data"
        if not has_all_daily_op_files(event_data_dir / "水庫運轉", start_date, end_date):
            print(
                f"[0/6] 2.資料/ 缺少 {start_date} ~ {end_date} 之日報表，"
                f"自動啟動模組 1 下載至 {event_data_dir} ..."
            )
            download_nanhua_reports(start_date, end_date, event_data_dir)
            download_codis_rainfall(start_date, end_date, event_data_dir)
        else:
            print(f"[0/6] 使用已快取之自動下載資料: {event_data_dir}")
        data_dir = event_data_dir

    print(f"[1/6] Running Module 2 (ETL) on {data_dir} ...")
    df_op, df_stations = build_event_dataset(
        start_date=start_date,
        end_date=end_date,
        data_dir=data_dir,
    )
    out_csv, coord_dat = export_outputs(df_op, df_stations, out_dir=report_dir)
    print(f"  Exported: {out_csv} ({len(df_op)} rows)")
    print(f"  Exported: {coord_dat} ({len(df_stations)} stations)")

    print("\n[2/6] Validating ETL against 5.繪圖/output.csv & coordinates.dat ...")
    if (
        data_dir == DATA_DIR
        and start_date == EVENT_START
        and end_date == EVENT_END
        and (PLOT_REF_DIR / "output.csv").exists()
        and (PLOT_REF_DIR / "coordinates.dat").exists()
    ):
        val = validate_against_reference(df_op, df_stations)
        print(f"  Rows: ETL={val['etl_rows']}, Ref={val['ref_rows']}, Matched={val['matched_rows']}")
        for col, diff in val["max_col_diffs"].items():
            print(f"  Max diff [{col}]: {diff:.4f}")
        for st, diff in val["station_rain_diffs"].items():
            print(f"  Max diff [Station {st}]: {diff:.2f} mm")
    else:
        print("  Skipped (custom date range or auto-downloaded event data).")

    print("\n[2.5/6] Running Tank Model (RTCalIniS.exe) ...")
    if data_dir == DATA_DIR and start_date == EVENT_START and end_date == EVENT_END:
        tank_csv = TANK_DIR / "outflow.csv"
        print(f"  Using reference Tank Model output: {tank_csv}")
    else:
        tank_csv = run_tank_model(df_op, report_dir)
        print(f"  Simulated Tank Model output: {tank_csv}")

    print("\n[3/6] Running Module 3 (Chart Generation) ...")
    df_rain_cmp = load_rainfall_comparison()
    figs = generate_all_charts(
        df_op,
        df_stations,
        df_rain_cmp,
        figures_dir=figures_dir,
        start_date=start_date,
        end_date=end_date,
        tank_outflow_csv=tank_csv,
    )
    for p in figs:
        print(f"  Generated: {p}")

    print("\n[4/6] Running Module 4a/4b (PPTX Extract & Event Stats) ...")
    t_start = pd.to_datetime(df_op["時間"]).min()
    t_end = pd.to_datetime(df_op["時間"]).max()
    if t_end >= pd.Timestamp("2026-08-21 01:00:00") and t_start <= pd.Timestamp("2026-08-27 00:00:00"):
        pptx_figs = extract_all_briefing_figures(out_dir=figures_dir)
        for p in pptx_figs:
            print(f"  Extracted: {p}")
    else:
        print("  Skipped PPTX extraction (no briefing PPTX for this custom date range).")

    summary = compute_event_summary(
        df_op=df_op,
        start_date=start_date,
        end_date=end_date,
        data_dir=data_dir,
        event_name=args.event_name,
        tank_outflow_csv=tank_csv,
    )
    summary_path = export_event_summary(summary, out_dir=report_dir)
    print(f"  Exported: {summary_path}")

    print("\n[5/6] Running Module 4c (Build Jinja2 Report Template) ...")
    build_base_report_docx(BASE_REPORT_PATH)
    tpl_path = build_report_template(BASE_REPORT_PATH)
    print(f"  Template: {tpl_path}")

    print("\n[6/6] Running Module 4d (Render DOCX & Export PDF) ...")
    docx_name = f"防汛檢討報告_{start_date}_{end_date}.docx"
    pdf_name = f"防汛檢討報告_{start_date}_{end_date}.pdf"
    docx_path, pdf_path = build_report(
        summary=summary,
        template_path=tpl_path,
        figures_dir=figures_dir,
        out_dir=report_dir,
        docx_name=docx_name,
        pdf_name=pdf_name,
    )
    print(f"  Generated DOCX: {docx_path} ({docx_path.stat().st_size} bytes)")
    if pdf_path is not None:
        print(f"  Generated PDF:  {pdf_path} ({pdf_path.stat().st_size} bytes)")
    else:
        print("  WARNING: PDF export via Word COM failed or timed out.")

    print("\nDone!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
