"""Module 2b: Auto-write parsed reservoir, rainfall, level, and WRASB forecast data into Excel as pure numbers.

Replaces manual copy-paste into:
1. `NanhuaEvent.xlsx` (event sheet: operation + TWC rain + CODIS rain + Guanshan water level)
2. `5.繪圖/南化水庫觀測與預測雨量比對.xlsx` (`南化水庫預報雨量` sheet: WRASB 72h forecast alignment)
"""
from __future__ import annotations

import argparse
import csv
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

from .config import BASE_DIR, DATA_DIR, OUTPUT_DIR, PLOT_REF_DIR
from .etl import (
    _to_float,
    _to_rain_float,
    parse_codis_rainfall,
    parse_twc_rainfall,
    parse_water_levels,
    read_spreadsheetml,
)


def _num(val: Any) -> float | None:
    """Ensure value is written to Excel as a pure float (never a numeric string)."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    return float(val)


def _parse_full_operation_for_excel(op_dir: Path, start_date: str, end_date: str) -> pd.DataFrame:
    """Parse all 12 operation columns from daily operation reports for NanhuaEvent.xlsx."""
    records: list[dict[str, Any]] = []
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")

    while cur <= end:
        fname = f"南化水庫運轉日報表_{cur.year}年{cur.month:02d}月{cur.day:02d}日.xls"
        fpath = op_dir / fname
        if not fpath.exists():
            raise FileNotFoundError(f"Missing daily operation report: {fpath}")
        rows = next(iter(read_spreadsheetml(fpath).values()))
        date_str = cur.strftime("%Y-%m-%d")

        for r in rows:
            if not r:
                continue
            hr = _to_float(r[0])
            if hr is None or not (1 <= hr <= 24) or hr != int(hr) or len(r) < 13:
                continue
            hr_int = int(hr)
            dt = datetime.strptime(date_str, "%Y-%m-%d") + timedelta(hours=hr_int)
            records.append(
                {
                    "時間": dt,
                    "日期": date_str if hr_int == 1 else None,
                    "小時": hr_int,
                    "平均水位": _to_float(r[1]),
                    "容量": _to_float(r[2]),
                    "越域引水量": _to_float(r[3]) or 0.0,
                    "集水區": _to_float(r[4]) or 0.0,
                    "合計進水量": _to_float(r[5]) or 0.0,
                    "自來水量": _to_float(r[6]) or 0.0,
                    "茅埔取水": _to_float(r[7]) or 0.0,
                    "河道放水量": _to_float(r[8]) or 0.0,
                    "緊急放水量": _to_float(r[9]) or 0.0,
                    "溢洪量": _to_float(r[10]) or 0.0,
                    "防淤排砂量": _to_float(r[11]) or 0.0,
                    "合計放水量": _to_float(r[12]) or 0.0,
                }
            )
        cur += timedelta(days=1)

    return pd.DataFrame(records).sort_values("時間").reset_index(drop=True)


def write_nanhua_event_xlsx(
    start_date: str,
    end_date: str,
    event_sheet_name: str = "2026-0822低壓帶及西南風",
    src_xlsx: Path | None = None,
    dst_xlsx: Path | None = None,
    template_sheet: str = "2026-0822低壓帶及西南風",
) -> Path:
    """Write operation, TWC/CODIS rainfall, and Guanshan water level as pure numbers into NanhuaEvent.xlsx."""
    src = src_xlsx or (BASE_DIR / "NanhuaEvent.xlsx")
    dst = dst_xlsx or (OUTPUT_DIR / "NanhuaEvent_auto.xlsx")
    dst.parent.mkdir(parents=True, exist_ok=True)

    df_op = _parse_full_operation_for_excel(DATA_DIR / "水庫運轉", start_date, end_date)
    df_twc = parse_twc_rainfall(DATA_DIR / "雨量")
    df_codis = parse_codis_rainfall(DATA_DIR / "雨量", start_date, end_date)
    df_wl = parse_water_levels(DATA_DIR / "水位")

    df = df_op.merge(df_twc, on="時間", how="left")
    df = df.merge(df_codis, on="時間", how="left")
    df = df.merge(df_wl[["時間", "關山水位"]], on="時間", how="left")

    wb = openpyxl.load_workbook(src)
    if event_sheet_name in wb.sheetnames:
        ws = wb[event_sheet_name]
    else:
        base_ws = wb[template_sheet] if template_sheet in wb.sheetnames else wb.active
        ws = wb.copy_worksheet(base_ws)
        ws.title = event_sheet_name

    # Write hourly rows starting at Row 7 with strict numeric types
    for idx, row in df.iterrows():
        r_idx = 7 + int(idx)
        if row["日期"] is not None:
            ws.cell(r_idx, 1, row["日期"])
        ws.cell(r_idx, 2, int(row["小時"]))

        numeric_map = {
            3: row["平均水位"],
            4: row["容量"],
            5: row["越域引水量"],
            6: row["集水區"],
            7: row["合計進水量"],
            8: row["自來水量"],
            9: row["茅埔取水"],
            10: row["河道放水量"],
            11: row["緊急放水量"],
            12: row["溢洪量"],
            13: row["防淤排砂量"],
            14: row["合計放水量"],
            15: _to_rain_float(row.get("平坑")),
            16: _to_rain_float(row.get("大條埔")),
            17: _to_rain_float(row.get("大竹坑")),
            18: _to_rain_float(row.get("南化大壩")),
            23: _to_rain_float(row.get("CWB_甲仙")),
            24: _to_rain_float(row.get("CWB_表湖")),
            25: _to_rain_float(row.get("CWB_北寮")),
            26: _to_rain_float(row.get("CWB_菜瓜坪")),
            30: row.get("關山水位"),
        }
        for col_idx, val in numeric_map.items():
            num_val = _num(val)
            cell = ws.cell(r_idx, col_idx, num_val)
            if num_val is not None and cell.number_format == "@":
                cell.number_format = "0.00"

    wb.save(dst)
    return dst


def load_wrasb_series(wrasb_csv: Path) -> list[tuple[datetime, float]]:
    """Read WRASB reservoir forecast CSV (time, rain_mm) sorted chronologically."""
    rows: list[tuple[datetime, float]] = []
    with open(wrasb_csv, encoding="utf-8-sig", newline="") as f:
        for r in csv.reader(f):
            if len(r) < 2 or not r[0].strip() or not r[1].strip():
                continue
            try:
                dt = datetime.strptime(r[0].strip(), "%Y/%m/%d %H:%M")
                val = float(r[1].strip())
                rows.append((dt, val))
            except ValueError:
                continue
    rows.sort(key=lambda x: x[0])
    return rows


def write_rainfall_comparison_xlsx(
    wrasb_csv: Path,
    src_xlsx: Path | None = None,
    dst_xlsx: Path | None = None,
) -> Path:
    """Align WRASB 72h forecast CSV by timestamp into `南化水庫預報雨量` as pure numbers."""
    src = src_xlsx or (PLOT_REF_DIR / "南化水庫觀測與預測雨量比對.xlsx")
    dst = dst_xlsx or (OUTPUT_DIR / "南化水庫觀測與預測雨量比對_auto.xlsx")
    dst.parent.mkdir(parents=True, exist_ok=True)

    series = load_wrasb_series(wrasb_csv)
    if not series:
        raise ValueError(f"No forecast rows found in {wrasb_csv}")

    init_dt = series[0][0]
    vals_72 = [v for _, v in series[:72]]
    total_72 = round(sum(vals_72), 1)
    total_6 = round(sum(vals_72[:6]), 1)

    wb = openpyxl.load_workbook(src)
    ws = wb["南化水庫預報雨量"]

    # Find matching row by Col A timestamp, or append new row at bottom
    target_row = None
    for r in range(2, ws.max_row + 1):
        cell_dt = ws.cell(r, 1).value
        if isinstance(cell_dt, datetime) and cell_dt == init_dt:
            target_row = r
            break
    if target_row is None:
        target_row = ws.max_row + 1
        c_dt = ws.cell(target_row, 1, init_dt)
        c_dt.number_format = "m/d/yyyy h:mm"

    ws.cell(target_row, 2, float(total_72)).number_format = "0.0"
    ws.cell(target_row, 3, float(total_6)).number_format = "0.0"
    for idx, val in enumerate(vals_72):
        c = ws.cell(target_row, 4 + idx, float(round(val, 1)))
        c.number_format = "0.0"

    wb.save(dst)
    return dst


def main() -> int:
    parser = argparse.ArgumentParser(description="Write ETL & WRASB data into Excel workbooks as pure numbers.")
    parser.add_argument("--start", default="2026-08-21", help="Event start date (YYYY-MM-DD)")
    parser.add_argument("--end", default="2026-08-26", help="Event end date (YYYY-MM-DD)")
    parser.add_argument("--sheet", default="2026-0822低壓帶及西南風", help="Target sheet name in NanhuaEvent.xlsx")
    parser.add_argument("--wrasb-csv", type=Path, default=None, help="Optional WRASB CSV to write into comparison xlsx")
    args = parser.parse_args()

    out_event = write_nanhua_event_xlsx(args.start, args.end, event_sheet_name=args.sheet)
    print(f"Generated NanhuaEvent workbook: {out_event}")
    if args.wrasb_csv is not None and args.wrasb_csv.exists():
        out_cmp = write_rainfall_comparison_xlsx(args.wrasb_csv)
        print(f"Generated comparison workbook: {out_cmp}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
