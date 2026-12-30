"""Module 2: ETL for Nanhua Reservoir raw daily reports, CODIS CSVs, and forecast comparison."""
from __future__ import annotations

import csv
import re
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from .config import (
    CODIS_STATIONS,
    DATA_DIR,
    EVENT_END,
    EVENT_START,
    OUTPUT_DIR,
    PLOT_REF_DIR,
    SPATIAL_STATIONS,
    THIESSEN_WEIGHTS,
)

SS_NS = "urn:schemas-microsoft-com:office:spreadsheet"
NS = {"ss": SS_NS}


def _to_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).strip()
    if s in ("", "-", "--", "T", "X", "x", "NA", "nan", "None"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _to_rain_float(val: Any) -> float:
    """Convert rainfall string to float, treating trace/missing markers as 0.0."""
    v = _to_float(val)
    return 0.0 if v is None else v


def read_spreadsheetml(path: Path) -> dict[str, list[list[str]]]:
    """Parse Excel 2003 XML (SpreadsheetML) into {sheet_name: rows_of_strings}.

    Handles leading `<meta ...>` tags and `ss:Index` attributes on rows/cells.
    """
    raw = path.read_bytes()
    idx = raw.find(b"<?xml")
    if idx > 0:
        raw = raw[idx:]
    root = ET.fromstring(raw)

    sheets: dict[str, list[list[str]]] = {}
    for ws in root.findall("ss:Worksheet", NS):
        name = ws.attrib.get(f"{{{SS_NS}}}Name", "Sheet")
        table = ws.find("ss:Table", NS)
        if table is None:
            sheets[name] = []
            continue

        rows_out: list[list[str]] = []
        for row_el in table.findall("ss:Row", NS):
            row_idx_attr = row_el.attrib.get(f"{{{SS_NS}}}Index")
            if row_idx_attr is not None:
                target_r = int(row_idx_attr) - 1
                while len(rows_out) < target_r:
                    rows_out.append([])

            row_vals: list[str] = []
            for cell_el in row_el.findall("ss:Cell", NS):
                col_idx_attr = cell_el.attrib.get(f"{{{SS_NS}}}Index")
                if col_idx_attr is not None:
                    target_c = int(col_idx_attr) - 1
                    while len(row_vals) < target_c:
                        row_vals.append("")
                data_el = cell_el.find("ss:Data", NS)
                text = data_el.text if (data_el is not None and data_el.text is not None) else ""
                row_vals.append(text.strip())
            rows_out.append(row_vals)
        sheets[name] = rows_out
    return sheets


def _hour_to_dt(date_str: str, hour: int) -> datetime:
    """Convert (YYYY-MM-DD, hour 1..24) to datetime (hour 24 -> next day 00:00)."""
    base = datetime.strptime(date_str, "%Y-%m-%d")
    return base + timedelta(hours=hour)


def parse_reservoir_operation(op_dir: Path, start_date: str, end_date: str) -> pd.DataFrame:
    """Parse daily Nanhua Reservoir operation reports (南化水庫運轉日報表_YYYY年MM月DD日.xls)."""
    records: list[dict[str, Any]] = []
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")

    while cur <= end:
        fname = f"南化水庫運轉日報表_{cur.year}年{cur.month:02d}月{cur.day:02d}日.xls"
        fpath = op_dir / fname
        if not fpath.exists():
            raise FileNotFoundError(f"Missing daily operation report: {fpath}")

        sheets = read_spreadsheetml(fpath)
        rows = next(iter(sheets.values()))
        date_str = cur.strftime("%Y-%m-%d")

        for r in rows:
            if not r:
                continue
            hr = _to_float(r[0])
            if hr is None or not (1 <= hr <= 24) or hr != int(hr):
                continue
            if len(r) < 13:
                continue
            hr_int = int(hr)
            dt = _hour_to_dt(date_str, hr_int)
            water_level = _to_float(r[1])
            storage = _to_float(r[2])
            inflow_total = _to_float(r[5]) or 0.0
            tap_water = _to_float(r[6]) or 0.0
            maopu_water = _to_float(r[7]) or 0.0
            spillway = _to_float(r[10]) or 0.0
            silt_flushing = _to_float(r[11]) or 0.0
            outflow_total = _to_float(r[12])
            if outflow_total is None:
                outflow_total = tap_water + maopu_water + spillway + silt_flushing

            intake = tap_water + maopu_water
            records.append(
                {
                    "時間": dt,
                    "起始水位(M)": water_level,
                    "起始蓄水(MCM)": storage,
                    "水庫進水流量(cms)": inflow_total,
                    "水庫總放水量(cms)": outflow_total,
                    "溢洪道放水量(cms)": spillway,
                    "防淤隧道放水量(cms)": silt_flushing,
                    "取水口取水量(cms)": round(intake, 4),
                    "取水口取水+防淤隧道放水量(cms)": round(intake + silt_flushing, 4),
                }
            )
        cur += timedelta(days=1)

    return pd.DataFrame(records).sort_values("時間").reset_index(drop=True)


def parse_twc_rainfall(rain_dir: Path) -> pd.DataFrame:
    """Parse batch TWC rainfall report (雨量站批次日報表_*.xls) for 平坑, 大條埔, 大竹坑, 南化大壩."""
    files = sorted(rain_dir.glob("雨量站批次日報表*.xls"))
    if not files:
        raise FileNotFoundError(f"No 雨量站批次日報表*.xls found in {rain_dir}")

    records: list[dict[str, Any]] = []
    for fpath in files:
        sheets = read_spreadsheetml(fpath)
        for sheet_name, rows in sheets.items():
            # Sheet name is YYYY-MM-DD
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", sheet_name):
                continue
            for r in rows:
                if not r:
                    continue
                hr = _to_float(r[0])
                if hr is None or not (1 <= hr <= 24) or hr != int(hr):
                    continue
                dt = _hour_to_dt(sheet_name, int(hr))
                records.append(
                    {
                        "時間": dt,
                        "平坑": _to_rain_float(r[1]) if len(r) > 1 else 0.0,
                        "大條埔": _to_rain_float(r[2]) if len(r) > 2 else 0.0,
                        "大竹坑": _to_rain_float(r[3]) if len(r) > 3 else 0.0,
                        "南化大壩": _to_rain_float(r[4]) if len(r) > 4 else 0.0,
                    }
                )
    return pd.DataFrame(records).drop_duplicates("時間").sort_values("時間").reset_index(drop=True)


def parse_codis_rainfall(rain_dir: Path, start_date: str, end_date: str) -> pd.DataFrame:
    """Parse daily CODIS station CSVs (C2V250, C0M850, C0O830, C1M400)."""
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    station_dfs: list[pd.DataFrame] = []

    for prefix, col_name in CODIS_STATIONS.items():
        recs: list[dict[str, Any]] = []
        d = cur
        while d <= end:
            date_str = d.strftime("%Y-%m-%d")
            fpath = rain_dir / f"{prefix}-{date_str}.csv"
            if not fpath.exists():
                alt = rain_dir.parent / "rain" / f"{prefix}-{date_str}.csv"
                if alt.exists():
                    fpath = alt
            if fpath.exists():
                with open(fpath, encoding="utf-8-sig", newline="") as f:
                    reader = list(csv.reader(f))
                if len(reader) >= 3:
                    # Row 1 has English headers: ObsTime, ..., Precp
                    headers = [h.strip() for h in reader[1]]
                    obs_idx = headers.index("ObsTime") if "ObsTime" in headers else 0
                    precp_idx = headers.index("Precp") if "Precp" in headers else -1
                    for r in reader[2:]:
                        if not r or obs_idx >= len(r):
                            continue
                        hr = _to_float(r[obs_idx])
                        if hr is None or not (1 <= hr <= 24):
                            continue
                        val = _to_rain_float(r[precp_idx]) if (0 <= precp_idx < len(r)) else 0.0
                        recs.append({"時間": _hour_to_dt(date_str, int(hr)), col_name: val})
            d += timedelta(days=1)
        if recs:
            station_dfs.append(pd.DataFrame(recs).drop_duplicates("時間"))

    if not station_dfs:
        return pd.DataFrame(columns=["時間", *CODIS_STATIONS.values()])

    merged = station_dfs[0]
    for sdf in station_dfs[1:]:
        merged = pd.merge(merged, sdf, on="時間", how="outer")
    return merged.sort_values("時間").reset_index(drop=True)


def parse_water_levels(wl_dir: Path) -> pd.DataFrame:
    """Parse water level batch report (水位站批次日報表_*.xls) for 關山 and 北寮."""
    files = sorted(wl_dir.glob("水位站批次日報表*.xls"))
    if not files:
        return pd.DataFrame(columns=["時間", "關山水位", "北寮橋"])

    records: list[dict[str, Any]] = []
    for fpath in files:
        sheets = read_spreadsheetml(fpath)
        for sheet_name, rows in sheets.items():
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", sheet_name):
                continue
            for r in rows:
                if not r:
                    continue
                hr = _to_float(r[0])
                if hr is None or not (1 <= hr <= 24) or hr != int(hr):
                    continue
                dt = _hour_to_dt(sheet_name, int(hr))
                records.append(
                    {
                        "時間": dt,
                        "關山水位": _to_float(r[1]) if len(r) > 1 else None,
                        "北寮橋": _to_float(r[4]) if len(r) > 4 else None,
                    }
                )
    return pd.DataFrame(records).drop_duplicates("時間").sort_values("時間").reset_index(drop=True)


def parse_turbidity(turb_dir: Path) -> pd.DataFrame:
    """Parse turbidity batch report (濁度資料批次報表_*.xls)."""
    files = sorted(turb_dir.glob("濁度資料批次報表*.xls"))
    if not files:
        return pd.DataFrame(columns=["時間", "151m(NTU)", "161m(NTU)", "171m(NTU)"])

    records: list[dict[str, Any]] = []
    for fpath in files:
        sheets = read_spreadsheetml(fpath)
        for sheet_name, rows in sheets.items():
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", sheet_name):
                continue
            for r in rows:
                if not r:
                    continue
                hr = _to_float(r[0])
                if hr is None or not (1 <= hr <= 24) or hr != int(hr):
                    continue
                dt = _hour_to_dt(sheet_name, int(hr))
                records.append(
                    {
                        "時間": dt,
                        "151m(NTU)": round(_to_float(r[2]), 2) if len(r) > 2 and _to_float(r[2]) is not None else None,
                        "161m(NTU)": round(_to_float(r[3]), 2) if len(r) > 3 and _to_float(r[3]) is not None else None,
                        "171m(NTU)": round(_to_float(r[4]), 2) if len(r) > 4 and _to_float(r[4]) is not None else None,
                    }
                )
    return pd.DataFrame(records).drop_duplicates("時間").sort_values("時間").reset_index(drop=True)


def parse_sediment_hourly(sed_dir: Path) -> pd.DataFrame:
    """Parse 10-min sediment concentration XLS files and keep on-the-hour (:00) readings."""
    mapping = {
        "防淤隧道出口": "防淤濃度濃度",
        "H13 浮台站": "H13濃度",
        "B09 關山站": "關山九號橋濃度",
    }
    dfs: list[pd.DataFrame] = []
    for prefix, col_name in mapping.items():
        matches = sorted(sed_dir.glob(f"{prefix}*.xls"))
        if not matches:
            continue
        sheets = read_spreadsheetml(matches[0])
        rows = next(iter(sheets.values()))
        recs: list[dict[str, Any]] = []
        for r in rows[1:]:
            if len(r) < 2 or not r[0]:
                continue
            try:
                dt = datetime.strptime(r[0], "%Y/%m/%d %H:%M")
            except ValueError:
                continue
            if dt.minute == 0:
                recs.append({"時間": dt, col_name: _to_float(r[1])})
        if recs:
            dfs.append(pd.DataFrame(recs).drop_duplicates("時間"))

    if not dfs:
        return pd.DataFrame(columns=["時間", "防淤濃度濃度", "H13濃度", "關山九號橋濃度"])
    out = dfs[0]
    for d in dfs[1:]:
        out = pd.merge(out, d, on="時間", how="outer")
    return out.sort_values("時間").reset_index(drop=True)


def has_all_daily_op_files(op_dir: Path, start_date: str, end_date: str) -> bool:
    """Return True if every day in [start_date, end_date] has a daily operation report."""
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    if cur > end or not op_dir.exists():
        return False
    while cur <= end:
        fname = f"南化水庫運轉日報表_{cur.year}年{cur.month:02d}月{cur.day:02d}日.xls"
        if not (op_dir / fname).exists():
            return False
        cur += timedelta(days=1)
    return True


def detect_event_date_range(op_dir: Path | None = None) -> tuple[str, str]:
    """Scan daily operation reports (南化水庫運轉日報表_YYYY年MM月DD日.xls) for min/max dates."""
    target_dir = op_dir or (DATA_DIR / "水庫運轉")
    dates: list[str] = []
    if target_dir.exists():
        for fpath in target_dir.glob("南化水庫運轉日報表_*.xls"):
            m = re.search(r"(\d{4})年(\d{2})月(\d{2})日", fpath.name)
            if m:
                dates.append(f"{m.group(1)}-{m.group(2)}-{m.group(3)}")
    if not dates:
        return EVENT_START, EVENT_END
    return min(dates), max(dates)


def build_event_dataset(
    start_date: str | None = None,
    end_date: str | None = None,
    data_dir: Path | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Run full ETL on `data_dir` (default 2.資料/) and return (df_output, df_stations_total)."""
    base_data = data_dir or DATA_DIR
    auto_start, auto_end = detect_event_date_range(base_data / "水庫運轉")
    start_date = start_date or auto_start
    end_date = end_date or auto_end
    df_op = parse_reservoir_operation(base_data / "水庫運轉", start_date, end_date)
    df_twc = parse_twc_rainfall(base_data / "雨量")
    df_codis = parse_codis_rainfall(base_data / "雨量", start_date, end_date)
    df_rain = pd.merge(df_twc, df_codis, on="時間", how="outer").sort_values("時間")

    # Compute Thiessen-weighted hourly catchment average rainfall
    avg_rain = np.zeros(len(df_rain), dtype=float)
    for st_key, w in THIESSEN_WEIGHTS.items():
        if st_key in df_rain.columns and w > 0:
            avg_rain += df_rain[st_key].fillna(0.0).to_numpy() * w
    df_rain["集水區平均雨量(mm)"] = avg_rain

    df_wl = parse_water_levels(base_data / "水位")
    df_turb = parse_turbidity(base_data / "濁度")
    df_sed = parse_sediment_hourly(base_data / "含砂濃度")

    df = df_op.merge(df_rain, on="時間", how="left")
    df = df.merge(df_wl, on="時間", how="left")
    df = df.merge(df_turb, on="時間", how="left")
    df = df.merge(df_sed, on="時間", how="left")

    # Station totals for Fig 3-1 (over the event window)
    st_rows = []
    for st in SPATIAL_STATIONS:
        key = st["key"]
        total_mm = float(df[key].fillna(0.0).sum()) if key in df.columns else 0.0
        st_rows.append(
            {
                "lon": st["lon"],
                "lat": st["lat"],
                "name": st["name"],
                "total_rain_mm": round(total_mm, 2),
            }
        )
    df_stations = pd.DataFrame(st_rows)
    return df, df_stations


def export_outputs(
    df: pd.DataFrame,
    df_stations: pd.DataFrame,
    out_dir: Path | None = None,
) -> tuple[Path, Path]:
    """Export output.csv and coordinates.dat into `out_dir` (default auto_report/output/)."""
    target_dir = out_dir or OUTPUT_DIR
    target_dir.mkdir(parents=True, exist_ok=True)

    out_csv = target_dir / "output.csv"
    export_cols = [
        "時間",
        "起始水位(M)",
        "起始蓄水(MCM)",
        "水庫進水流量(cms)",
        "水庫總放水量(cms)",
        "溢洪道放水量(cms)",
        "防淤隧道放水量(cms)",
        "取水口取水量(cms)",
        "取水口取水+防淤隧道放水量(cms)",
        "防淤濃度濃度",
        "北寮橋",
        "H13濃度",
        "集水區平均雨量(mm)",
        "關山九號橋濃度",
        "151m(NTU)",
        "161m(NTU)",
        "171m(NTU)",
    ]
    df_exp = df[[c for c in export_cols if c in df.columns]].copy()
    df_exp["時間"] = df_exp["時間"].dt.strftime("%Y/%#m/%#d %H:%M" if hasattr(df_exp["時間"].dt, "strftime") else "%Y/%m/%d %H:%M")
    df_exp.to_csv(out_csv, index=False, encoding="utf-8-sig")

    coord_dat = target_dir / "coordinates.dat"
    with open(coord_dat, "w", encoding="utf-8") as f:
        for _, row in df_stations.iterrows():
            f.write(f"{row['lon']:.4f},{row['lat']:.4f},{row['name']},{row['total_rain_mm']:.2f}\n")

    return out_csv, coord_dat


def load_rainfall_comparison() -> pd.DataFrame:
    """Load Fig 2-1 & 2-2 data from 5.繪圖/南化水庫觀測與預測雨量比對.xlsx."""
    xlsx_path = PLOT_REF_DIR / "南化水庫觀測與預測雨量比對.xlsx"
    df = pd.read_excel(xlsx_path, sheet_name="南化水庫觀測雨量")
    df["時間"] = pd.to_datetime(df["時間"])
    return df.sort_values("時間").reset_index(drop=True)


def validate_against_reference(df_etl: pd.DataFrame, df_stations: pd.DataFrame) -> dict[str, Any]:
    """Compare ETL output against 5.繪圖/output.csv and 5.繪圖/coordinates.dat."""
    ref_csv = PLOT_REF_DIR / "output.csv"
    df_ref = pd.read_csv(ref_csv, encoding="cp950", skiprows=1)
    df_ref.columns = [c.strip() for c in df_ref.columns]
    df_ref["時間"] = pd.to_datetime(df_ref["時間"])

    merged = pd.merge(
        df_etl,
        df_ref,
        on="時間",
        suffixes=("_etl", "_ref"),
    )

    check_cols = [
        "起始水位(M)",
        "水庫進水流量(cms)",
        "水庫總放水量(cms)",
        "溢洪道放水量(cms)",
        "防淤隧道放水量(cms)",
        "取水口取水量(cms)",
        "取水口取水+防淤隧道放水量(cms)",
    ]
    col_diffs = {}
    for c in check_cols:
        diff = (merged[f"{c}_etl"] - merged[f"{c}_ref"]).abs().max()
        col_diffs[c] = float(diff)

    # Compare coordinates.dat
    ref_coord = PLOT_REF_DIR / "coordinates.dat"
    try:
        ref_st = pd.read_csv(ref_coord, header=None, names=["lon", "lat", "name", "rain"], encoding="utf-8")
    except UnicodeDecodeError:
        ref_st = pd.read_csv(ref_coord, header=None, names=["lon", "lat", "name", "rain"], encoding="cp950")
    st_merged = pd.merge(df_stations, ref_st, on="name")
    st_diffs = {
        row["name"]: abs(float(row["total_rain_mm"]) - float(row["rain"]))
        for _, row in st_merged.iterrows()
    }

    return {
        "etl_rows": len(df_etl),
        "ref_rows": len(df_ref),
        "matched_rows": len(merged),
        "max_col_diffs": col_diffs,
        "station_rain_diffs": st_diffs,
    }
