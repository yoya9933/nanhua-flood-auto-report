"""Module 4b: Compute event summary statistics and export event_summary.json."""
from __future__ import annotations

import json
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd

from .config import (
    BASE_DIR,
    DATA_DIR,
    EVENT_END,
    EVENT_START,
    OUTPUT_DIR,
    TANK_DIR,
    THIESSEN_WEIGHTS,
)
from .etl import _to_float, build_event_dataset, read_spreadsheetml


def _compute_tap_and_maopu_volumes(
    op_dir: Path, start_date: str, end_date: str
) -> tuple[float, float]:
    """Compute tap water and Maopu discharge volumes (萬立方公尺) from daily operation reports."""
    tap_cms_sum = 0.0
    maopu_cms_sum = 0.0
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")

    while cur <= end:
        fname = f"南化水庫運轉日報表_{cur.year}年{cur.month:02d}月{cur.day:02d}日.xls"
        fpath = op_dir / fname
        if fpath.exists():
            sheets = read_spreadsheetml(fpath)
            rows = next(iter(sheets.values()))
            for r in rows:
                if not r or len(r) < 13:
                    continue
                hr = _to_float(r[0])
                if hr is None or not (1 <= hr <= 24) or hr != int(hr):
                    continue
                tap_cms_sum += _to_float(r[6]) or 0.0
                maopu_cms_sum += _to_float(r[7]) or 0.0
        cur += timedelta(days=1)

    return tap_cms_sum * 3600.0 / 10000.0, maopu_cms_sum * 3600.0 / 10000.0


def _compute_catchment_rainfall(
    df_op: pd.DataFrame, start_date: str, end_date: str, data_dir: Path
) -> float:
    """Compute catchment total rainfall (mm) for the exact event window."""
    if start_date == EVENT_START and end_date == EVENT_END and data_dir == DATA_DIR:
        ne_path = BASE_DIR / "NanhuaEvent.xlsx"
        if ne_path.exists():
            wb = openpyxl.load_workbook(ne_path, read_only=True, data_only=True)
            try:
                sheet_name = "2026-0822低壓帶及西南風"
                if sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    rows = []
                    for i, r in enumerate(ws.iter_rows(values_only=True)):
                        rows.append(r)
                        if i >= 5:
                            break
                    if len(rows) >= 5 and "平均" in rows[4]:
                        idx = rows[4].index("平均")
                        val = _to_float(rows[1][idx])
                        if val is not None:
                            return float(val)
            finally:
                wb.close()

    if "集水區平均雨量(mm)" in df_op.columns:
        return float(df_op["集水區平均雨量(mm)"].fillna(0.0).sum())

    total = 0.0
    for key, w in THIESSEN_WEIGHTS.items():
        if key in df_op.columns:
            total += float(df_op[key].fillna(0.0).sum()) * w
    return total


def _compute_tank_model_stats(tank_csv: Path, start_date: str, end_date: str) -> dict[str, Any]:
    """Compute observed vs simulated peak inflow, peak times, error, and NSE if Tank Model covers the event."""
    fallback = {
        "obs_peak_cms": "無模擬資料",
        "sim_peak_cms": "無模擬資料",
        "obs_peak_time": "無模擬資料",
        "sim_peak_time": "無模擬資料",
        "sim_peak_hour_only": "無模擬資料",
        "peak_error_cms": "無模擬資料",
        "peak_error_pct": "無模擬資料",
        "nse": "無模擬資料",
    }
    if not tank_csv.exists():
        return fallback

    df = pd.read_csv(tank_csv, encoding="cp950")
    df["dt"] = pd.to_datetime(df["時間"])
    t_start = pd.to_datetime(f"{start_date} 01:00:00")
    t_end = pd.to_datetime(end_date) + pd.Timedelta(days=1)
    sub = df[(df["dt"] >= t_start) & (df["dt"] <= t_end)].copy()
    if len(sub) < 12 or df["dt"].min() > t_start or df["dt"].max() < t_end:
        return fallback

    obs = sub["觀測流量"].to_numpy(dtype=float)
    sim = sub["模擬流量"].to_numpy(dtype=float)
    denom = float(np.sum((obs - np.mean(obs)) ** 2))
    if denom == 0.0:
        return fallback

    obs_idx = int(np.argmax(obs))
    sim_idx = int(np.argmax(sim))
    obs_peak = float(obs[obs_idx])
    sim_peak = float(sim[sim_idx])
    obs_peak_dt = sub.iloc[obs_idx]["dt"]
    sim_peak_dt = sub.iloc[sim_idx]["dt"]

    peak_err = abs(obs_peak - sim_peak)
    peak_err_pct = (peak_err / obs_peak) * 100.0 if obs_peak else 0.0
    nse = 1.0 - float(np.sum((obs - sim) ** 2) / denom)

    return {
        "obs_peak_cms": round(obs_peak),
        "sim_peak_cms": round(sim_peak),
        "obs_peak_time": f"{obs_peak_dt.month}月{obs_peak_dt.day}日{obs_peak_dt.hour}時",
        "sim_peak_time": f"{sim_peak_dt.month}月{sim_peak_dt.day}日{sim_peak_dt.hour}時",
        "sim_peak_hour_only": f"{sim_peak_dt.hour}時",
        "peak_error_cms": round(peak_err),
        "peak_error_pct": round(peak_err_pct),
        "nse": round(nse, 2),
    }


def _compute_guanshan_sediment_stats(sed_dir: Path, start_date: str, end_date: str) -> dict[str, Any]:
    """Compute initial and peak sediment concentration (ppm) if B09 Guanshan file covers the window."""
    fallback: dict[str, Any] = {
        "guanshan_initial_ppm": "無觀測",
        "guanshan_peak_ppm": "無觀測",
        "guanshan_peak_ppm_fmt": "無觀測",
    }
    if not sed_dir.exists():
        return fallback
    matches = sorted(sed_dir.glob("B09 關山站*.xls"))
    if not matches:
        return fallback

    sheets = read_spreadsheetml(matches[0])
    rows = next(iter(sheets.values()))
    t_start = pd.to_datetime(f"{start_date} 01:00:00")
    t_end = pd.to_datetime(end_date) + pd.Timedelta(days=1)

    initial_ppm = None
    peak_ppm = 0.0
    count_in_window = 0

    for r in rows[1:]:
        if not r:
            continue
        ts_str = r[0].strip()
        try:
            dt = pd.to_datetime(ts_str)
        except Exception:
            continue
        if not (t_start <= dt <= t_end):
            continue
        count_in_window += 1
        conc = _to_float(r[1]) if len(r) > 1 else None
        ma60 = _to_float(r[3]) if len(r) > 3 else None
        if conc is not None and conc > peak_ppm:
            peak_ppm = conc
        if dt == t_start and ma60 is not None:
            initial_ppm = ma60

    if count_in_window == 0:
        return fallback

    peak_int = round(peak_ppm)
    return {
        "guanshan_initial_ppm": round(initial_ppm) if initial_ppm is not None else "無觀測",
        "guanshan_peak_ppm": peak_int,
        "guanshan_peak_ppm_fmt": f"{peak_int:,}",
    }


def compute_event_summary(
    df_op: pd.DataFrame | None = None,
    start_date: str | None = None,
    end_date: str | None = None,
    data_dir: Path | None = None,
) -> dict[str, Any]:
    """Compute all event summary statistics for the exact date range and data directory."""
    base_data = data_dir or DATA_DIR
    if df_op is None:
        df_op, _ = build_event_dataset(start_date=start_date, end_date=end_date, data_dir=base_data)

    df_sorted = df_op.sort_values("時間").reset_index(drop=True)
    t_start = pd.to_datetime(df_sorted["時間"].iloc[0])
    t_end = pd.to_datetime(df_sorted["時間"].iloc[-1])
    s_date = start_date or t_start.strftime("%Y-%m-%d")
    e_date = end_date or (t_end - pd.Timedelta(hours=1)).strftime("%Y-%m-%d")

    catchment_rain_mm = round(_compute_catchment_rainfall(df_sorted, s_date, e_date, base_data))

    init_storage = float(df_sorted["起始蓄水(MCM)"].iloc[0])
    final_storage = float(df_sorted["起始蓄水(MCM)"].iloc[-1])
    storage_change = final_storage - init_storage

    init_wl = float(df_sorted["起始水位(M)"].iloc[0])
    final_wl = float(df_sorted["起始水位(M)"].iloc[-1])
    min_wl = float(df_sorted["起始水位(M)"].min())
    max_wl = float(df_sorted["起始水位(M)"].max())
    max_silt_cms = round(float(df_sorted["防淤隧道放水量(cms)"].max()))

    inflow_vol = float(df_sorted["水庫進水流量(cms)"].sum()) * 3600.0 / 10000.0
    spillway_vol = float(df_sorted["溢洪道放水量(cms)"].sum()) * 3600.0 / 10000.0
    silt_vol = float(df_sorted["防淤隧道放水量(cms)"].sum()) * 3600.0 / 10000.0
    tap_vol, maopu_vol = _compute_tap_and_maopu_volumes(base_data / "水庫運轉", s_date, e_date)
    total_outflow_vol = float(df_sorted["水庫總放水量(cms)"].sum()) * 3600.0 / 10000.0

    spillway_share_pct = round(spillway_vol / total_outflow_vol * 100.0, 1) if total_outflow_vol else 0.0
    silt_share_pct = round(silt_vol / total_outflow_vol * 100.0, 1) if total_outflow_vol else 0.0

    tank_stats = _compute_tank_model_stats(TANK_DIR / "outflow.csv", s_date, e_date)
    sed_stats = _compute_guanshan_sediment_stats(base_data / "含砂濃度", s_date, e_date)

    end_disp = t_end - pd.Timedelta(hours=1)
    summary: dict[str, Any] = {
        "event_start": t_start.strftime("%Y-%m-%d %H:%M"),
        "event_end": t_end.strftime("%Y-%m-%d %H:%M"),
        "event_start_zh": f"{t_start.month} 月 {t_start.day} 日 {t_start.hour} 時",
        "event_end_zh": f"{end_disp.month} 月 {end_disp.day} 日 24 時",
        "catchment_rainfall_mm": catchment_rain_mm,
        "initial_storage_mcm": f"{init_storage:,.2f}",
        "final_storage_mcm": f"{final_storage:,.2f}",
        "storage_change_mcm": f"{storage_change:.2f}",
        "initial_water_level_m": f"{init_wl:.2f}",
        "final_water_level_m": f"{final_wl:.2f}",
        "min_water_level_m": f"{min_wl:.2f}",
        "max_water_level_m": f"{max_wl:.2f}",
        "max_silt_flushing_cms": max_silt_cms,
        "inflow_volume_mcm": f"{round(inflow_vol):,}",
        "spillway_volume_mcm": f"{round(spillway_vol):,}",
        "silt_flushing_volume_mcm": f"{round(silt_vol):,}",
        "tap_water_volume_mcm": f"{round(tap_vol):,}",
        "maopu_volume_mcm": f"{round(maopu_vol):,}",
        "total_outflow_volume_mcm": f"{round(total_outflow_vol):,}",
        "spillway_share_pct": f"{spillway_share_pct:.1f}",
        "silt_flushing_share_pct": f"{silt_share_pct:.1f}",
        **tank_stats,
        **sed_stats,
    }
    return summary


def export_event_summary(summary: dict[str, Any], out_dir: Path = OUTPUT_DIR) -> Path:
    """Write event_summary.json to output directory."""
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "event_summary.json"
    out_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return out_path


if __name__ == "__main__":
    s = compute_event_summary()
    p = export_event_summary(s)
    print(f"Exported: {p}")
    print(json.dumps(s, ensure_ascii=False, indent=2))
