"""Downloader for CWA CODIS hourly station observations (CODIS 氣象觀測資料查詢服務).

Target:
    https://codis.cwa.gov.tw/StationData
Direct JSON APIs discovered from `StationData.js` / `stn-vue-tool.js`:
    GET  https://codis.cwa.gov.tw/api/station_list
    POST https://codis.cwa.gov.tw/api/station
"""
from __future__ import annotations

import csv
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import requests

CODIS_BASE_URL = "https://codis.cwa.gov.tw"
CODIS_PAGE_URL = f"{CODIS_BASE_URL}/StationData"
CODIS_STATION_LIST_URL = f"{CODIS_BASE_URL}/api/station_list"
CODIS_STATION_API_URL = f"{CODIS_BASE_URL}/api/station"

# Default 4 stations around Nanhua Reservoir catchment
CODIS_STATION_META: dict[str, dict[str, str]] = {
    "C2V250": {"name": "甲仙", "stn_type": "agr"},
    "C0M850": {"name": "表湖", "stn_type": "auto_C0"},
    "C0O830": {"name": "北寮", "stn_type": "auto_C0"},
    "C1M400": {"name": "菜瓜坪", "stn_type": "auto_C0"},
}

CSV_HEADER_ZH = [
    "觀測時間(hour)",
    "測站氣壓(hPa)",
    "海平面氣壓(hPa)",
    "氣溫(℃)",
    "露點溫度(℃)",
    "相對溼度(%)",
    "風速(m/s)",
    "風向(360degree)",
    "最大瞬間風(m/s)",
    "最大瞬間風風向(360degree)",
    "降水量(mm)",
    "降水時數(h)",
    "全天空日射時數(hour)",
    "全天空日射量(MJ/㎡)",
    "紫外線指數",
    "地溫0cm",
    "地溫5cm",
    "地溫10cm",
    "地溫20cm",
    "地溫30cm",
    "地溫50cm",
    "地溫100cm",
]

CSV_HEADER_EN = [
    "ObsTime",
    "StnPres",
    "SeaPres",
    "Temperature",
    "Td dew point",
    "RH",
    "WS",
    "WD",
    "WSGust",
    "WDGust",
    "Precp",
    "PrecpHour",
    "GloblDur",
    "GloblRad",
    "UVI",
    "TxSoil0cm",
    "TxSoil5cm",
    "TxSoil10cm",
    "TxSoil20cm",
    "TxSoil30cm",
    "TxSoil50cm",
    "TxSoil100cm",
]


class CodisDownloadError(RuntimeError):
    """Raised when CODIS API query or CSV generation fails."""


def _date_range(start_date: str, end_date: str) -> list[str]:
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    if cur > end:
        raise ValueError(f"start_date ({start_date}) must be <= end_date ({end_date})")
    days: list[str] = []
    while cur <= end:
        days.append(cur.strftime("%Y-%m-%d"))
        cur += timedelta(days=1)
    return days


def _format_codis_value(
    val: Any,
    decimals: int | None = 1,
    missing_marker: str = "--",
    special_neg_marker: str = "X",
) -> str:
    """Format CODIS numeric/special values to match CODIS CSV export conventions."""
    if val is None:
        return missing_marker
    try:
        num = float(val)
    except (TypeError, ValueError):
        return str(val)

    # CODIS negative sentinel codes
    if num == -9.8:
        return "T"
    if num in (-9.5, -99.5, -99.95, -999.0, -999.5) or num < -9.0:
        return special_neg_marker
    if decimals is None:
        return str(int(round(num)))
    return f"{num:.{decimals}f}"


def _extract_field(row: dict[str, Any], key: str, subkey: str) -> Any:
    block = row.get(key)
    if isinstance(block, dict):
        return block.get(subkey)
    return None


def _obs_hour_label(data_time: str, target_date: str) -> str:
    """Convert ISO DataTime (`YYYY-MM-DDTHH:00:00`) to `01`..`24` hour label."""
    dt = datetime.strptime(data_time[:19], "%Y-%m-%dT%H:%M:%S")
    base = datetime.strptime(target_date, "%Y-%m-%d")
    diff_hours = int(round((dt - base).total_seconds() / 3600))
    if diff_hours <= 0:
        return f"{dt.hour:02d}"
    return f"{diff_hours:02d}"


def _dts_to_csv_rows(dts: list[dict[str, Any]], target_date: str) -> list[list[str]]:
    rows: list[list[str]] = []
    for item in dts:
        hr = _obs_hour_label(str(item.get("DataTime", "")), target_date)
        rows.append(
            [
                hr,
                _format_codis_value(_extract_field(item, "StationPressure", "Instantaneous"), 1),
                _format_codis_value(_extract_field(item, "SeaLevelPressure", "Instantaneous"), 1),
                _format_codis_value(_extract_field(item, "AirTemperature", "Instantaneous"), 1),
                _format_codis_value(_extract_field(item, "DewPointTemperature", "Instantaneous"), 1),
                _format_codis_value(_extract_field(item, "RelativeHumidity", "Instantaneous"), None),
                _format_codis_value(_extract_field(item, "WindSpeed", "Mean"), 1),
                _format_codis_value(_extract_field(item, "WindDirection", "Mean"), None),
                _format_codis_value(_extract_field(item, "PeakGust", "Maximum"), 1),
                _format_codis_value(_extract_field(item, "PeakGust", "Direction"), None),
                _format_codis_value(_extract_field(item, "Precipitation", "Accumulation"), 1, "X", "X"),
                _format_codis_value(_extract_field(item, "PrecipitationDuration", "Total"), 1, "X", "X"),
                _format_codis_value(_extract_field(item, "SunshineDuration", "Total"), 1, "X", "X"),
                _format_codis_value(_extract_field(item, "GlobalSolarRadiation", "Accumulation"), 2, "X", "X"),
                _format_codis_value(_extract_field(item, "UVIndex", "Accumulation"), 1, "X", "X"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt0cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt5cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt10cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt20cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt30cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt50cm", "Instantaneous"), 1, "/", "/"),
                _format_codis_value(_extract_field(item, "SoilTemperatureAt100cm", "Instantaneous"), 1, "/", "/"),
            ]
        )
    return rows


def resolve_station_types(
    stations: list[str],
    session: requests.Session | None = None,
    timeout: int = 20,
) -> dict[str, str]:
    """Resolve `stn_type` (`agr`, `auto`, etc.) from CODIS `station_list` with fallback."""
    resolved = {
        st: CODIS_STATION_META.get(st, {}).get("stn_type", "auto")
        for st in stations
    }
    sess = session or requests.Session()
    try:
        resp = sess.get(CODIS_STATION_LIST_URL, timeout=timeout)
        resp.raise_for_status()
        data = resp.json().get("data", [])
        for grp in data:
            attr = grp.get("stationAttribute")
            if not attr:
                continue
            for item in grp.get("item", []):
                sid = item.get("stationID")
                if sid in resolved:
                    resolved[sid] = "auto_C0" if attr == "auto" else attr
    except Exception:
        # Keep built-in fallback if station_list lookup fails transiently
        pass
    return resolved


def check_codis_reachability(timeout: int = 15) -> dict[str, Any]:
    """Verify CODIS StationData page is reachable."""
    resp = requests.get(CODIS_PAGE_URL, timeout=timeout)
    resp.raise_for_status()
    return {"url": CODIS_PAGE_URL, "status_code": resp.status_code, "bytes": len(resp.content)}


def download_codis_rainfall(
    start_date: str,
    end_date: str,
    out_dir: Path,
    stations: list[str] | None = None,
    dry_run: bool = False,
    session: requests.Session | None = None,
    timeout: int = 30,
) -> dict[str, Any]:
    """Download daily CODIS CSVs (`<STATION>-YYYY-MM-DD.csv`) for the given stations."""
    target_stations = stations or list(CODIS_STATION_META.keys())
    dates = _date_range(start_date, end_date)

    if dry_run:
        reach = check_codis_reachability(timeout=min(timeout, 15))
        return {
            "source": "codis",
            "dry_run": True,
            "reachable": reach,
            "stations": target_stations,
            "dates": dates,
            "planned_files": [
                f"{st}-{d}.csv" for st in target_stations for d in dates
            ],
        }

    sess = session or requests.Session()
    stn_types = resolve_station_types(target_stations, session=sess, timeout=timeout)

    rain_dir = out_dir / "rain"
    rain_dir.mkdir(parents=True, exist_ok=True)
    saved_files: list[str] = []

    for st in target_stations:
        stn_type = stn_types[st]
        for d in dates:
            resp = sess.post(
                CODIS_STATION_API_URL,
                data={
                    "type": "report_date",
                    "stn_type": stn_type,
                    "stn_ID": st,
                    "start": f"{d}T00:00:00",
                    "end": f"{d}T23:59:59",
                    "more": "",
                },
                timeout=timeout,
            )
            resp.raise_for_status()
            body = resp.json()
            if body.get("code") != 200:
                raise CodisDownloadError(f"CODIS API error for {st} on {d}: {body}")

            data_list = body.get("data") or []
            dts = data_list[0].get("dts", []) if data_list else []
            csv_rows = _dts_to_csv_rows(dts, d)

            out_csv = rain_dir / f"{st}-{d}.csv"
            with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, quoting=csv.QUOTE_ALL)
                writer.writerow(CSV_HEADER_ZH)
                writer.writerow(CSV_HEADER_EN)
                writer.writerows(csv_rows)
            saved_files.append(str(out_csv))

    return {
        "source": "codis",
        "dry_run": False,
        "stations": target_stations,
        "dates": dates,
        "files": saved_files,
    }
