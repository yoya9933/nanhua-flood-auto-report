"""Downloader for WRASB reservoir forecast rainfall comparison (庫區雨量比較).

Target:
    https://power.manysplendid.com.tw/wrasb/wrasbweb2022/fsctrainfall_wrasb/index.html
Direct JSON endpoint discovered from `Scripts/getdataInfo.js`:
    GET ./asp/getinfo.aspx?dataType=...&init_time=...&fcstraintype=...&fcsthrs=...&obshrs=...&leadhrs=...
"""
from __future__ import annotations

import csv
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import requests

WRASB_BASE_URL = (
    "https://power.manysplendid.com.tw/wrasb/wrasbweb2022/fsctrainfall_wrasb"
)
WRASB_INDEX_URL = f"{WRASB_BASE_URL}/index.html"
WRASB_API_URL = f"{WRASB_BASE_URL}/asp/getinfo.aspx"


class WrasbForecastError(RuntimeError):
    """Raised when WRASB forecast query or download fails."""


@dataclass
class WrasbQueryConfig:
    """Parameters matching the WRASB 庫區雨量比較 query form."""

    start_date: str
    init_hour: int = 1
    fcstraintype: str = "QPESUMS_WRF"
    data_type: str = "reservoir"
    obs_hours: int = 0
    fcst_hours: int = 72
    lead_hours: str = "1,3,6,12,24,48,72"
    reservoir: str = "南化水庫"
    timeout: int = 30

    @property
    def init_time(self) -> str:
        return f"{self.start_date}T{self.init_hour:02d}:00"

    def to_params(self) -> dict[str, Any]:
        return {
            "dataType": self.data_type,
            "init_time": self.init_time,
            "fcstraintype": self.fcstraintype,
            "fcsthrs": self.fcst_hours,
            "obshrs": self.obs_hours,
            "leadhrs": self.lead_hours,
        }


def _match_reservoir(records: list[dict[str, Any]], reservoir: str) -> list[dict[str, Any]]:
    """Filter API records whose `cname` or `code` matches the target reservoir."""
    target = reservoir.strip()
    matched = [
        item
        for item in records
        if isinstance(item, dict)
        and (target in str(item.get("cname", "")) or target == str(item.get("code", "")))
    ]
    return matched


def _write_reservoir_csv(items: list[dict[str, Any]], out_csv: Path) -> Path:
    """Write WRASB series in the same CSV format produced by `Scripts/Download.js`."""
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        for item in items:
            writer.writerow([item.get("cname", "")])
            times = item.get("Times", [])
            values = item.get("Values", [])
            for t_str, val in reversed(list(zip(times, values))):
                if val == -1.0:
                    continue
                fmt_time = str(t_str).replace("T", " ").replace("-", "/")
                writer.writerow([fmt_time, f"{float(val):.1f}"])
            writer.writerow(["", ""])
    return out_csv


def check_wrasb_reachability(timeout: int = 15) -> dict[str, Any]:
    """Verify the WRASB page is reachable without downloading forecast payloads."""
    resp = requests.get(WRASB_INDEX_URL, timeout=timeout)
    resp.raise_for_status()
    return {"url": WRASB_INDEX_URL, "status_code": resp.status_code, "bytes": len(resp.content)}


def download_wrasb_forecast(
    start_date: str,
    out_dir: Path,
    reservoir: str = "南化水庫",
    fcstraintype: str = "QPESUMS_WRF",
    init_hour: int = 1,
    obs_hours: int = 0,
    fcst_hours: int = 72,
    data_type: str = "reservoir",
    dry_run: bool = False,
    session: requests.Session | None = None,
) -> dict[str, Any]:
    """Query WRASB `asp/getinfo.aspx` and save matching reservoir forecast CSV + JSON."""
    cfg = WrasbQueryConfig(
        start_date=start_date,
        init_hour=init_hour,
        fcstraintype=fcstraintype,
        data_type=data_type,
        obs_hours=obs_hours,
        fcst_hours=fcst_hours,
        reservoir=reservoir,
    )

    if dry_run:
        reach = check_wrasb_reachability(timeout=cfg.timeout)
        return {
            "source": "wrasb",
            "dry_run": True,
            "reachable": reach,
            "api_url": WRASB_API_URL,
            "params": cfg.to_params(),
            "reservoir": reservoir,
        }

    sess = session or requests.Session()
    headers = {
        "Referer": WRASB_INDEX_URL,
        "X-Requested-With": "XMLHttpRequest",
    }
    resp = sess.get(WRASB_API_URL, params=cfg.to_params(), headers=headers, timeout=cfg.timeout)
    if resp.status_code >= 400:
        raise WrasbForecastError(
            f"WRASB API returned HTTP {resp.status_code} for init_time={cfg.init_time} "
            f"({cfg.fcstraintype}); historical forecast may no longer be cached on server."
        )

    try:
        payload = resp.json()
    except ValueError as exc:
        raise WrasbForecastError(f"WRASB API returned non-JSON response: {resp.text[:200]}") from exc

    if not isinstance(payload, list) or not payload or payload[0] == "error":
        raise WrasbForecastError(
            f"No WRASB forecast data available for init_time={cfg.init_time}, "
            f"product={cfg.fcstraintype}."
        )

    matched = _match_reservoir(payload, reservoir)
    if not matched:
        available = [str(x.get("cname", "")) for x in payload if isinstance(x, dict)]
        raise WrasbForecastError(
            f"Reservoir '{reservoir}' not found in WRASB response. Available: {available[:10]}"
        )

    target_dir = out_dir / "wrasb"
    target_dir.mkdir(parents=True, exist_ok=True)
    stem = f"wrasb_{reservoir}_{fcstraintype}_{start_date}_{init_hour:02d}00"
    json_path = target_dir / f"{stem}.json"
    csv_path = target_dir / f"{stem}.csv"

    json_path.write_text(json.dumps(matched, ensure_ascii=False, indent=2), encoding="utf-8")
    _write_reservoir_csv(matched, csv_path)

    return {
        "source": "wrasb",
        "dry_run": False,
        "reservoir": reservoir,
        "init_time": cfg.init_time,
        "files": [str(csv_path), str(json_path)],
    }
