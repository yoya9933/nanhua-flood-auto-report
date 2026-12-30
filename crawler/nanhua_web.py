"""Downloader for Nanhua Reservoir Multi-Function Early Warning System (南化水庫多功能預警資訊管理系統).

Target:
    https://125.227.247.123/nanhuaweb/index.aspx
Handles:
    - Credential loading from `auto_report/.env` (`NANHUA_USER`, `NANHUA_PASS`)
    - Self-signed SSL (`verify=False` configurable)
    - ASP.NET WebForms `__VIEWSTATE` / `__VIEWSTATEGENERATOR` / `__EVENTVALIDATION`
    - Downloading:
        (a) daily operation reports (逐日下載 so 淤積/防淤量 is included)
        (b) batch rainfall report (日報表)
        (c) batch water level report (關山)
        (d) batch turbidity report
        (e) 10-min batch report
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests
import urllib3
from bs4 import BeautifulSoup
from dotenv import load_dotenv

DEFAULT_BASE_URL = "https://125.227.247.123/nanhuaweb"
DEFAULT_ENV_PATH = Path(__file__).resolve().parent.parent / ".env"

ALL_REPORT_TYPES = (
    "daily_op",
    "batch_rain",
    "batch_level",
    "batch_turbidity",
    "batch_10min",
)


class NanhuaAuthError(RuntimeError):
    """Raised when Nanhua Web credentials are missing or login fails."""


class NanhuaDownloadError(RuntimeError):
    """Raised when a Nanhua Web report page or export fails."""


@dataclass
class NanhuaConfig:
    username: str
    password: str
    base_url: str = DEFAULT_BASE_URL
    verify_ssl: bool = False
    timeout: int = 30

    @property
    def login_url(self) -> str:
        return f"{self.base_url.rstrip('/')}/index.aspx"


def load_nanhua_config(
    env_path: Path | None = None,
    require_credentials: bool = True,
) -> NanhuaConfig:
    """Load `NANHUA_USER` and `NANHUA_PASS` from `.env` and environment variables."""
    target_env = env_path or DEFAULT_ENV_PATH
    if target_env.exists():
        load_dotenv(dotenv_path=target_env, override=False)

    username = os.getenv("NANHUA_USER", "").strip()
    password = os.getenv("NANHUA_PASS", "").strip()
    base_url = os.getenv("NANHUA_BASE_URL", DEFAULT_BASE_URL).strip() or DEFAULT_BASE_URL
    verify_raw = os.getenv("NANHUA_VERIFY_SSL", "false").strip().lower()
    verify_ssl = verify_raw in ("1", "true", "yes", "on")

    if require_credentials and (not username or not password):
        raise NanhuaAuthError(
            "Missing NANHUA_USER or NANHUA_PASS. "
            f"Copy auto_report/.env.example to {target_env} and set credentials."
        )

    return NanhuaConfig(
        username=username,
        password=password,
        base_url=base_url,
        verify_ssl=verify_ssl,
    )


def extract_aspnet_fields(html: str) -> dict[str, str]:
    """Extract hidden ASP.NET WebForms state fields (`__VIEWSTATE`, etc.) from HTML."""
    soup = BeautifulSoup(html, "html.parser")
    fields: dict[str, str] = {}
    for inp in soup.find_all("input", attrs={"type": "hidden"}):
        name = inp.get("name")
        if name:
            fields[name] = inp.get("value", "")
    return fields


def _date_list(start_date: str, end_date: str) -> list[datetime]:
    cur = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    if cur > end:
        raise ValueError(f"start_date ({start_date}) must be <= end_date ({end_date})")
    out: list[datetime] = []
    while cur <= end:
        out.append(cur)
        cur += timedelta(days=1)
    return out


class NanhuaClient:
    """HTTP session client for 南化水庫多功能預警資訊管理系統 (ASP.NET WebForms)."""

    REPORT_SPECS: dict[str, dict[str, Any]] = {
        "daily_op": {
            "keywords": ("運轉日報", "營運日報", "水庫運轉"),
            "subdir": "operation",
            "per_day": True,
        },
        "batch_rain": {
            "keywords": ("雨量站批次", "雨量批次", "雨量日報"),
            "subdir": "rain",
            "per_day": False,
        },
        "batch_level": {
            "keywords": ("水位站批次", "水位批次", "關山"),
            "subdir": "water_level",
            "per_day": False,
        },
        "batch_turbidity": {
            "keywords": ("濁度資料批次", "濁度批次", "濁度"),
            "subdir": "turbidity",
            "per_day": False,
        },
        "batch_10min": {
            "keywords": ("10分鐘報表", "十分鐘", "10min"),
            "subdir": "operation",
            "per_day": False,
        },
    }

    def __init__(self, config: NanhuaConfig, session: requests.Session | None = None) -> None:
        self.config = config
        self.session = session or requests.Session()
        if not self.config.verify_ssl:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        self.session.verify = self.config.verify_ssl
        self._logged_in = False
        self._portal_html = ""

    def check_login_page(self) -> dict[str, Any]:
        """Fetch `index.aspx` and confirm ASP.NET login form fields are present."""
        resp = self.session.get(self.config.login_url, timeout=self.config.timeout)
        resp.raise_for_status()
        fields = extract_aspnet_fields(resp.text)
        soup = BeautifulSoup(resp.text, "html.parser")
        has_user = soup.find("input", {"name": "LoginNameTextBox"}) is not None
        has_pass = soup.find("input", {"name": "PasswordTextBox"}) is not None
        return {
            "url": self.config.login_url,
            "status_code": resp.status_code,
            "has_viewstate": "__VIEWSTATE" in fields,
            "has_login_form": has_user and has_pass,
        }

    def login(self) -> None:
        """Authenticate against `index.aspx` via ASP.NET WebForms postback."""
        resp = self.session.get(self.config.login_url, timeout=self.config.timeout)
        resp.raise_for_status()
        payload = extract_aspnet_fields(resp.text)
        payload.update(
            {
                "LoginNameTextBox": self.config.username,
                "PasswordTextBox": self.config.password,
                "LoginImageButton.x": "1",
                "LoginImageButton.y": "1",
            }
        )
        post_resp = self.session.post(
            self.config.login_url,
            data=payload,
            timeout=self.config.timeout,
            allow_redirects=True,
        )
        post_resp.raise_for_status()

        if "LoginNameTextBox" in post_resp.text and "PasswordTextBox" in post_resp.text:
            raise NanhuaAuthError("Login failed: server returned the login form again.")

        self._logged_in = True
        self._portal_html = post_resp.text

    def _discover_report_url(self, keywords: tuple[str, ...]) -> str:
        """Find menu link matching any keyword in the authenticated portal HTML."""
        if not self._logged_in:
            self.login()
        soup = BeautifulSoup(self._portal_html, "html.parser")
        for tag in soup.find_all(["a", "iframe", "frame"]):
            href = tag.get("href") or tag.get("src") or ""
            text = tag.get_text(" ", strip=True)
            haystack = f"{text} {href}"
            if href and any(kw in haystack for kw in keywords):
                return urljoin(self.config.login_url, href)
        raise NanhuaDownloadError(
            f"Could not find report link matching {keywords} in portal HTML."
        )

    def _submit_export(
        self,
        page_url: str,
        start_str: str,
        end_str: str,
        extra_params: dict[str, str] | None = None,
    ) -> bytes:
        """Load an ASP.NET report page, populate date inputs, and trigger Excel export."""
        page_resp = self.session.get(page_url, timeout=self.config.timeout)
        page_resp.raise_for_status()
        soup = BeautifulSoup(page_resp.text, "html.parser")
        payload = extract_aspnet_fields(page_resp.text)

        # Populate date textboxes heuristically (StartDate / EndDate / txtDate...)
        date_inputs = [
            inp.get("name")
            for inp in soup.find_all("input", {"type": "text"})
            if inp.get("name")
        ]
        if len(date_inputs) == 1:
            payload[date_inputs[0]] = start_str
        elif len(date_inputs) >= 2:
            payload[date_inputs[0]] = start_str
            payload[date_inputs[1]] = end_str

        # Find export/download button
        for btn in soup.find_all("input", {"type": ["submit", "button", "image"]}):
            val = f"{btn.get('value', '')} {btn.get('name', '')} {btn.get('id', '')}"
            if any(k in val.lower() for k in ("匯出", "下載", "excel", "export", "btnexport")):
                name = btn.get("name")
                if name:
                    if btn.get("type") == "image":
                        payload[f"{name}.x"] = "1"
                        payload[f"{name}.y"] = "1"
                    else:
                        payload[name] = btn.get("value", "匯出")
                    break

        if extra_params:
            payload.update(extra_params)

        export_resp = self.session.post(
            page_url,
            data=payload,
            timeout=self.config.timeout,
        )
        export_resp.raise_for_status()
        return export_resp.content

    def download_report(
        self,
        report_type: str,
        start_date: str,
        end_date: str,
        out_dir: Path,
    ) -> list[str]:
        """Download one of the 5 Nanhua report types into `out_dir`."""
        if report_type not in self.REPORT_SPECS:
            raise ValueError(f"Unknown report_type: {report_type}")

        spec = self.REPORT_SPECS[report_type]
        page_url = self._discover_report_url(spec["keywords"])
        target_dir = out_dir / spec["subdir"]
        target_dir.mkdir(parents=True, exist_ok=True)
        saved: list[str] = []

        if report_type == "daily_op":
            for dt in _date_list(start_date, end_date):
                d_iso = dt.strftime("%Y-%m-%d")
                content = self._submit_export(page_url, d_iso, d_iso)
                fname = f"南化水庫運轉日報表_{dt.year}年{dt.month:02d}月{dt.day:02d}日.xls"
                out_path = target_dir / fname
                out_path.write_bytes(content)
                saved.append(str(out_path))
        else:
            s_dt = datetime.strptime(start_date, "%Y-%m-%d")
            e_dt = datetime.strptime(end_date, "%Y-%m-%d")
            content = self._submit_export(page_url, start_date, end_date)
            if report_type == "batch_rain":
                fname = f"雨量站批次日報表_{s_dt.year}年{s_dt.month:02d}月{s_dt.day:02d}日.xls"
            elif report_type == "batch_level":
                fname = f"水位站批次日報表_{s_dt.year}年{s_dt.month:02d}月{s_dt.day:02d}日.xls"
            elif report_type == "batch_turbidity":
                fname = f"濁度資料批次報表_{s_dt.year}年{s_dt.month:02d}月{s_dt.day:02d}日.xls"
            else:
                fname = (
                    f"南化水庫運轉10分鐘報表_"
                    f"{s_dt.year}年{s_dt.month:02d}月{s_dt.day:02d}日_"
                    f"{e_dt.year}年{e_dt.month:02d}月{e_dt.day:02d}日.xlsx"
                )
            out_path = target_dir / fname
            out_path.write_bytes(content)
            saved.append(str(out_path))

        return saved


def download_nanhua_reports(
    start_date: str,
    end_date: str,
    out_dir: Path,
    reports: tuple[str, ...] = ALL_REPORT_TYPES,
    env_path: Path | None = None,
    dry_run: bool = False,
) -> dict[str, Any]:
    """High-level entry point to download Nanhua Web reports."""
    cfg = load_nanhua_config(env_path=env_path, require_credentials=not dry_run)
    client = NanhuaClient(cfg)

    if dry_run:
        reach = client.check_login_page()
        return {
            "source": "nanhua",
            "dry_run": True,
            "reachable": reach,
            "credentials_configured": bool(cfg.username and cfg.password),
            "verify_ssl": cfg.verify_ssl,
            "reports": list(reports),
            "date_range": [start_date, end_date],
        }

    client.login()
    all_files: list[str] = []
    for rep in reports:
        all_files.extend(client.download_report(rep, start_date, end_date, out_dir))

    return {
        "source": "nanhua",
        "dry_run": False,
        "reports": list(reports),
        "files": all_files,
    }
