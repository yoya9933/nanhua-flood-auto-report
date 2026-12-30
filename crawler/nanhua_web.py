"""Downloader for Nanhua Reservoir Multi-Function Early Warning System (南化水庫多功能預警資訊管理系統).

Target:
    https://125.227.247.123/NanhuaWeb/index.aspx
Handles:
    - Credential loading from `auto_report/.env` (`NANHUA_USER`, `NANHUA_PASS`)
    - Self-signed SSL (`verify=False` configurable)
    - Fast HTTP check (`check_login_page`) for `--dry-run`
    - Playwright browser automation (`channel="msedge"` with Chromium fallback) for downloading:
        (a) daily_op: 南化運轉日報表 (逐日下載 so 淤積/防淤排砂量 is included)
        (b) batch_rain: 雨量站批次日報表
        (c) batch_level: 水位站批次日報表 (關山)
        (d) batch_turbidity: 濁度資料批次報表
        (e) batch_10min: 南化水庫運轉 10 分鐘報表
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import requests
import urllib3
from bs4 import BeautifulSoup
from dotenv import load_dotenv

DEFAULT_BASE_URL = "https://125.227.247.123/NanhuaWeb"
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
    # Ensure case-sensitive /NanhuaWeb path if user entered lowercase
    if base_url.rstrip("/").endswith("/nanhuaweb"):
        base_url = base_url.rstrip("/")[:-10] + "/NanhuaWeb"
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
    """Browser-backed client for 南化水庫多功能預警資訊管理系統."""

    REPORT_SPECS: dict[str, dict[str, Any]] = {
        "daily_op": {
            "path": "Report/NanHua/NanHuaDayRpt.aspx",
            "subdir": "水庫運轉",
            "per_day": True,
        },
        "batch_rain": {
            "path": "Report/Rain/RainDayRpt.aspx",
            "subdir": "雨量",
            "per_day": False,
        },
        "batch_level": {
            "path": "Report/Water/WaterDayRpt.aspx",
            "subdir": "水位",
            "per_day": False,
        },
        "batch_turbidity": {
            "path": "Report/NTU/NTURpt.aspx",
            "subdir": "濁度",
            "per_day": False,
        },
        "batch_10min": {
            "path": "Report/NanHua/NanHua10MinRpt.aspx",
            "subdir": "水庫運轉",
            "per_day": False,
        },
    }

    def __init__(self, config: NanhuaConfig, session: requests.Session | None = None) -> None:
        self.config = config
        self.session = session or requests.Session()
        if not self.config.verify_ssl:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        self.session.verify = self.config.verify_ssl

    def check_login_page(self) -> dict[str, Any]:
        """Fetch `index.aspx` via HTTP and confirm ASP.NET login form fields are present."""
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

    def download_all(
        self,
        reports: tuple[str, ...],
        start_date: str,
        end_date: str,
        out_dir: Path,
    ) -> list[str]:
        """Log in via Playwright (Edge/Chromium) and download requested report types."""
        from playwright.sync_api import sync_playwright

        for rep in reports:
            if rep not in self.REPORT_SPECS:
                raise ValueError(f"Unknown report_type: {rep}")

        s_slash = start_date.replace("-", "/")
        e_slash = end_date.replace("-", "/")
        timeout_ms = self.config.timeout * 1000
        saved: list[str] = []

        with sync_playwright() as p:
            try:
                browser = p.chromium.launch(channel="msedge", headless=True)
            except Exception:
                browser = p.chromium.launch(headless=True)

            ctx = browser.new_context(
                ignore_https_errors=not self.config.verify_ssl,
                accept_downloads=True,
            )
            page = ctx.new_page()

            try:
                page.goto(self.config.login_url, timeout=timeout_ms)
                page.fill("#LoginNameTextBox", self.config.username)
                page.fill("#PasswordTextBox", self.config.password)
                page.click("#LoginImageButton")
                page.wait_for_url("**/EditAccount.aspx", timeout=timeout_ms)
            except Exception as exc:
                browser.close()
                raise NanhuaAuthError(f"Login failed at {self.config.login_url}: {exc}") from exc

            try:
                base = self.config.base_url.rstrip("/")
                for rep in reports:
                    spec = self.REPORT_SPECS[rep]
                    url = f"{base}/{spec['path']}"
                    target_dir = out_dir / spec["subdir"]
                    target_dir.mkdir(parents=True, exist_ok=True)

                    if rep == "daily_op":
                        for dt in _date_list(start_date, end_date):
                            d_slash = dt.strftime("%Y/%m/%d")
                            page.goto(url, timeout=timeout_ms)
                            page.fill("#ContentPlaceHolder1_TextBoxDate", d_slash)
                            page.click("#ContentPlaceHolder1_ButtonQuery")
                            page.wait_for_load_state("networkidle")
                            with page.expect_download(timeout=timeout_ms) as dl_info:
                                page.click("#ContentPlaceHolder1_ButtonExport")
                            dl = dl_info.value
                            fname = f"南化水庫運轉日報表_{dt.year}年{dt.month:02d}月{dt.day:02d}日.xls"
                            dst = target_dir / fname
                            dl.save_as(dst)
                            saved.append(str(dst))

                    elif rep in ("batch_rain", "batch_level", "batch_turbidity"):
                        page.goto(url, timeout=timeout_ms)
                        page.fill("#ContentPlaceHolder1_TextBoxStartDate", s_slash)
                        page.fill("#ContentPlaceHolder1_TextBoxEndDate", e_slash)
                        with page.expect_download(timeout=timeout_ms) as dl_info:
                            page.click("#ContentPlaceHolder1_ButtonBatchExport")
                        dl = dl_info.value
                        fname = dl.suggested_filename or f"{rep}_{start_date}_{end_date}.xls"
                        dst = target_dir / fname
                        dl.save_as(dst)
                        saved.append(str(dst))

                    elif rep == "batch_10min":
                        page.goto(url, timeout=timeout_ms)
                        page.fill("#ContentPlaceHolder1_TextBoxStartDate", s_slash)
                        page.fill("#ContentPlaceHolder1_TextBoxEndDate", e_slash)
                        page.click("#ContentPlaceHolder1_ButtonQuery")
                        page.wait_for_load_state("networkidle")
                        with page.expect_download(timeout=timeout_ms) as dl_info:
                            page.click("#ContentPlaceHolder1_ButtonExport")
                        dl = dl_info.value
                        fname = dl.suggested_filename or f"南化水庫運轉10分鐘報表_{start_date}_{end_date}.xlsx"
                        dst = target_dir / fname
                        dl.save_as(dst)
                        saved.append(str(dst))
            except Exception as exc:
                raise NanhuaDownloadError(f"Download failed for {rep}: {exc}") from exc
            finally:
                browser.close()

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

    all_files = client.download_all(reports, start_date, end_date, out_dir)
    return {
        "source": "nanhua",
        "dry_run": False,
        "reports": list(reports),
        "files": all_files,
    }
