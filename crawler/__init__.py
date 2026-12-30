"""Automated data crawlers for Nanhua Reservoir flood event reporting (Module 1)."""
from __future__ import annotations

from .codis_rain import CODIS_STATION_META, download_codis_rainfall
from .nanhua_web import NanhuaAuthError, NanhuaClient, download_nanhua_reports
from .wrasb_forecast import WrasbForecastError, download_wrasb_forecast

__all__ = [
    "CODIS_STATION_META",
    "NanhuaAuthError",
    "NanhuaClient",
    "WrasbForecastError",
    "download_codis_rainfall",
    "download_nanhua_reports",
    "download_wrasb_forecast",
]
