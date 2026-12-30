"""Configuration for Nanhua Reservoir flood event automated reporting."""
from pathlib import Path

# Base workspace directory (parent of auto_report/) and repo directory (auto_report/)
REPO_DIR = Path(__file__).resolve().parents[2]
BASE_DIR = REPO_DIR.parent

DATA_DIR = BASE_DIR / "2.資料"
TANK_DIR = BASE_DIR / "3.tank_model"
BRIEFING_DIR = BASE_DIR / "4.諮詢簡報歷程"
PLOT_REF_DIR = BASE_DIR / "5.繪圖"

TEMPLATES_DIR = REPO_DIR / "templates"
OUTPUT_DIR = REPO_DIR / "產出報告"
FIGURES_DIR = OUTPUT_DIR / "figures"

# Event window (inclusive of 01:00 on EVENT_START through 24:00 = next day 00:00 on EVENT_END)
EVENT_START = "2026-08-21"
EVENT_END = "2026-08-26"

# 7 rain gauges used in Fig 3-1 spatial rainfall distribution (lon, lat, display_name, source_key)
SPATIAL_STATIONS = [
    {"lon": 120.6316, "lat": 23.2082, "name": "大條埔TWC", "key": "大條埔"},
    {"lon": 120.6189, "lat": 23.1927, "name": "平坑TWC", "key": "平坑"},
    {"lon": 120.5824, "lat": 23.1382, "name": "大竹坑TWC", "key": "大竹坑"},
    {"lon": 120.5452, "lat": 23.0847, "name": "南化大壩TWC", "key": "南化大壩"},
    {"lon": 120.6417, "lat": 23.2419, "name": "表湖CWB", "key": "CWB_表湖"},
    {"lon": 120.4950, "lat": 23.0796, "name": "北寮CWB", "key": "CWB_北寮"},
    {"lon": 120.5761, "lat": 23.2519, "name": "菜瓜坪CWB", "key": "CWB_菜瓜坪"},
]

# Thiessen polygon weights for catchment average rainfall (from NanhuaEvent.xlsx / 3.tank_model/outflow.csv)
THIESSEN_WEIGHTS = {
    "大條埔": 0.1254,
    "平坑": 0.2672,
    "大竹坑": 0.3179,
    "南化大壩": 0.1635,
    "CWB_甲仙": 0.0154,
    "CWB_表湖": 0.0678,
    "CWB_北寮": 0.0,
    "CWB_菜瓜坪": 0.0427,
}

# CODIS station file prefixes -> internal station keys
CODIS_STATIONS = {
    "C2V250": "CWB_甲仙",
    "C0M850": "CWB_表湖",
    "C0O830": "CWB_北寮",
    "C1M400": "CWB_菜瓜坪",
}

# Briefing timestamps for Fig 3-3 .. Fig 3-8
BRIEFING_CASES = [
    {"fig": "fig3_3", "csv": "outflow_2026082108.csv", "title": "0821 8時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 250)},
    {"fig": "fig3_4", "csv": "outflow_2026082206.csv", "title": "0822 6時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 600)},
    {"fig": "fig3_5", "csv": "outflow_2026082215.csv", "title": "0822 16時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 600)},
    {"fig": "fig3_6", "csv": "outflow_2026082306.csv", "title": "0823 06時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 400)},
    {"fig": "fig3_7", "csv": "outflow_2026082508.csv", "title": "0825 7時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 800)},
    {"fig": "fig3_8", "csv": "outflow_2026082607.csv", "title": "0826 7時之水庫集水區降雨逕流模擬與預測結果", "ylim": (0, 800)},
]
