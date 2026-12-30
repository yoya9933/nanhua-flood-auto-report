"""Module 3b: Automated Tank Model runner (RTCalIniS.exe) for any event date range."""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import pandas as pd

from .config import TANK_DIR

TANK_REQUIRED_FILES = [
    "RTCalIniS.exe",
    "Case.txt",
    "classification.txt",
    "Kalmanparameter.txt",
    "localoutlierfactor.csv",
    "optimalparameters.txt",
    "parameter.dat",
    "rc1.DAT",
    "RTparameters.txt",
    "Thiessen_1.csv",
    "Thiessen_2.csv",
    "Thiessen_3.csv",
    "Thiessen_T.csv",
]


def _write_rain_gauge_csv(df_op: pd.DataFrame, dst_csv: Path) -> None:
    """Write RainGauge.csv in the exact CP950 format expected by RTCalIniS.exe."""
    df = df_op.sort_values("時間").reset_index(drop=True)
    lines = [
        "12,,,,,,,,,,,,,,",
        "time,大條埔,平坑,大竹坑,南化大壩,WRA_三角南山,WRA_甲仙2,WRA_大竹坑,WRA_關山,CWB_甲仙,CWB_表湖,CWB_北寮,CWB_菜瓜坪,20731201,TWC6w005",
    ]

    def _r(row, col: str) -> str:
        val = row.get(col)
        if val is None or pd.isna(val):
            return "0"
        f = float(val)
        return str(int(f)) if f == int(f) else f"{f:g}"

    def _wl(row) -> str:
        val = row.get("關山水位")
        if val is None or pd.isna(val):
            return "-999"
        return f"{float(val):.2f}".rstrip("0").rstrip(".")

    for _, row in df.iterrows():
        dt = pd.to_datetime(row["時間"])
        t_str = f"{dt.year}/{dt.month}/{dt.day} {dt.hour:02d}:00"
        inflow = float(row.get("水庫進水流量(cms)", 0.0) or 0.0)
        parts = [
            t_str,
            _r(row, "大條埔"),
            _r(row, "平坑"),
            _r(row, "大竹坑"),
            _r(row, "南化大壩"),
            "-999",
            "-999",
            "-999",
            "-999",
            _r(row, "CWB_甲仙"),
            _r(row, "CWB_表湖"),
            _r(row, "CWB_北寮"),
            _r(row, "CWB_菜瓜坪"),
            f"{inflow:g}",
            _wl(row),
        ]
        lines.append(",".join(parts))

    dst_csv.write_text("\n".join(lines) + "\n", encoding="cp950")


def run_tank_model(
    df_op: pd.DataFrame,
    out_dir: Path,
    tank_src_dir: Path = TANK_DIR,
    timeout_sec: int = 60,
) -> Path:
    """Run RTCalIniS.exe in an isolated working directory and copy outflow.csv to `out_dir`."""
    work_dir = out_dir / "tank_work"
    work_dir.mkdir(parents=True, exist_ok=True)

    for fname in TANK_REQUIRED_FILES:
        src = tank_src_dir / fname
        if not src.exists():
            raise FileNotFoundError(f"Missing Tank Model file: {src}")
        dst = work_dir / fname
        if not dst.exists() or fname == "RTCalIniS.exe":
            shutil.copy2(src, dst)

    _write_rain_gauge_csv(df_op, work_dir / "RainGauge.csv")
    (work_dir / "RainForecast.txt").write_text("\n".join(["0.0"] * 72) + "\n", encoding="ascii")

    subprocess.run(
        [str(work_dir / "RTCalIniS.exe")],
        cwd=str(work_dir),
        check=True,
        timeout=timeout_sec,
        capture_output=True,
    )

    sim_out = work_dir / "outflow.csv"
    if not sim_out.exists():
        raise FileNotFoundError(f"RTCalIniS.exe finished without creating {sim_out}")

    final_out = out_dir / "outflow.csv"
    shutil.copy2(sim_out, final_out)
    return final_out
