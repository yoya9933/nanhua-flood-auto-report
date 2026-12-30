"""Module 3: Automated chart generation replacing Grapher & Surfer."""
from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.lines import Line2D
from matplotlib.patches import Patch
import numpy as np
import pandas as pd
from scipy.interpolate import RBFInterpolator

from .config import BRIEFING_CASES, BRIEFING_DIR, FIGURES_DIR, TANK_DIR

# Configure Traditional Chinese font on Windows
plt.rcParams["font.sans-serif"] = ["Microsoft JhengHei", "PMingLiU", "DFKai-SB", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 300


def _clean_axes(ax: plt.Axes) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def _format_grapher_dates(ax: plt.Axes, interval_hours: int = 24, hour_tick: int | None = 1) -> None:
    if hour_tick is not None:
        ax.xaxis.set_major_locator(mdates.HourLocator(byhour=[hour_tick]))
    else:
        ax.xaxis.set_major_locator(mdates.DayLocator())
    ax.xaxis.set_minor_locator(mdates.HourLocator(interval=6))

    def _fmt(x, pos=None):
        dt = mdates.num2date(x)
        return f"{dt.strftime('%b')}-{dt.day:02d}-{dt.hour}"

    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt))
    ax.tick_params(axis="x", labelsize=8)


def plot_fig1_2(df_op: pd.DataFrame, out_path: Path) -> Path:
    """Fig 1-2 & Fig 3-9: Reservoir water level and inflow/outflow operation hydrograph."""
    fig, (ax_top, ax_bot) = plt.subplots(
        2, 1, figsize=(10, 7.2), sharex=True, gridspec_kw={"height_ratios": [1.0, 2.5], "hspace": 0.08}
    )

    t = pd.to_datetime(df_op["時間"])
    wl = df_op["起始水位(M)"].to_numpy(dtype=float)
    inflow = df_op["水庫進水流量(cms)"].to_numpy(dtype=float)
    outflow = df_op["水庫總放水量(cms)"].to_numpy(dtype=float)
    intake = df_op["取水口取水量(cms)"].to_numpy(dtype=float)
    intake_silt = df_op["取水口取水+防淤隧道放水量(cms)"].to_numpy(dtype=float)

    # Top: Water level (keep 179.6..180.8 for 0822 range, auto-scale if outside)
    ax_top.plot(t, wl, color="black", linewidth=1.8, label="水庫水位")
    ax_top.axhline(180.0, color="gray", linestyle=(0, (6, 6)), linewidth=1.1)
    wl_lo = float(min(np.nanmin(wl), 180.0))
    wl_hi = float(max(np.nanmax(wl), 180.0))
    if 179.6 <= wl_lo and wl_hi <= 180.8:
        ax_top.set_ylim(179.6, 180.85)
        ax_top.set_yticks([179.6, 180.0, 180.4, 180.8])
        ax_top.set_yticklabels(["179.6", "180", "180.4", "180.8"], fontsize=8)
        ax_top.set_yticks(np.arange(179.6, 180.85, 0.2), minor=True)
    else:
        step_wl = 0.2 if (wl_hi - wl_lo) <= 1.2 else 0.5
        y_lo = float(np.floor(wl_lo / step_wl) * step_wl)
        y_hi = float(np.ceil(wl_hi / step_wl) * step_wl)
        if y_hi - y_lo < step_wl:
            y_hi = y_lo + step_wl
        ax_top.set_ylim(y_lo, y_hi + step_wl * 0.1)
        ticks_wl = np.arange(y_lo, y_hi + step_wl * 0.01, step_wl)
        ax_top.set_yticks(ticks_wl)
        ax_top.set_yticklabels([f"{v:.1f}" if abs(v - round(v)) > 1e-6 else f"{int(round(v))}" for v in ticks_wl], fontsize=8)
    ax_top.set_ylabel("水庫水位 (El. m)", fontsize=10)
    _clean_axes(ax_top)
    ax_top.spines["bottom"].set_visible(False)
    ax_top.tick_params(axis="x", which="both", bottom=False, labelbottom=False)

    # Bottom: Flow hydrograph (stacked visual via layered opaque fill_between)
    ax_bot.fill_between(
        t, 0, intake_silt, facecolor="white", edgecolor="#999999", hatch="....", linewidth=0.0, zorder=1
    )
    ax_bot.plot(t, intake_silt, color="#FF00FF", linestyle=(0, (4, 2, 1, 2)), linewidth=1.4, zorder=2)

    ax_bot.fill_between(t, 0, intake, facecolor="#FFFF00", edgecolor="none", zorder=3)
    ax_bot.plot(t, intake, color="#FF00FF", linestyle=(0, (4, 3)), linewidth=1.2, zorder=4)

    ax_bot.plot(t, outflow, color="#FF00FF", linestyle="-", linewidth=1.6, zorder=5)
    ax_bot.plot(t, inflow, color="#0000FF", linestyle="-", linewidth=1.8, zorder=6)

    max_q = float(max(np.nanmax(inflow), np.nanmax(outflow), np.nanmax(intake_silt), 1.0))
    if 450.0 < max_q <= 700.0:
        y_top, step_q = 700, 100
    else:
        if max_q <= 60:
            step_q = 10
        elif max_q <= 140:
            step_q = 20
        elif max_q <= 350:
            step_q = 50
        else:
            step_q = 100
        y_top = int(np.ceil(max_q * 1.25 / step_q) * step_q)
    ax_bot.set_ylim(0, y_top)
    ax_bot.set_yticks(range(0, y_top + 1, step_q))
    ax_bot.set_yticks(range(0, y_top + 1, max(1, step_q // 2)), minor=True)
    ax_bot.tick_params(axis="y", labelsize=8)
    ax_bot.set_ylabel("水庫進出水流量 (m³/s)", fontsize=10)
    _clean_axes(ax_bot)

    x_min = t.min() - pd.Timedelta(hours=2)
    x_max = t.max() + pd.Timedelta(hours=4)
    ax_bot.set_xlim(x_min, x_max)
    _format_grapher_dates(ax_bot, hour_tick=1)

    # Unified legend in upper-left of bottom subplot
    handles = [
        Line2D([0], [0], color="black", lw=1.8, label="水庫水位"),
        Line2D([0], [0], color="#0000FF", lw=1.8, label="水庫進流"),
        Line2D([0], [0], color="#FF00FF", lw=1.6, label="水庫出流"),
        Patch(facecolor="white", edgecolor="#FF00FF", hatch="....", linestyle=(0, (4, 2, 1, 2)), label="防淤隧道放水"),
        Patch(facecolor="#FFFF00", edgecolor="#FF00FF", linestyle=(0, (4, 3)), label="南化淨水場取水+茅埔取水(支援高雄)"),
    ]
    ax_bot.legend(handles=handles, loc="upper left", frameon=True, facecolor="white", edgecolor="black", fontsize=8.5)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, bbox_inches="tight", dpi=300)
    plt.close(fig)
    return out_path


def plot_fig2_1(df_cmp: pd.DataFrame, out_path: Path) -> Path:
    """Fig 2-1: Rolling 72-hour forecast vs observed rainfall comparison."""
    fig, (ax_top, ax_bot) = plt.subplots(
        2, 1, figsize=(10, 7.4), sharex=True, gridspec_kw={"height_ratios": [1.0, 2.3], "hspace": 0.14}
    )

    t = pd.to_datetime(df_cmp["時間"])
    rain_hr = df_cmp["水庫觀測降雨量"].fillna(0).to_numpy(dtype=float)
    obs72 = df_cmp["未來72小時觀測總雨量"].to_numpy(dtype=float)
    fcst72 = df_cmp["未來72小時預報總雨量"].to_numpy(dtype=float)
    obs_p75 = df_cmp["觀測+75"].to_numpy(dtype=float)
    obs_m75 = df_cmp["觀測-75"].to_numpy(dtype=float)

    # Top: inverted hourly rainfall bars
    ax_top.bar(t, rain_hr, width=1.0 / 24.0 * 0.85, color="#0000FF", edgecolor="#0000FF", label="觀測時雨量(mm/hr)")
    ax_top.set_ylim(30, 0)
    ax_top.set_yticks([0, 10, 20, 30])
    ax_top.tick_params(axis="y", labelsize=8)
    ax_top.set_ylabel("水庫集水區平均時降雨 (mm/hour)", fontsize=9.5)
    _clean_axes(ax_top)
    ax_top.spines["bottom"].set_visible(False)
    ax_top.spines["top"].set_visible(True)
    ax_top.tick_params(axis="x", which="both", bottom=False, labelbottom=False)

    # Bottom: 72h totals
    l_obs, = ax_bot.plot(t, obs72, color="#0000FF", lw=1.6, label="逐時之未來72小時觀測總雨量(mm/72-hours)")
    ax_bot.plot(t, obs_p75, color="#0000FF", lw=1.0, ls="--")
    ax_bot.plot(t, obs_m75, color="#0000FF", lw=1.0, ls="--")
    l_fcst, = ax_bot.plot(t, fcst72, color="#FF0000", lw=1.6, label="逐時之未來72小時預測總雨量(mm/72-hours)-QPESUMS+WRF")

    # Briefing markers
    m_br = df_cmp["提供簡報時刻"].notna()
    l_br = ax_bot.scatter(
        t[m_br], df_cmp.loc[m_br, "提供簡報時刻"],
        facecolors="none", edgecolors="black", s=40, linewidths=1.5, zorder=6,
        label="簡報提供時刻之未來72小時預測總雨量(mm/72-hours)-QPESUMS+WRF",
    )
    for ti, val in zip(t[m_br], df_cmp.loc[m_br, "提供簡報時刻"]):
        ax_bot.annotate(f"{val:.1f}" if val % 1 else f"{int(val)}", (ti, val), textcoords="offset points", xytext=(0, 6), ha="center", color="red", fontsize=8)

    # EC & GFS markers
    if "EC" in df_cmp.columns:
        m_ec = df_cmp["EC"].notna()
        ax_bot.scatter(t[m_ec], df_cmp.loc[m_ec, "EC"], marker="*", color="#800080", s=55, zorder=5)
        for ti, val in zip(t[m_ec], df_cmp.loc[m_ec, "EC"]):
            ax_bot.annotate(f"{int(round(val))}", (ti, val), textcoords="offset points", xytext=(0, 5), ha="center", color="#800080", fontsize=8)

    if "GFS" in df_cmp.columns:
        m_gfs = df_cmp["GFS"].notna()
        ax_bot.scatter(t[m_gfs], df_cmp.loc[m_gfs, "GFS"], marker="P", color="#006600", s=45, zorder=5)
        for ti, val in zip(t[m_gfs], df_cmp.loc[m_gfs, "GFS"]):
            ax_bot.annotate(f"{int(round(val))}", (ti, val), textcoords="offset points", xytext=(0, -11), ha="center", color="#006600", fontsize=8)

    ax_bot.set_ylim(0, 800)
    ax_bot.set_yticks([0, 200, 400, 600, 800])
    ax_bot.set_yticks(range(0, 801, 100), minor=True)
    ax_bot.tick_params(axis="y", labelsize=8)
    ax_bot.set_ylabel("逐時統計之未來72小時雨量 (mm/72hours)", fontsize=9.5)
    _clean_axes(ax_bot)
    _format_grapher_dates(ax_bot, hour_tick=23)

    # Combined legend at top of bottom subplot
    handles = [
        Patch(facecolor="#0000FF", edgecolor="#0000FF", label="觀測時雨量(mm/hr)"),
        l_obs,
        l_fcst,
        l_br,
    ]
    ax_bot.legend(handles=handles, loc="upper center", bbox_to_anchor=(0.48, 1.15), frameon=True, facecolor="white", edgecolor="black", fontsize=8)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, bbox_inches="tight", dpi=300)
    plt.close(fig)
    return out_path


def plot_fig2_2(df_cmp: pd.DataFrame, out_path: Path) -> Path:
    """Fig 2-2: Rolling 6-hour forecast vs observed rainfall comparison."""
    fig, ax = plt.subplots(figsize=(10, 4.2))
    t = pd.to_datetime(df_cmp["時間"])
    obs6 = df_cmp["未來6小時觀測總雨量"].to_numpy(dtype=float)
    fcst6 = df_cmp["未來6小時預報總雨量"].to_numpy(dtype=float)

    ax.plot(t, obs6, color="#0000FF", lw=1.6, label="逐時之未來6小時觀測總雨量(mm/6-hours)")
    ax.plot(t, fcst6, color="#FF0000", lw=1.6, label="逐時之未來6小時預測總雨量(mm/6-hours)-QPESUMS+WRF")

    ax.set_ylim(0, 120)
    ax.set_yticks([0, 40, 80, 120])
    ax.set_yticks(range(0, 121, 20), minor=True)
    ax.tick_params(axis="y", labelsize=8)
    ax.set_ylabel("逐時統計之未來6小時總雨量 (mm/6hours)", fontsize=9.5)
    _clean_axes(ax)
    _format_grapher_dates(ax, hour_tick=23)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="black", fontsize=8.5)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, bbox_inches="tight", dpi=300)
    plt.close(fig)
    return out_path


def plot_fig3_1(df_stations: pd.DataFrame, out_path: Path) -> Path:
    """Fig 3-1: Spatial rainfall contour map using RBF interpolation from the 7 rain gauges."""
    lons = df_stations["lon"].to_numpy(dtype=float)
    lats = df_stations["lat"].to_numpy(dtype=float)
    vals = df_stations["total_rain_mm"].to_numpy(dtype=float)

    grid_x = np.linspace(120.50, 120.66, 160)
    grid_y = np.linspace(23.06, 23.26, 200)
    gx, gy = np.meshgrid(grid_x, grid_y)

    # RBF thin-plate-spline interpolation (produces smooth Surfer-like contours)
    pts = np.column_stack([lons, lats])
    rbf = RBFInterpolator(pts, vals, kernel="thin_plate_spline", smoothing=0.0)
    gz = rbf(np.column_stack([gx.ravel(), gy.ravel()])).reshape(gx.shape)

    # Surfer Rainbow colormap: violet -> blue -> cyan -> green -> yellow -> orange -> red
    surfer_rainbow = LinearSegmentedColormap.from_list(
        "surfer_rainbow",
        ["#8B45FF", "#0000FF", "#00AAFF", "#00FF00", "#FFFF00", "#FF8800", "#FF0000"],
    )

    fig, ax = plt.subplots(figsize=(7.8, 6.8))
    vmin, vmax = float(vals.min()), float(vals.max())
    cf = None
    if 570.0 <= vmin and vmax <= 730.0 and (vmax - vmin) >= 50.0:
        levels_fill = np.arange(580, 730, 5)
        cf = ax.contourf(gx, gy, gz, levels=levels_fill, cmap=surfer_rainbow, extend="both")
        ax.contour(gx, gy, gz, levels=levels_fill, colors="black", linewidths=0.45)
        major_levels = np.arange(580, 730, 25)
        cs_maj = ax.contour(gx, gy, gz, levels=major_levels, colors="black", linewidths=1.1)
        ax.clabel(cs_maj, fmt="%d", fontsize=8, inline=True)
        cbar_ticks = np.arange(580, 721, 10)
    elif (vmax - vmin) < 1.0:
        ax.set_facecolor("#EFE8FF")
        ax.text(
            0.5, 0.96, f"本期間各站總雨量為 {vmin:.1f} ~ {vmax:.1f} mm（無顯著空間梯度）",
            transform=ax.transAxes, ha="center", va="top", fontsize=9,
            bbox=dict(boxstyle="round,pad=0.3", facecolor="white", edgecolor="#666666"),
        )
        cbar_ticks = None
    else:
        lo = float(np.floor(vmin))
        hi = float(np.ceil(vmax))
        levels_fill = np.linspace(lo, hi, 26)
        cf = ax.contourf(gx, gy, gz, levels=levels_fill, cmap=surfer_rainbow, extend="both")
        ax.contour(gx, gy, gz, levels=levels_fill, colors="black", linewidths=0.45)
        major_levels = np.linspace(lo, hi, 6)
        cs_maj = ax.contour(gx, gy, gz, levels=major_levels, colors="black", linewidths=1.1)
        ax.clabel(cs_maj, fmt="%.0f" if (hi - lo) >= 10 else "%.1f", fontsize=8, inline=True)
        cbar_ticks = np.linspace(lo, hi, 9)

    # Plot station markers and labels
    ax.scatter(lons, lats, marker="^", color="black", s=35, zorder=5)
    for _, row in df_stations.iterrows():
        offset = (-6, 5) if "北寮" in row["name"] else (4, 3)
        label = row["name"] if (570.0 <= vmin and vmax <= 730.0 and (vmax - vmin) >= 50.0) else f"{row['name']}\n({row['total_rain_mm']:.1f} mm)"
        ax.annotate(
            label,
            (row["lon"], row["lat"]),
            textcoords="offset points",
            xytext=offset,
            fontsize=8,
            color="#222222",
            zorder=6,
        )

    ax.set_xlim(120.50, 120.66)
    ax.set_ylim(23.06, 23.26)
    ax.set_xticks(np.arange(120.50, 120.661, 0.02))
    ax.set_yticks(np.arange(23.06, 23.261, 0.02))
    ax.tick_params(labelsize=8, top=True, right=True, direction="out")

    if cf is not None and cbar_ticks is not None:
        cbar = fig.colorbar(cf, ax=ax, shrink=0.75, pad=0.06)
        cbar.set_ticks(cbar_ticks)
        cbar.ax.tick_params(labelsize=8)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, bbox_inches="tight", dpi=300)
    plt.close(fig)
    return out_path


def _read_tank_outflow(csv_path: Path) -> pd.DataFrame:
    for enc in ("utf-8-sig", "cp950"):
        try:
            df = pd.read_csv(csv_path, encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    df.columns = [c.strip() for c in df.columns]
    # Clean whitespace in date strings like "2026/ 8/18   9:00  "
    df["時間"] = pd.to_datetime(df["時間"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip())
    return df


def plot_fig3_2(
    outflow_csv: Path,
    out_path: Path,
    start_date: str | None = None,
    end_date: str | None = None,
) -> Path:
    """Fig 3-2: Post-event rainfall and inflow hydrograph (observed vs Tank Model simulated)."""
    df = _read_tank_outflow(outflow_csv)
    if start_date and end_date and not (start_date == "2026-08-21" and end_date == "2026-08-26"):
        t_lo = pd.to_datetime(f"{start_date} 01:00:00")
        t_hi = pd.to_datetime(end_date) + pd.Timedelta(days=1)
        sub = df[(df["時間"] >= t_lo) & (df["時間"] <= t_hi)]
        if not sub.empty:
            df = sub.reset_index(drop=True)

    t = df["時間"]
    obs = pd.to_numeric(df["觀測流量"], errors="coerce").to_numpy(dtype=float)
    sim = pd.to_numeric(df["模擬流量"], errors="coerce").to_numpy(dtype=float)
    rain = pd.to_numeric(df["平均雨量"], errors="coerce").fillna(0.0).to_numpy(dtype=float)

    fig, (ax_top, ax_bot) = plt.subplots(
        2, 1, figsize=(10, 7.0), sharex=True, gridspec_kw={"height_ratios": [1.0, 2.2], "hspace": 0.05}
    )

    max_rain = float(np.nanmax(rain)) if len(rain) else 0.0
    if max_rain > 25.0:
        rain_top, rain_step = 50, 10
    elif max_rain > 12.0:
        rain_top, rain_step = 30, 10
    elif max_rain > 5.0:
        rain_top, rain_step = 15, 5
    else:
        rain_top, rain_step = 10, 2

    ax_top.bar(t, rain, width=1.0 / 24.0 * 0.85, color="#0000FF", edgecolor="#0000FF")
    ax_top.set_ylim(rain_top, 0)
    ax_top.set_yticks(range(0, rain_top + 1, rain_step))
    ax_top.tick_params(axis="y", labelsize=8)
    ax_top.set_ylabel("觀測時雨量 (mm)", fontsize=9.5)
    _clean_axes(ax_top)
    ax_top.spines["bottom"].set_visible(False)
    ax_top.spines["top"].set_visible(True)
    ax_top.tick_params(axis="x", which="both", bottom=False, labelbottom=False)

    ax_bot.scatter(t, obs, marker="D", s=14, color="#FF0000", label="觀測流量", zorder=4)
    ax_bot.plot(t, sim, color="#0000FF", lw=1.2, label="模擬流量", zorder=3)
    max_q = float(max(np.nanmax(obs), np.nanmax(sim), 1.0))
    if max_q > 450.0:
        q_top, q_step = 800, 200
    else:
        step_q = 10 if max_q <= 60 else (20 if max_q <= 140 else (50 if max_q <= 350 else 100))
        q_top = int(np.ceil(max_q * 1.25 / step_q) * step_q)
        q_step = step_q
    ax_bot.set_ylim(0, q_top)
    ax_bot.set_yticks(range(0, q_top + 1, q_step))
    ax_bot.set_yticks(range(0, q_top + 1, max(1, q_step // 2)), minor=True)
    ax_bot.tick_params(axis="y", labelsize=8)
    ax_bot.set_ylabel("水庫入流量 (m³/s)", fontsize=9.5)
    _clean_axes(ax_bot)
    _format_grapher_dates(ax_bot, hour_tick=23)

    handles = [
        Line2D([0], [0], marker="D", color="w", markerfacecolor="#FF0000", markersize=5, label="觀測流量"),
        Line2D([0], [0], color="#0000FF", lw=1.2, label="模擬流量"),
        Patch(facecolor="#0000FF", edgecolor="#0000FF", label="觀測時雨量"),
    ]
    ax_bot.legend(handles=handles, loc="upper left", frameon=True, facecolor="white", edgecolor="black", fontsize=8.5)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, bbox_inches="tight", dpi=300)
    plt.close(fig)
    return out_path


def plot_fig3_3_to_3_8(briefing_dir: Path = BRIEFING_DIR, out_dir: Path = FIGURES_DIR) -> list[Path]:
    """Fig 3-3 .. Fig 3-8: Real-time briefing rainfall-runoff simulation & forecast hydrographs."""
    generated: list[Path] = []
    for case in BRIEFING_CASES:
        csv_path = briefing_dir / case["csv"]
        if not csv_path.exists():
            continue
        df = _read_tank_outflow(csv_path)
        t = df["時間"]
        obs = pd.to_numeric(df["觀測流量"], errors="coerce")
        sim = pd.to_numeric(df["模擬流量"], errors="coerce")

        fig, ax = plt.subplots(figsize=(10, 3.8))
        valid_obs = obs.notna() & (obs > 0)
        if valid_obs.any():
            last_obs = int(np.where(valid_obs)[0][-1]) + 1
            ax.scatter(t.iloc[:last_obs], obs.iloc[:last_obs], marker="D", s=14, color="#FF0000", label="觀測流量", zorder=4)
        ax.plot(t, sim, color="#0000FF", lw=1.2, label="模擬流量", zorder=3)

        ax.set_ylim(*case["ylim"])
        ax.set_ylabel("水庫入流量 (m³/s)", fontsize=9.5)
        ax.tick_params(axis="y", labelsize=8)
        _clean_axes(ax)
        _format_grapher_dates(ax, hour_tick=int(t.iloc[0].hour))
        ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="black", fontsize=8.5)

        out_path = out_dir / f"{case['fig']}.png"
        out_path.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(out_path, bbox_inches="tight", dpi=300)
        plt.close(fig)
        generated.append(out_path)
    return generated


def _csv_overlaps_window(csv_path: Path, t_start: pd.Timestamp, t_end: pd.Timestamp) -> bool:
    if not csv_path.exists():
        return False
    df = _read_tank_outflow(csv_path)
    if df.empty:
        return False
    return bool(df["時間"].min() <= t_end and df["時間"].max() >= t_start)


def generate_all_charts(
    df_op: pd.DataFrame,
    df_stations: pd.DataFrame,
    df_rain_cmp: pd.DataFrame | None = None,
    figures_dir: Path = FIGURES_DIR,
    start_date: str | None = None,
    end_date: str | None = None,
    tank_outflow_csv: Path | None = None,
) -> list[Path]:
    """Generate applicable report charts into `figures_dir` for the given event window."""
    figures_dir.mkdir(parents=True, exist_ok=True)
    t_start = pd.to_datetime(df_op["時間"]).min()
    t_end = pd.to_datetime(df_op["時間"]).max()

    paths: list[Path] = []
    paths.append(plot_fig1_2(df_op, figures_dir / "fig1_2.png"))
    paths.append(plot_fig3_1(df_stations, figures_dir / "fig3_1.png"))

    if df_rain_cmp is not None and not df_rain_cmp.empty:
        rc_t = pd.to_datetime(df_rain_cmp["時間"])
        if rc_t.min() <= t_end and rc_t.max() >= t_start:
            paths.append(plot_fig2_1(df_rain_cmp, figures_dir / "fig2_1.png"))
            paths.append(plot_fig2_2(df_rain_cmp, figures_dir / "fig2_2.png"))

    tank_csv = tank_outflow_csv or (TANK_DIR / "outflow.csv")
    if _csv_overlaps_window(tank_csv, t_start, t_end):
        paths.append(plot_fig3_2(tank_csv, figures_dir / "fig3_2.png", start_date=start_date, end_date=end_date))

    # Only generate briefing charts fig3_3..fig3_8 if the briefing CSVs match the event window
    if any(_csv_overlaps_window(BRIEFING_DIR / c["csv"], t_start, t_end) for c in BRIEFING_CASES):
        # Also verify the event window overlaps the actual 0822 briefing period (2026-08-21..08-26)
        if t_end >= pd.Timestamp("2026-08-21 01:00:00") and t_start <= pd.Timestamp("2026-08-27 00:00:00"):
            paths.extend(plot_fig3_3_to_3_8(BRIEFING_DIR, figures_dir))

    return paths
