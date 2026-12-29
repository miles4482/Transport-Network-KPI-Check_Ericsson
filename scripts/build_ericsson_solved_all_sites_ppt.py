#!/usr/bin/env python3
"""Solved Ericsson sites on the daily FEG and OSS long trend through 23 Dec 2026.

Every site with both FEG and OSS is checked. A site is solved only when
both trends agree on 19–23 Dec versus 28 Oct–1 Nov. 24–26 Dec are excluded:
FEG daily Max DL sum median up by 15 Mbps and 15%, and every December day
at least 10 Mbps above the October median; DL user throughput up by 1 Mbps
and 10%, and at least 0.3 Mbps above September; volume not down by more
than 5%. All bands are included: L900, L1800, L2100, and L2600. UL is not used.
"""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.patches import Patch
import numpy as np
import pandas as pd
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
FEG = Path("/tmp/eric_feg_site_daily.pkl")
OSS = Path("/tmp/eric_oss_all_bands_daily.pkl")
BOOK = ROOT / "FEGE_Choked_Flat_Sites_Ericsson_v42.xlsx"
CHARTS = Path("/tmp/eric_solved_all_charts")
OUT = ROOT / "Solved_Sites_Ericsson_LongTrend_v20.pptx"
OSS_RAW = Path("/tmp/eric_raw/oss")
CELL_CACHE = Path("/tmp/eric_solved_cells_site_windows_v20.pkl")
CELL_DAILY = Path("/tmp/eric_solved_cells_daily_all_bands_v19.pkl")

PRE_START = pd.Timestamp("2026-10-28")
PRE_END = pd.Timestamp("2026-11-01")
LATE_START = pd.Timestamp("2026-12-19")
LATE_END = pd.Timestamp("2026-12-23")
TREND_END = pd.Timestamp("2026-12-23")
EARLIER_START = pd.Timestamp("2026-12-03")
EARLIER_END = pd.Timestamp("2026-12-09")
SEP_START = pd.Timestamp("2026-09-01")
SEP_END = pd.Timestamp("2026-09-30")

NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x33, 0x33, 0x33)
CREAM = RGBColor(0xFF, 0xF2, 0xCC)
GREEN = RGBColor(0x54, 0x82, 0x35)


def _issue_sites() -> dict[str, dict]:
    book = load_workbook(BOOK, read_only=True, data_only=True)
    rows = {}
    for row in book["1. Site List_SiteLevel"].iter_rows(min_row=5, max_col=7, values_only=True):
        if isinstance(row[0], (int, float)) and row[1] and row[5] and row[5] != "Non Issue":
            rows[str(row[1]).strip()] = {
                "tech": row[2] or "",
                "site_type": row[3] or "",
                "category": row[5] or "",
                "severity": row[6] or "",
            }
    book.close()
    return rows


def _tx_increase_date(series: pd.Series):
    """Latest sustained TX BW step. A later step replaces an earlier one."""
    series = series.sort_index()
    series = series[series.index <= TREND_END]
    steps = []
    search = pd.Timestamp("2026-10-01")
    base_start = pd.Timestamp("2026-09-01")
    last_start = TREND_END - pd.Timedelta(days=7)
    while search <= last_start:
        window = series.loc[max(base_start, search - pd.Timedelta(days=14)) : search - pd.Timedelta(days=1)].dropna()
        if len(window) < 7:
            search += pd.Timedelta(days=1)
            continue
        base = float(window.median())
        found = None
        threshold = base + max(15.0, 0.15 * base)
        for day in pd.date_range(search, last_start, freq="D"):
            hold = series.loc[day : day + pd.Timedelta(days=6)].dropna()
            later = series.loc[day:TREND_END].dropna()
            if base <= 0 or len(hold) < 5 or later.empty:
                continue
            if float(hold.median()) >= threshold and float(later.median()) >= base + max(10.0, 0.10 * base):
                found = day
                break
        if found is None:
            break
        step_day = found
        for day in pd.date_range(found, min(found + pd.Timedelta(days=6), TREND_END), freq="D"):
            value = series.get(day, float("nan"))
            if np.isfinite(value) and float(value) >= threshold:
                step_day = day
                break
        steps.append(step_day)
        base_start = step_day + pd.Timedelta(days=7)
        search = step_day + pd.Timedelta(days=14)
    return steps[-1] if steps else None


def _site_windows(step):
    step = pd.Timestamp(step)
    return (
        step - pd.Timedelta(days=5),
        step - pd.Timedelta(days=1),
        step + pd.Timedelta(days=3),
        step + pd.Timedelta(days=7),
    )


def score():
    feg = pd.read_pickle(FEG)
    oss = pd.read_pickle(OSS)
    feg["day"] = pd.to_datetime(feg["day"])
    oss["day"] = pd.to_datetime(oss["day"])
    feg = feg[feg.day <= TREND_END]
    oss = oss[oss.day <= TREND_END]
    issue = _issue_sites()
    sites = sorted(set(feg["Site Name"]) & set(oss["Site Name"]))
    oss_sep = oss[(oss.day >= SEP_START) & (oss.day <= SEP_END)].groupby("Site Name").tp.mean()
    feg_by = {site: part.sort_values("day") for site, part in feg.groupby("Site Name")}
    oss_by = {site: part.sort_values("day") for site, part in oss.groupby("Site Name")}
    rows = []
    for site in sites:
        series = feg_by[site].set_index("day")["dl"]
        step = _tx_increase_date(series)
        if step is None:
            continue
        pre_start, pre_end, post_start, post_end = _site_windows(step)
        feg_pre = feg_by[site][(feg_by[site].day >= pre_start) & (feg_by[site].day <= pre_end) & (feg_by[site].dl > 0)]
        feg_post = feg_by[site][(feg_by[site].day >= post_start) & (feg_by[site].day <= post_end) & (feg_by[site].dl > 0)]
        feg_late = feg_by[site][(feg_by[site].day >= LATE_START) & (feg_by[site].day <= LATE_END) & (feg_by[site].dl > 0)]
        oss_pre = oss_by[site][(oss_by[site].day >= pre_start) & (oss_by[site].day <= pre_end) & oss_by[site].tp.notna()]
        oss_post = oss_by[site][(oss_by[site].day >= post_start) & (oss_by[site].day <= post_end) & oss_by[site].tp.notna() & (oss_by[site].vol > 0)]
        oss_late = oss_by[site][(oss_by[site].day >= LATE_START) & (oss_by[site].day <= LATE_END) & oss_by[site].tp.notna() & (oss_by[site].vol > 0)]
        if min(len(feg_pre), len(feg_post), len(oss_pre), len(oss_post), len(feg_late), len(oss_late)) < 4:
            continue
        rx0 = float(feg_pre.dl.median())
        rx1 = float(feg_post.dl.median())
        rxmin = float(feg_post.dl.min())
        tp0 = float(oss_pre.tp.mean())
        tp1 = float(oss_post.tp.mean())
        vol0 = float(oss_pre.vol.mean())
        vol1 = float(oss_post.vol.mean())
        tp_late = float(oss_late.tp.mean())
        vol_late = float(oss_late.vol.mean())
        rx_late = float(feg_late.dl.median())
        tpsep = float(oss_sep.loc[site]) if site in oss_sep.index else float("nan")
        volume_ok = vol0 > 0 and vol1 >= vol0 * 0.96 and vol_late >= vol0 * 0.96
        tx = (
            (rx1 - rx0) >= 15
            and rx1 >= rx0 * 1.15
            and rxmin >= rx0 + 10
            and rx_late >= rx0 + 10
            and rx_late >= rx0 * 1.15
        )
        oss_ok = (
            (tp1 - tp0) >= 1
            and tp1 >= tp0 * 1.10
            and tp_late >= tp0 + 1
            and tp_late >= tp0 * 1.10
            and np.isfinite(tpsep)
            and tp1 >= tpsep + 0.3
            and volume_ok
        )
        meta = issue.get(site, {})
        rows.append(
            {
                "site": site,
                "issue": site in issue,
                "tech": meta.get("tech", ""),
                "category": meta.get("category", "Not on issue list"),
                "severity": meta.get("severity", ""),
                "rx0": rx0,
                "rx1": rx1,
                "rxmin": rxmin,
                "tp0": tp0,
                "tp1": tp1,
                "tpsep": tpsep,
                "vol0": vol0,
                "vol1": vol1,
                "tx": bool(tx),
                "oss": bool(oss_ok),
                "solved": bool(tx and oss_ok),
                "step": step,
                "pre_start": pre_start,
                "pre_end": pre_end,
                "post_start": post_start,
                "post_end": post_end,
            }
        )
    return pd.DataFrame(rows), feg_by, oss_by, len(issue)


def compress_pptx(path: Path) -> None:
    """Keep chart images small enough for the deck to stay under 15 MB."""
    tmp = path.with_suffix(".compressing.pptx")
    with ZipFile(path, "r") as src, ZipFile(tmp, "w", compression=ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("ppt/media/") and item.filename.lower().endswith(".png"):
                image = Image.open(BytesIO(data)).convert("RGB")
                packed = image.convert("P", palette=Image.Palette.ADAPTIVE, colors=128)
                buf = BytesIO()
                packed.save(buf, format="PNG", optimize=True)
                data = buf.getvalue()
            dst.writestr(item, data)
    tmp.replace(path)


def _set_run(paragraph, text, size, color, bold=False):
    paragraph.clear()
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = "Calibri"


def _fill(cell, hex_color):
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(hex_color)


def _header(slide, prs, title, subtitle):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.78))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.78), prs.slide_width, Inches(0.08))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GREEN
    stripe.line.fill.background()
    box = slide.shapes.add_textbox(Inches(0.28), Inches(0.08), Inches(12.6), Inches(0.36))
    _set_run(box.text_frame.paragraphs[0], title, 22, WHITE, True)
    sub = slide.shapes.add_textbox(Inches(0.30), Inches(0.44), Inches(12.6), Inches(0.28))
    _set_run(sub.text_frame.paragraphs[0], subtitle, 12, CREAM, False)


def _footer(slide, page, pages, text=None):
    num = slide.shapes.add_textbox(Inches(11.4), Inches(7.18), Inches(1.6), Inches(0.24))
    num.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    _set_run(num.text_frame.paragraphs[0], f"{page} / {pages}", 10, RGBColor(0x80, 0x80, 0x80), False)


FEG_COLOR = "#0B2545"
OCT_COLOR = "#C2410C"
DEC_COLOR = "#166534"
VOL_COLOR = "#475569"
TP_COLOR = "#9F1239"


def _style_axis(axis):
    axis.set_facecolor("#FFFFFF")
    axis.grid(axis="y", color="#CBD5E1", lw=0.7)
    axis.tick_params(labelsize=8, colors="#1E293B")
    axis.xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    axis.xaxis.set_major_locator(mdates.DayLocator(interval=14))
    for spine in axis.spines.values():
        spine.set_color("#334155")


def _bands(axis, pre_start=None, pre_end=None, post_start=None, post_end=None):
    if pre_start is None:
        return
    axis.axvspan(pre_start, pre_end, color="#F59E0B", alpha=0.28, zorder=0)
    axis.axvspan(post_start, post_end, color="#22C55E", alpha=0.28, zorder=0)


def _legend(axis, include_step=True, include_windows=True):
    handles = []
    if include_windows:
        handles.extend(
            [
                Patch(facecolor="#F59E0B", alpha=0.35, label="Pre"),
                Patch(facecolor="#22C55E", alpha=0.35, label="Post"),
            ]
        )
    if include_step:
        handles.append(Line2D([0], [0], color=STEP_COLOR, lw=1.6, ls=":", label="TX BW increase"))
    axis.legend(handles=handles, loc="upper left", fontsize=7, frameon=True, framealpha=0.92)


def _window_line(axis, days, values, start, end, color):
    mask = (days >= start) & (days <= end)
    axis.plot(days[mask], values[mask], color=color, lw=3.0, zorder=4)


STEP_COLOR = "#1D4ED8"


def _step_mark(axis, step):
    if step is None or pd.isna(step):
        return
    axis.axvline(pd.Timestamp(step), color=STEP_COLOR, lw=1.5, ls=":", zorder=5)


def _volume_scale(axis, values):
    series = pd.to_numeric(pd.Series(values), errors="coerce").dropna()
    series = series[series > 0]
    if series.empty:
        return
    low = float(series.min())
    high = float(series.max())
    span = max(high - low, high * 0.04)
    pad = max(span * 0.06, high * 0.015)
    bottom = low - pad
    if low <= pad:
        bottom = 0.0
    axis.set_ylim(bottom, high + pad)


def _chart(path, feg, oss, site, base, step, pre_start, pre_end, post_start, post_end):
    fig = plt.figure(figsize=(12.6, 4.15), facecolor="white")
    grid = fig.add_gridspec(2, 2, width_ratios=[1.15, 1], hspace=0.38, wspace=0.28)
    ax_feg = fig.add_subplot(grid[:, 0])
    ax_vol = fig.add_subplot(grid[0, 1])
    ax_tp = fig.add_subplot(grid[1, 1], sharex=ax_vol)

    days = pd.to_datetime(feg["day"])
    values = feg["dl"]
    ax_feg.plot(days, values, color=FEG_COLOR, lw=2.0, zorder=3)
    _window_line(ax_feg, days, values, pre_start, pre_end, OCT_COLOR)
    _window_line(ax_feg, days, values, post_start, post_end, DEC_COLOR)
    ax_feg.axhline(base, color="#64748B", lw=1.0, ls="--", zorder=2)
    _step_mark(ax_feg, step)
    ax_feg.set_title(f"{site}   ·   TX BW", loc="left", fontsize=11, color="#0B2545", fontweight="bold")
    ax_feg.set_ylabel("Mbps", fontsize=9, color="#0B2545")
    _bands(ax_feg, pre_start, pre_end, post_start, post_end)
    _style_axis(ax_feg)
    _legend(ax_feg)

    oss_days = pd.to_datetime(oss["day"])
    bar_colors = []
    for day in oss_days:
        if pre_start <= day <= pre_end:
            bar_colors.append(OCT_COLOR)
        elif post_start <= day <= post_end:
            bar_colors.append(DEC_COLOR)
        else:
            bar_colors.append(VOL_COLOR)
    ax_vol.bar(oss_days, oss["vol"], color=bar_colors, width=0.85, zorder=3)
    ax_vol.set_title("Data volume", loc="left", fontsize=11, color="#0B2545", fontweight="bold")
    ax_vol.set_ylabel("GB", fontsize=9, color="#0B2545")
    _step_mark(ax_vol, step)
    _bands(ax_vol, pre_start, pre_end, post_start, post_end)
    _style_axis(ax_vol)
    _volume_scale(ax_vol, oss["vol"])
    ax_vol.tick_params(labelbottom=False)
    _legend(ax_vol)

    tp = oss["tp"]
    ax_tp.plot(oss_days, tp, color=TP_COLOR, lw=2.2, zorder=3)
    _window_line(ax_tp, oss_days, tp, pre_start, pre_end, OCT_COLOR)
    _window_line(ax_tp, oss_days, tp, post_start, post_end, DEC_COLOR)
    ax_tp.set_title("DL user Throughput", loc="left", fontsize=11, color="#9F1239", fontweight="bold")
    ax_tp.set_ylabel("Mbps", fontsize=9, color="#9F1239")
    _step_mark(ax_tp, step)
    _bands(ax_tp, pre_start, pre_end, post_start, post_end)
    _style_axis(ax_tp)
    _legend(ax_tp)

    fig.savefig(path, dpi=120, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def _cell_chart(path, daily, site, cell, step, pre_start, pre_end, post_start, post_end):
    fig, axes = plt.subplots(2, 1, figsize=(12.4, 4.35), sharex=True, facecolor="white")
    days = pd.to_datetime(daily["day"])
    bar_colors = [OCT_COLOR if pre_start <= day <= pre_end else DEC_COLOR if post_start <= day <= post_end else VOL_COLOR for day in days]
    axes[0].bar(days, daily["vol"], color=bar_colors, width=0.85, zorder=3)
    axes[0].set_title(f"{site}   ·   {cell}   ·   Data volume", loc="left", fontsize=12, color="#0B2545", fontweight="bold")
    axes[0].set_ylabel("GB", fontsize=9)
    _volume_scale(axes[0], daily["vol"])
    tp = pd.to_numeric(daily["tp"], errors="coerce").replace([np.inf, -np.inf], np.nan)
    axes[1].plot(days, tp, color=TP_COLOR, lw=2.2, zorder=3)
    _window_line(axes[1], days, tp, pre_start, pre_end, OCT_COLOR)
    _window_line(axes[1], days, tp, post_start, post_end, DEC_COLOR)
    axes[1].set_title("DL user Throughput", loc="left", fontsize=12, color="#9F1239", fontweight="bold")
    axes[1].set_ylabel("Mbps", fontsize=9)
    for axis in axes:
        _step_mark(axis, step)
        _bands(axis, pre_start, pre_end, post_start, post_end)
        _style_axis(axis)
        _legend(axis)
    _volume_scale(axes[0], daily["vol"])
    fig.tight_layout()
    fig.savefig(path, dpi=110, facecolor="white")
    plt.close(fig)


def _cell_chart_compact(path, daily, site, cell, step, pre_start, pre_end, post_start, post_end):
    fig, axes = plt.subplots(2, 1, figsize=(6.15, 2.35), sharex=True, facecolor="white")
    days = pd.to_datetime(daily["day"])
    bar_colors = [OCT_COLOR if pre_start <= day <= pre_end else DEC_COLOR if post_start <= day <= post_end else VOL_COLOR for day in days]
    axes[0].bar(days, daily["vol"], color=bar_colors, width=0.85, zorder=3)
    axes[0].set_title(f"{cell}   ·   Data volume", loc="left", fontsize=8, color="#0B2545", fontweight="bold")
    axes[0].set_ylabel("GB", fontsize=7)
    _volume_scale(axes[0], daily["vol"])
    tp = pd.to_numeric(daily["tp"], errors="coerce").replace([np.inf, -np.inf], np.nan)
    axes[1].plot(days, tp, color=TP_COLOR, lw=1.5, zorder=3)
    _window_line(axes[1], days, tp, pre_start, pre_end, OCT_COLOR)
    _window_line(axes[1], days, tp, post_start, post_end, DEC_COLOR)
    axes[1].set_title("DL user Throughput", loc="left", fontsize=8, color="#9F1239", fontweight="bold")
    axes[1].set_ylabel("Mbps", fontsize=7)
    for axis in axes:
        _step_mark(axis, step)
        _bands(axis, pre_start, pre_end, post_start, post_end)
        _style_axis(axis)
        axis.tick_params(labelsize=6)
        axis.legend(
            handles=[
                Patch(facecolor="#F59E0B", alpha=0.35, label="Pre"),
                Patch(facecolor="#22C55E", alpha=0.35, label="Post"),
                Line2D([0], [0], color=STEP_COLOR, lw=1.2, ls=":", label="TX BW increase"),
            ],
            loc="upper left",
            fontsize=5,
            frameon=True,
            framealpha=0.9,
        )
    _volume_scale(axes[0], daily["vol"])
    fig.tight_layout(pad=0.25)
    fig.savefig(path, dpi=100, facecolor="white")
    plt.close(fig)


def _combined_series(solved_sites):
    feg = pd.read_pickle(FEG)
    oss = pd.read_pickle(OSS)
    feg["day"] = pd.to_datetime(feg["day"])
    oss["day"] = pd.to_datetime(oss["day"])
    feg = feg[feg.day <= TREND_END]
    oss = oss[oss.day <= TREND_END]
    feg = feg[feg["Site Name"].isin(solved_sites)]
    oss = oss[oss["Site Name"].isin(solved_sites)]
    feg_day = feg.groupby("day", as_index=False).dl.sum()
    oss_day = oss.groupby("day", as_index=False).agg(vol=("vol", "sum"), n=("n", "sum"), d=("d", "sum"))
    oss_day["tp"] = np.where(oss_day["d"] > 0, oss_day["n"] / oss_day["d"], np.nan)
    return feg_day, oss_day


def _combined_chart(path, feg_day, oss_day):
    fig, axes = plt.subplots(3, 1, figsize=(12.6, 5.55), sharex=True, facecolor="white")
    days = pd.to_datetime(feg_day["day"])
    axes[0].plot(days, feg_day["dl"], color=FEG_COLOR, lw=2.1, zorder=3)
    axes[0].set_title("Combined TX BW of the solved sites", loc="left", fontsize=12, color="#0B2545", fontweight="bold")
    axes[0].set_ylabel("Mbps", fontsize=9)

    oss_days = pd.to_datetime(oss_day["day"])
    axes[1].bar(oss_days, oss_day["vol"], color=VOL_COLOR, width=0.85, zorder=3)
    axes[1].set_title("Combined data volume", loc="left", fontsize=12, color="#0B2545", fontweight="bold")
    axes[1].set_ylabel("GB", fontsize=9)
    _volume_scale(axes[1], oss_day["vol"])

    axes[2].plot(oss_days, oss_day["tp"], color=TP_COLOR, lw=2.3, zorder=3)
    axes[2].set_title("Combined DL user Throughput", loc="left", fontsize=12, color="#9F1239", fontweight="bold")
    axes[2].set_ylabel("Mbps", fontsize=9)

    for axis in axes:
        _style_axis(axis)
        axis.legend(
            handles=[Line2D([0], [0], color=FEG_COLOR if axis is axes[0] else VOL_COLOR if axis is axes[1] else TP_COLOR, lw=2.2, label="TX BW" if axis is axes[0] else "Data volume" if axis is axes[1] else "DL user Throughput")],
            loc="upper left",
            fontsize=8,
            frameon=True,
        )
    fig.tight_layout()
    fig.savefig(path, dpi=120, facecolor="white")
    plt.close(fig)


def _clear_step(item, feg: pd.DataFrame, oss: pd.DataFrame) -> bool:
    """True when TX and throughput step up and stay up, like CMDBDB2."""
    if item.step is None or pd.isna(item.step):
        return False
    step = pd.Timestamp(item.step)
    if step > pd.Timestamp("2026-11-20"):
        return False
    feg_series = feg.set_index("day")["dl"].sort_index()
    oss_series = oss.set_index("day")["tp"].sort_index()
    pre = feg_series.loc["2026-09-01" : step - pd.Timedelta(days=1)]
    post = feg_series.loc[step:TREND_END]
    post_tp = oss_series.loc[step:TREND_END].dropna()
    if pre.empty or post.empty or post_tp.empty or float(pre.median()) <= 0:
        return False
    spread = float((pre.quantile(0.9) - pre.quantile(0.1)) / pre.median())
    feg_hold = float((post >= item.rx0 + 10).mean())
    tp_hold = float((post_tp >= item.tp0 + 1).mean())
    post_vs_pre = float(post.median() / pre.median())
    return spread <= 0.35 and feg_hold >= 0.85 and tp_hold >= 0.75 and post_vs_pre >= 1.15


def _add_site_slide(prs, blank, item, offset, total, png, page, pages, clear: bool):
    step = None if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step)
    where = f"{item.category}  ·  {item.severity}" if item.issue else "Solved site"
    slide = prs.slides.add_slide(blank)
    _header(slide, prs, f"Solved: {item.site}", "")
    slide.shapes.add_picture(str(png), Inches(0.18), Inches(0.96), Inches(12.95), Inches(4.15))
    notes = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.22), Inches(5.20), Inches(12.9), Inches(1.85))
    notes.fill.solid()
    notes.fill.fore_color.rgb = RGBColor(0xF7, 0xF9, 0xFB)
    notes.line.color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
    tf = notes.text_frame
    tf.word_wrap = True
    step_text = "" if step is None else f"TX BW increased on {step:%d %b}."
    tp_delta = item.tp1 - item.tp0
    vol_delta = item.vol1 - item.vol0
    vol_word = "up" if vol_delta > 0 else "down" if vol_delta < 0 else "held"
    sentences = [
        f"DL user Throughput up {tp_delta:.2f} Mbps. Data volume {vol_word} {abs(vol_delta):.0f} GB.",
        f"TX BW {item.rx0:.0f} → {item.rx1:.0f} Mbps. {step_text}",
        f"DL user Throughput {item.tp0:.2f} → {item.tp1:.2f} Mbps ({(item.tp1 / item.tp0 - 1) * 100:.0f}%).",
        f"Data volume {item.vol0:.0f} → {item.vol1:.0f} GB ({(item.vol1 / item.vol0 - 1) * 100:.0f}%). Pre {item.pre_start:%d %b}–{item.pre_end:%d %b}. Post {item.post_start:%d %b}–{item.post_end:%d %b}.",
    ]
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    for i, line in enumerate(sentences):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(2)
        _set_run(p, line, 13, RGBColor(0x9F, 0x12, 0x39) if i in (0, 2) else INK, i in (0, 2))
    _footer(slide, page, pages)


def _cell_daily(sites: set[str]) -> pd.DataFrame:
    if CELL_DAILY.exists():
        cached = pd.read_pickle(CELL_DAILY)
        if set(cached["site"]) <= sites and len(cached):
            return cached
    cols = [
        "Date",
        "Site Name",
        "EUtranCell Id",
        "Total Traffic (GB)",
        "Average User Throughput in DownLink (Mbps)_Num",
        "Average User Throughput in DownLink (Mbps)_Denom",
    ]
    frames = []
    for path in sorted(OSS_RAW.glob("*/*.csv")):
        part = pd.read_csv(path, usecols=cols)
        part = part[part["Site Name"].isin(sites)]
        frames.append(part)
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw = raw[raw.day <= TREND_END]
    raw["tp"] = raw["Average User Throughput in DownLink (Mbps)_Num"] / raw["Average User Throughput in DownLink (Mbps)_Denom"]
    daily = raw.rename(columns={"Site Name": "site", "EUtranCell Id": "cell", "Total Traffic (GB)": "vol"})
    daily = daily[["site", "cell", "day", "vol", "tp"]]
    daily.to_pickle(CELL_DAILY)
    return daily


def _solved_cells(sites: set[str], windows: dict) -> pd.DataFrame:
    if CELL_CACHE.exists():
        cached = pd.read_pickle(CELL_CACHE)
        if set(cached["site"]) <= sites and len(cached):
            return cached
    cols = [
        "Date",
        "Site Name",
        "EUtranCell Id",
        "Total Traffic (GB)",
        "Average User Throughput in DownLink (Mbps)_Num",
        "Average User Throughput in DownLink (Mbps)_Denom",
    ]
    frames = []
    for path in sorted(OSS_RAW.glob("*/*.csv")):
        part = pd.read_csv(path, usecols=cols)
        part = part[part["Site Name"].isin(sites)]
        frames.append(part)
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw = raw[raw.day <= TREND_END]
    raw = raw.rename(
        columns={
            "Total Traffic (GB)": "vol",
            "Average User Throughput in DownLink (Mbps)_Num": "n",
            "Average User Throughput in DownLink (Mbps)_Denom": "d",
        }
    )

    def _window(which):
        parts = []
        for site, bounds in windows.items():
            start, end = bounds[which]
            part = raw[(raw["Site Name"] == site) & (raw.day >= start) & (raw.day <= end)]
            parts.append(part)
        part = pd.concat(parts, ignore_index=True)
        grouped = part.groupby(["Site Name", "EUtranCell Id"], as_index=False).agg(n=("n", "sum"), d=("d", "sum"), vol=("vol", "mean"))
        grouped["tp"] = grouped["n"] / grouped["d"].where(grouped["d"] > 0)
        return grouped

    before = _window("pre")
    now = _window("post")
    cells = before.merge(now, on=["Site Name", "EUtranCell Id"], how="outer", suffixes=("_0", "_1"))
    cells = cells.sort_values(["tp_0", "Site Name", "EUtranCell Id"]).reset_index(drop=True)
    cells = cells.rename(columns={"Site Name": "site", "EUtranCell Id": "cell"})
    cells.to_pickle(CELL_CACHE)
    return cells


def _add_table(slide, headers, widths, rows, left, top, height, highlight=None):
    shape = slide.shapes.add_table(1 + len(rows), len(headers), left, top, Inches(sum(widths)), height)
    grid = shape.table
    for index, width in enumerate(widths):
        grid.columns[index].width = Inches(width)
    for col, text in enumerate(headers):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(cell.text_frame.paragraphs[0], text, 10, WHITE, True)
    for row_i, values in enumerate(rows, start=1):
        tone = "E2EFDA" if highlight and highlight[row_i - 1] else ("F7F9FB" if row_i % 2 else "FFFFFF")
        for col, text in enumerate(values):
            cell = grid.cell(row_i, col)
            _fill(cell, tone)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            _set_run(cell.text_frame.paragraphs[0], text, 10, INK, col in (1, 2))
    return grid


def _post_cells_higher(solved: pd.DataFrame) -> set[str]:
    """Sites whose post window has more cells than the pre window. All bands."""
    sites = set(solved["site"])
    cols = ["Date", "Site Name", "EUtranCell Id"]
    frames = []
    for path in sorted(OSS_RAW.glob("*/*.csv")):
        part = pd.read_csv(path, usecols=cols)
        part = part[part["Site Name"].isin(sites)]
        frames.append(part)
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw = raw[raw.day <= TREND_END]
    raw["cell"] = raw["EUtranCell Id"].astype(str).str.strip()
    drop = set()
    for item in solved.itertuples(index=False):
        part = raw[raw["Site Name"] == item.site]
        pre_n = part.loc[(part.day >= item.pre_start) & (part.day <= item.pre_end), "cell"].nunique()
        post_n = part.loc[(part.day >= item.post_start) & (part.day <= item.post_end), "cell"].nunique()
        if post_n > pre_n:
            drop.add(item.site)
    return drop


def _band_silent_in_pre(solved: pd.DataFrame) -> set[str]:
    """Sites where L1800 or L2100 volume is 0 in pre and above 0 in post."""
    sites = set(solved["site"])
    cols = ["Date", "Site Name", "EUtranCell Id", "Total Traffic (GB)"]
    frames = []
    for path in sorted(OSS_RAW.glob("*/*.csv")):
        part = pd.read_csv(path, usecols=cols)
        part = part[part["Site Name"].isin(sites)]
        frames.append(part)
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw = raw[raw.day <= TREND_END]
    raw["cell"] = raw["EUtranCell Id"].astype(str).str.strip()
    raw["vol"] = pd.to_numeric(raw["Total Traffic (GB)"], errors="coerce").fillna(0.0)
    token = raw["cell"].str[7:10]
    raw["band"] = "L1800"
    raw.loc[token.str.startswith("L09"), "band"] = "L900"
    raw.loc[token.str.startswith("L21"), "band"] = "L2100"
    raw.loc[token.str.startswith("L26"), "band"] = "L2600"
    drop = set()
    for item in solved.itertuples(index=False):
        part = raw[raw["Site Name"] == item.site]
        for band in ("L1800", "L2100"):
            band_rows = part[part.band == band]
            pre = band_rows[(band_rows.day >= item.pre_start) & (band_rows.day <= item.pre_end)]
            post = band_rows[(band_rows.day >= item.post_start) & (band_rows.day <= item.post_end)]
            if pre.empty or post.empty:
                continue
            pre_vol = float(pre.groupby("day").vol.sum().mean())
            post_vol = float(post.groupby("day").vol.sum().mean())
            if pre_vol <= 0.05 and post_vol > 0.05:
                drop.add(item.site)
                break
    return drop


def _earlier_solved() -> set[str]:
    global LATE_START, LATE_END
    saved = (LATE_START, LATE_END)
    LATE_START, LATE_END = EARLIER_START, EARLIER_END
    try:
        table, *_ = score()
    finally:
        LATE_START, LATE_END = saved
    return set(table.loc[table["solved"], "site"])


def build():
    CHARTS.mkdir(parents=True, exist_ok=True)
    table, feg_by, oss_by, issue_n = score()
    solved = table.loc[table["solved"]].copy()
    drop = _post_cells_higher(solved)
    table.loc[table["site"].isin(drop), "solved"] = False
    solved = table.loc[table["solved"]].copy()
    print(f"excluded {len(drop)} sites with more cells in post than in pre: {', '.join(sorted(drop))}")
    silent = _band_silent_in_pre(solved)
    table.loc[table["site"].isin(silent), "solved"] = False
    solved = table.loc[table["solved"]].copy()
    print(f"excluded {len(silent)} sites with L1800 or L2100 volume 0 in pre and above 0 in post: {', '.join(sorted(silent))}")
    solved["tp_gain"] = solved["tp1"] - solved["tp0"]
    solved["clear"] = [
        _clear_step(item, feg_by[item.site], oss_by[item.site])
        for item in solved.itertuples(index=False)
    ]
    solved = solved.sort_values(["tp0", "site"], ascending=[True, True])
    windows = {
        item.site: {"pre": (item.pre_start, item.pre_end), "post": (item.post_start, item.post_end)}
        for item in solved.itertuples(index=False)
    }
    cells = _solved_cells(set(solved["site"]), windows)
    daily = _cell_daily(set(solved["site"]))
    known = set(zip(cells["site"], cells["cell"]))
    extra = daily[["site", "cell"]].drop_duplicates()
    extra = extra[~extra.apply(lambda row: (row.site, row.cell) in known, axis=1)]
    if len(extra):
        cells = pd.concat([cells, extra], ignore_index=True)
    cells["tp_sort"] = cells["tp_0"].fillna(1_000_000)
    site_order = solved["site"].tolist()
    list_pages = (len(solved) + 16) // 17
    cell_pages = int(sum((len(cells[cells.site == site]) + 3) // 4 for site in site_order))
    pages = 4 + list_pages + cell_pages + len(solved) + 1
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    feg_day, oss_day = _combined_series(set(solved["site"]))
    combined_png = CHARTS / "combined_solved.png"
    _combined_chart(combined_png, feg_day, oss_day)
    oss_raw = pd.read_pickle(OSS)
    oss_raw["day"] = pd.to_datetime(oss_raw["day"])
    pre_parts = []
    post_parts = []
    for item in solved.itertuples(index=False):
        part = oss_raw[oss_raw["Site Name"] == item.site]
        pre_parts.append(part[(part.day >= item.pre_start) & (part.day <= item.pre_end)])
        post_parts.append(part[(part.day >= item.post_start) & (part.day <= item.post_end)])
    pre_all = pd.concat(pre_parts, ignore_index=True)
    post_all = pd.concat(post_parts, ignore_index=True)
    tp_oct = float(pre_all.n.sum() / pre_all.d.sum())
    tp_dec = float(post_all.n.sum() / post_all.d.sum())
    vol_oct = float(solved.vol0.sum())
    vol_dec = float(solved.vol1.sum())
    vol_up = int((solved.vol1 > solved.vol0).sum())
    vol_held = int((solved.vol1 <= solved.vol0).sum())

    improved = int((cells.tp_1 > cells.tp_0).fillna(False).sum())
    low = cells[cells.tp_0 < 7]
    reached = int((low.tp_1 >= 7).sum())
    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Combined summary — solved sites", f"{len(solved)} sites  ·  {len(cells)} cells")
    tiles = [
        ("DL user Throughput", f"{tp_oct:.2f} → {tp_dec:.2f} Mbps", f"Up {tp_dec - tp_oct:.2f} Mbps  ({(tp_dec / tp_oct - 1) * 100:.0f}%)"),
        ("Data volume", f"{vol_oct:,.0f} → {vol_dec:,.0f} GB/day", f"Up {vol_dec - vol_oct:,.0f} GB  ({(vol_dec / vol_oct - 1) * 100:.0f}%)"),
        ("Cells improved", f"{improved} of {len(cells)}", f"{reached} cells moved from below 7 to 7 Mbps or higher"),
    ]
    for i, (label, value, delta) in enumerate(tiles):
        left = Inches(0.28 + i * 4.30)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(0.98), Inches(4.10), Inches(1.28))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xF8, 0xFA, 0xFC)
        card.line.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
        box = slide.shapes.add_textbox(left + Inches(0.14), Inches(1.02), Inches(3.82), Inches(1.18))
        box.text_frame.word_wrap = True
        _set_run(box.text_frame.paragraphs[0], label, 12, NAVY, True)
        p = box.text_frame.add_paragraph()
        _set_run(p, value, 15, INK, True)
        p = box.text_frame.add_paragraph()
        _set_run(p, delta, 11, GREEN, True)
    vol_tb = (vol_dec - vol_oct) / 1000
    note = slide.shapes.add_textbox(Inches(0.35), Inches(2.36), Inches(12.6), Inches(1.15))
    note.text_frame.word_wrap = True
    observations = [
        f"DL user Throughput increased from {tp_oct:.2f} Mbps to {tp_dec:.2f} Mbps, up {tp_dec - tp_oct:.2f} Mbps ({(tp_dec / tp_oct - 1) * 100:.0f}%).",
        f"Data volume increased from {vol_oct:,.0f} GB/day to {vol_dec:,.0f} GB/day, up {vol_tb:.2f} TB/day ({(vol_dec / vol_oct - 1) * 100:.0f}%).",
        f"{improved} of {len(cells)} cells improved.",
    ]
    _set_run(note.text_frame.paragraphs[0], "Observations", 14, NAVY, True)
    for line in observations:
        p = note.text_frame.add_paragraph()
        p.space_after = Pt(2)
        _set_run(p, f"•  {line}", 12, INK, False)
    bands = [
        ("< 1", cells.tp_0 < 1),
        ("1 to < 3", (cells.tp_0 >= 1) & (cells.tp_0 < 3)),
        ("3 to < 5", (cells.tp_0 >= 3) & (cells.tp_0 < 5)),
        ("5 to < 7", (cells.tp_0 >= 5) & (cells.tp_0 < 7)),
        ("7 to < 10", (cells.tp_0 >= 7) & (cells.tp_0 < 10)),
        ("10 to 15", (cells.tp_0 >= 10) & (cells.tp_0 <= 15)),
        ("> 15", cells.tp_0 > 15),
    ]
    band_rows = []
    for label, mask in bands:
        part = cells[mask]
        band_rows.append(
            (
                label,
                str(len(part)),
                str(int((part.tp_1 > part.tp_0).sum())),
                f"{(part.tp_1 > part.tp_0).mean() * 100:.0f}%" if len(part) else "—",
            )
        )
    _add_table(
        slide,
        ("Starting TP, Mbps", "Cells", "Improved", "Improved %"),
        (2.6, 1.8, 1.8, 2.0),
        band_rows,
        Inches(2.55),
        Inches(3.55),
        Inches(3.35),
    )
    _footer(slide, 1, pages)

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Combined chart — solved sites", "")
    slide.shapes.add_picture(str(combined_png), Inches(0.25), Inches(0.98), Inches(12.8), Inches(5.95))
    chart_page = 2
    _footer(slide, chart_page, pages)

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Solved sites", "1 Sep 2026 – 23 Dec 2026")
    counts = [
        ("Sites checked", str(len(table))),
        ("Issue sites on the earlier report", str(issue_n)),
        ("Solved on both FEG and OSS", str(int(table["solved"].sum()))),
        ("Solved, and on the issue list", str(int((table["solved"] & table["issue"]).sum()))),
        ("Solved, and not on the issue list", str(int((table["solved"] & ~table["issue"]).sum()))),
        ("FEG rose and held, OSS did not clear", str(int((table["tx"] & ~table["solved"]).sum()))),
        ("OSS rose, FEG did not rise and hold", str(int((table["oss"] & ~table["tx"]).sum()))),
    ]
    shape = slide.shapes.add_table(1 + len(counts), 2, Inches(0.28), Inches(1.05), Inches(7.1), Inches(3.4))
    grid = shape.table
    grid.columns[0].width = Inches(5.4)
    grid.columns[1].width = Inches(1.7)
    for col, text in enumerate(("Check", "Sites")):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        _set_run(cell.text_frame.paragraphs[0], text, 12, WHITE, True)
    for row_i, (label, value) in enumerate(counts, start=1):
        _fill(grid.cell(row_i, 0), "E2EFDA" if row_i == 3 else "F7F9FB")
        _fill(grid.cell(row_i, 1), "E2EFDA" if row_i == 3 else "F7F9FB")
        _set_run(grid.cell(row_i, 0).text_frame.paragraphs[0], label, 12, INK, row_i == 3)
        grid.cell(row_i, 1).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(grid.cell(row_i, 1).text_frame.paragraphs[0], value, 12, NAVY, True)
    _footer(slide, chart_page + 1, pages)

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Solved sites", "")
    change_lines = [
        f"{len(solved)} sites improved after their own TX BW increase.",
        f"DL user Throughput {tp_oct:.2f} → {tp_dec:.2f} Mbps.",
        f"Data volume {vol_oct:,.0f} → {vol_dec:,.0f} GB/day.",
    ]
    box = slide.shapes.add_textbox(Inches(0.35), Inches(1.10), Inches(12.6), Inches(5.8))
    box.text_frame.word_wrap = True
    for i, line in enumerate(change_lines):
        p = box.text_frame.paragraphs[0] if i == 0 else box.text_frame.add_paragraph()
        p.space_after = Pt(8)
        _set_run(p, line, 14, NAVY if i < 2 else INK, i < 2)
    _footer(slide, chart_page + 2, pages)

    headers = ("#", "Site", "TX date", "Pre", "Post", "TX before", "TX after", "DL user Throughput", "Volume now")
    widths = (0.40, 1.15, 1.05, 1.70, 1.70, 1.05, 1.05, 2.15, 1.15)
    chunks = [solved.iloc[i : i + 17] for i in range(0, len(solved), 17)]
    for chunk_i, chunk in enumerate(chunks):
        slide = prs.slides.add_slide(blank)
        _header(slide, prs, "Solved sites", "")
        shape = slide.shapes.add_table(1 + len(chunk), len(headers), Inches(0.18), Inches(1.05), Inches(12.95), Inches(5.7))
        grid = shape.table
        for index, width in enumerate(widths):
            grid.columns[index].width = Inches(width)
        for col, text in enumerate(headers):
            cell = grid.cell(0, col)
            _fill(cell, "1F4E79")
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            _set_run(cell.text_frame.paragraphs[0], text, 10, WHITE, True)
        start_no = chunk_i * 17 + 1
        for row_i, item in enumerate(chunk.itertuples(index=False), start=1):
            step = "" if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step).strftime("%d %b")
            values = (
                str(start_no + row_i - 1),
                item.site,
                step,
                f"{item.pre_start:%d %b}–{item.pre_end:%d %b}",
                f"{item.post_start:%d %b}–{item.post_end:%d %b}",
                f"{item.rx0:.0f}",
                f"{item.rx1:.0f}",
                f"{item.tp0:.2f} → {item.tp1:.2f}",
                f"{item.vol1:.0f}",
            )
            for col, text in enumerate(values):
                cell = grid.cell(row_i, col)
                _fill(cell, "E2EFDA" if item.issue else ("F7F9FB" if row_i % 2 else "FFFFFF"))
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                _set_run(cell.text_frame.paragraphs[0], text, 10, INK, col == 1)
        _footer(slide, chart_page + 3 + chunk_i, pages)

    trend_page = chart_page + 2 + list_pages
    daily_by = {(site, cell): part.sort_values("day") for (site, cell), part in daily.groupby(["site", "cell"])}
    solved_by = {item.site: item for item in solved.itertuples(index=False)}
    page = trend_page
    for site_i, site in enumerate(site_order, start=1):
        item = solved_by[site]
        png = CHARTS / f"{item.site}.png"
        step = None if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step)
        _chart(png, feg_by[item.site], oss_by[item.site], item.site, item.rx0, step, item.pre_start, item.pre_end, item.post_start, item.post_end)
        page += 1
        _add_site_slide(prs, blank, item, site_i, len(site_order), png, page, pages, bool(item.clear))
        site_cells = cells[cells.site == site].sort_values(["tp_sort", "cell"])
        records = list(site_cells.itertuples(index=False))
        for start in range(0, len(records), 4):
            chunk = records[start : start + 4]
            slide = prs.slides.add_slide(blank)
            _header(slide, prs, f"Cells: {site}", "")
            for slot, cell in enumerate(chunk):
                series = daily_by.get((cell.site, cell.cell))
                if series is None or series.empty:
                    continue
                cell_png = CHARTS / f"cell4_{cell.site}_{cell.cell}.png"
                _cell_chart_compact(cell_png, series, cell.site, cell.cell, step, item.pre_start, item.pre_end, item.post_start, item.post_end)
                col = slot % 2
                row = slot // 2
                left = Inches(0.16 + col * 6.58)
                top = Inches(0.86 + row * 3.12)
                slide.shapes.add_picture(str(cell_png), left, top, Inches(6.42), Inches(2.42))
                note = slide.shapes.add_textbox(left, top + Inches(2.40), Inches(6.42), Inches(0.62))
                note.text_frame.word_wrap = True
                if pd.notna(cell.tp_0) and pd.notna(cell.tp_1):
                    delta = cell.tp_1 - cell.tp_0
                    word = "up" if delta > 0 else "down" if delta < 0 else "held"
                    tp_text = f"DL user Throughput {word} {abs(delta):.2f} Mbps.  {cell.tp_0:.2f} → {cell.tp_1:.2f} Mbps."
                else:
                    tp_text = "DL user Throughput —"
                note.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                _set_run(note.text_frame.paragraphs[0], tp_text, 9, RGBColor(0x9F, 0x12, 0x39), True)
                vol_0 = 0.0 if pd.isna(cell.vol_0) else float(cell.vol_0)
                vol_1 = 0.0 if pd.isna(cell.vol_1) else float(cell.vol_1)
                vol_word = "up" if vol_1 > vol_0 else "down" if vol_1 < vol_0 else "held"
                p = note.text_frame.add_paragraph()
                p.alignment = PP_ALIGN.LEFT
                _set_run(p, f"Data volume {vol_word}.  {vol_0:.1f} → {vol_1:.1f} GB.", 8, INK, False)
            page += 1
            _footer(slide, page, pages)

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Annex — rules", "Solved-site check")
    annex = [
        "Each site has its own TX BW increase date. If TX BW increased in more than one step, the latest step is used. The blue dotted line marks that date.",
        "Pre is the 5 days before the TX BW increase. Post is the 5 days starting 3 days after the increase.",
        "A site is kept only when TX BW and DL user Throughput both rise after the increase and are still higher on 19–23 Dec.",
        "Sites are left out when DL user Throughput rose but data volume fell by 4% or more.",
        "Orange marks the site pre window. Green marks the site post window.",
        "Trend stops on 23 Dec. 24–26 Dec are excluded. Site and cell KPIs include L900, L1800, L2100, and L2600.",
        "Sites are left out when the post window has more cells than the pre window.",
        "Sites are left out when L1800 or L2100 data volume is 0 in pre and above 0 in post.",
        "After the combined slides, sites are shown from the lowest pre DL user Throughput to the highest. Sites below 5 Mbps in pre come first.",
        "Every cell of the site is shown, 4 cells on one slide, from the lowest starting DL user Throughput to the highest.",
        "Combined DL user Throughput uses the sum of Num divided by the sum of Denom.",
    ]
    box = slide.shapes.add_textbox(Inches(0.40), Inches(1.15), Inches(12.5), Inches(5.6))
    box.text_frame.word_wrap = True
    for i, line in enumerate(annex):
        p = box.text_frame.paragraphs[0] if i == 0 else box.text_frame.add_paragraph()
        p.space_after = Pt(8)
        _set_run(p, f"•  {line}", 15, INK, False)
    _footer(slide, pages, pages)

    prs.save(OUT)
    compress_pptx(OUT)
    print(f"wrote {OUT} slides {pages} solved {len(solved)} size {OUT.stat().st_size}")
    print(solved[["site", "issue", "rx0", "rx1", "tp0", "tp1", "step"]].to_string(index=False))


if __name__ == "__main__":
    build()
