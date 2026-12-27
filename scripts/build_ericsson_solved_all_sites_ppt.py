#!/usr/bin/env python3
"""Solved Ericsson sites on the daily FEG and OSS long trend through 9 Dec 2026.

Every site with both FEG and OSS is checked. A site is solved only when
both trends agree on 3–9 Dec versus 30 Oct–1 Nov:
FEG daily Max DL sum median up by 15 Mbps and 15%, and every December day
at least 10 Mbps above the October median; DL user throughput up by 1 Mbps
and 10%, and at least 0.3 Mbps above September; volume not down by more
than 5%. L900 cells are dropped. UL is not used.
"""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
FEG = Path("/tmp/eric_feg_site_daily.pkl")
OSS = Path("/tmp/eric_oss_all_daily.pkl")
BOOK = ROOT / "FEGE_Choked_Flat_Sites_Ericsson_v42.xlsx"
CHARTS = Path("/tmp/eric_solved_all_charts")
OUT = ROOT / "Solved_Sites_Ericsson_LongTrend_v1.pptx"

PRE_START = pd.Timestamp("2026-10-30")
PRE_END = pd.Timestamp("2026-11-01")
LATE_START = pd.Timestamp("2026-12-03")
LATE_END = pd.Timestamp("2026-12-09")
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


def _step_date(series: pd.Series, base: float):
    if not np.isfinite(base):
        return None
    threshold = base + max(15.0, 0.15 * base)
    for day in pd.date_range("2026-11-02", "2026-12-03", freq="D"):
        value = series.get(day, float("nan"))
        if not np.isfinite(value) or float(value) < threshold:
            continue
        ok = True
        cursor = day
        while cursor <= pd.Timestamp("2026-12-03"):
            window = series.loc[cursor : cursor + pd.Timedelta(days=6)].dropna()
            if len(window) < 5:
                ok = False
                break
            median = float(window.median())
            if not (median >= base + 15 and median >= base * 1.15):
                ok = False
                break
            cursor += pd.Timedelta(days=7)
        if ok:
            return day
    return None


def score():
    feg = pd.read_pickle(FEG)
    oss = pd.read_pickle(OSS)
    feg["day"] = pd.to_datetime(feg["day"])
    oss["day"] = pd.to_datetime(oss["day"])
    issue = _issue_sites()
    sites = sorted(set(feg["Site Name"]) & set(oss["Site Name"]))
    feg_pre = feg[(feg.day >= PRE_START) & (feg.day <= PRE_END)].groupby("Site Name").dl.agg(["median", "count"])
    feg_late = feg[(feg.day >= LATE_START) & (feg.day <= LATE_END)].groupby("Site Name").dl.agg(["median", "min", "count"])
    oss_pre = oss[(oss.day >= PRE_START) & (oss.day <= PRE_END)].groupby("Site Name").agg(tp=("tp", "mean"), vol=("vol", "mean"))
    oss_late = oss[(oss.day >= LATE_START) & (oss.day <= LATE_END)].groupby("Site Name").agg(tp=("tp", "mean"), vol=("vol", "mean"), n=("tp", "count"))
    oss_sep = oss[(oss.day >= SEP_START) & (oss.day <= SEP_END)].groupby("Site Name").tp.mean()
    feg_by = {site: part.sort_values("day") for site, part in feg.groupby("Site Name")}
    oss_by = {site: part.sort_values("day") for site, part in oss.groupby("Site Name")}
    rows = []
    for site in sites:
        if site not in feg_pre.index or site not in feg_late.index or site not in oss_pre.index or site not in oss_late.index:
            continue
        rx0 = float(feg_pre.loc[site, "median"])
        rx1 = float(feg_late.loc[site, "median"])
        rxmin = float(feg_late.loc[site, "min"])
        tp0 = float(oss_pre.loc[site, "tp"])
        tp1 = float(oss_late.loc[site, "tp"])
        vol0 = float(oss_pre.loc[site, "vol"])
        vol1 = float(oss_late.loc[site, "vol"])
        tpsep = float(oss_sep.loc[site]) if site in oss_sep.index else float("nan")
        tx = (
            int(feg_late.loc[site, "count"]) >= 5
            and int(feg_pre.loc[site, "count"]) >= 2
            and (rx1 - rx0) >= 15
            and rx1 >= rx0 * 1.15
            and rxmin >= rx0 + 10
        )
        oss_ok = (
            int(oss_late.loc[site, "n"]) >= 5
            and (tp1 - tp0) >= 1
            and tp1 >= tp0 * 1.10
            and np.isfinite(tpsep)
            and tp1 >= tpsep + 0.3
            and vol1 >= vol0 * 0.95
        )
        meta = issue.get(site, {})
        series = feg_by[site].set_index("day")["dl"]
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
                "step": _step_date(series, rx0) if tx else None,
            }
        )
    return pd.DataFrame(rows), feg_by, oss_by, len(issue)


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


def _footer(slide, page, pages, text):
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(7.18), Inches(10.8), Inches(0.24))
    _set_run(foot.text_frame.paragraphs[0], text, 10, RGBColor(0x80, 0x80, 0x80), False)
    num = slide.shapes.add_textbox(Inches(11.4), Inches(7.18), Inches(1.6), Inches(0.24))
    num.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    _set_run(num.text_frame.paragraphs[0], f"{page} / {pages}", 10, RGBColor(0x80, 0x80, 0x80), False)


def _chart(path, feg, oss, site, base, step):
    fig, axes = plt.subplots(1, 2, figsize=(12.4, 3.55))
    axes[0].plot(feg["day"], feg["dl"], color="#2F5496", lw=1.4)
    axes[0].axhline(base, color="#7F7F7F", lw=0.9, ls="--")
    if step is not None and not pd.isna(step):
        axes[0].axvline(pd.Timestamp(step), color="#000000", lw=1.0)
    axes[0].set_title(f"{site}  ·  daily FEG Max DL sum", loc="left", fontsize=10, color="#1F4E79")
    axes[0].set_ylabel("Mbps", fontsize=8)
    axes[0].axvspan(PRE_START, PRE_END, color="#FFF2CC", alpha=0.8)
    axes[0].axvspan(LATE_START, LATE_END, color="#E2EFDA", alpha=0.8)
    axes[0].grid(axis="y", color="#D9D9D9", lw=0.6)
    ax = axes[1]
    ax.bar(oss["day"], oss["vol"], color="#C65911", width=0.8)
    ax.set_ylabel("GB", fontsize=8, color="#C65911")
    twin = ax.twinx()
    twin.plot(oss["day"], oss["tp"], color="#2F5496", lw=1.4)
    twin.set_ylabel("Mbps", fontsize=8, color="#2F5496")
    ax.set_title("Site OSS  ·  volume and DL user throughput", loc="left", fontsize=10, color="#1F4E79")
    ax.axvspan(PRE_START, PRE_END, color="#FFF2CC", alpha=0.55)
    ax.axvspan(LATE_START, LATE_END, color="#E2EFDA", alpha=0.55)
    if step is not None and not pd.isna(step):
        ax.axvline(pd.Timestamp(step), color="#000000", lw=1.0)
    for axis in (axes[0], ax):
        axis.xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
        axis.xaxis.set_major_locator(mdates.DayLocator(interval=14))
        axis.tick_params(labelsize=7)
    fig.tight_layout()
    fig.savefig(path, dpi=110)
    plt.close(fig)


def build():
    CHARTS.mkdir(parents=True, exist_ok=True)
    table, feg_by, oss_by, issue_n = score()
    solved = table.loc[table["solved"]].copy()
    solved["tp_gain"] = solved["tp1"] - solved["tp0"]
    solved = solved.sort_values(["issue", "tp_gain", "site"], ascending=[False, False, True])
    list_pages = 2
    pages = 1 + list_pages + len(solved)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Solved sites — daily FEG and OSS long trend", "Ericsson  ·  1 Sep 2026 – 9 Dec 2026  ·  latest check 3–9 Dec")
    counts = [
        ("Sites checked", str(len(table))),
        ("Issue sites on the 30 Oct–1 Nov report", str(issue_n)),
        ("Solved on both FEG and OSS", str(int(table["solved"].sum()))),
        ("Solved, and on the October issue list", str(int((table["solved"] & table["issue"]).sum()))),
        ("Solved, and not on the October issue list", str(int((table["solved"] & ~table["issue"]).sum()))),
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
    note = slide.shapes.add_textbox(Inches(7.6), Inches(1.05), Inches(5.4), Inches(5.6))
    note.text_frame.word_wrap = True
    lines = [
        "Solved means the long trend agrees on both sides.",
        "FEG is the daily sum of Max DL Capacity Usage across the ERBS of the site. UL is not used.",
        "OSS is the site rollup. L900 cells are dropped. DL user throughput is the sum of Num divided by the sum of Denom.",
        "Baseline is 30 Oct–1 Nov. Latest week is 3–9 Dec. Yellow band is the baseline. Green band is the latest week.",
        "FEG: December median at least 15 Mbps and 15% above October, and every December day at least 10 Mbps above the October median.",
        "OSS: December DL user throughput at least 1 Mbps and 10% above October, at least 0.3 Mbps above September, and volume not down by more than 5%.",
    ]
    for i, line in enumerate(lines):
        p = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
        p.space_after = Pt(6)
        _set_run(p, line, 12, NAVY if i == 0 else INK, i == 0)
    _footer(slide, 1, pages, "Daily FEG and OSS files uploaded 24 Dec 2026. Every site with both files is checked.")

    headers = ("#", "Site", "Oct list", "FEG Oct", "FEG Dec", "DL TP Sep", "DL TP Oct", "DL TP Dec", "Volume Dec", "Step")
    widths = (0.42, 1.20, 2.15, 1.05, 1.05, 1.15, 1.15, 1.15, 1.25, 1.00)
    chunks = [solved.iloc[:17], solved.iloc[17:]]
    for chunk_i, chunk in enumerate(chunks):
        slide = prs.slides.add_slide(blank)
        _header(slide, prs, "Solved sites", "October issue sites first, then the largest DL user throughput gain")
        shape = slide.shapes.add_table(1 + len(chunk), len(headers), Inches(0.18), Inches(1.05), Inches(12.95), Inches(5.7))
        grid = shape.table
        for index, width in enumerate(widths):
            grid.columns[index].width = Inches(width)
        for col, text in enumerate(headers):
            cell = grid.cell(0, col)
            _fill(cell, "1F4E79")
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            _set_run(cell.text_frame.paragraphs[0], text, 10, WHITE, True)
        start_no = 1 if chunk_i == 0 else 18
        for row_i, item in enumerate(chunk.itertuples(index=False), start=1):
            step = "" if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step).strftime("%d %b")
            oct_list = item.severity if item.issue else "No"
            values = (
                str(start_no + row_i - 1),
                item.site,
                oct_list,
                f"{item.rx0:.0f}",
                f"{item.rx1:.0f}",
                f"{item.tpsep:.2f}",
                f"{item.tp0:.2f}",
                f"{item.tp1:.2f}",
                f"{item.vol1:.0f}",
                step,
            )
            for col, text in enumerate(values):
                cell = grid.cell(row_i, col)
                _fill(cell, "E2EFDA" if item.issue else ("F7F9FB" if row_i % 2 else "FFFFFF"))
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                _set_run(cell.text_frame.paragraphs[0], text, 10, INK, col == 1)
        _footer(slide, 1 + chunk_i + 1, pages, "FEG is Mbps. DL user throughput is Mbps. Data volume is GB per day. Green rows were on the October issue list.")

    for offset, item in enumerate(solved.itertuples(index=False), start=1):
        png = CHARTS / f"{item.site}.png"
        step = None if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step)
        _chart(png, feg_by[item.site], oss_by[item.site], item.site, item.rx0, step)
        slide = prs.slides.add_slide(blank)
        where = f"{item.category}  ·  {item.severity}" if item.issue else "Not on the 30 Oct–1 Nov issue list"
        _header(slide, prs, f"Solved: {item.site}", f"{where}    ·    {offset} of {len(solved)}")
        slide.shapes.add_picture(str(png), Inches(0.22), Inches(0.98), Inches(12.9), Inches(4.05))
        notes = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.22), Inches(5.15), Inches(12.9), Inches(1.90))
        notes.fill.solid()
        notes.fill.fore_color.rgb = RGBColor(0xF7, 0xF9, 0xFB)
        notes.line.color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
        tf = notes.text_frame
        tf.word_wrap = True
        step_text = "No sustained FEG step found." if step is None else f"Black line: FEG stayed up from {step:%d %b}."
        sentences = [
            "Throughput improved. Data volume held.",
            f"Daily FEG median {item.rx0:.0f} → {item.rx1:.0f} Mbps. December minimum {item.rxmin:.0f} Mbps. {step_text}",
            f"DL user throughput {item.tp0:.2f} → {item.tp1:.2f} Mbps. September average {item.tpsep:.2f} Mbps.",
            f"Data volume {item.vol0:.0f} → {item.vol1:.0f} GB.",
        ]
        for i, line in enumerate(sentences):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(2)
            _set_run(p, line, 13, NAVY if i == 0 else INK, i == 0)
        _footer(slide, 3 + offset, pages, "Dashed line: 30 Oct–1 Nov FEG median. Yellow: 30 Oct–1 Nov. Green: 3–9 Dec.")

    prs.save(OUT)
    print(f"wrote {OUT} slides {pages} solved {len(solved)}")
    print(solved[["site", "issue", "rx0", "rx1", "tp0", "tp1", "step"]].to_string(index=False))


if __name__ == "__main__":
    build()
