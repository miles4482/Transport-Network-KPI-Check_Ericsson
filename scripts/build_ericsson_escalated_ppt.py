#!/usr/bin/env python3
"""Ericsson escalated TX sites: long TX and OSS trend through 9 Dec 2026.

Escalated list is the 227 ERBS sent for TX upgrade. Other sites are
Immediate actions sites from v42 that are not on that list.

Solved means both trends agree on 3–9 Dec versus 30 Oct–1 Nov:
TX median up by 15 Mbps and 15%, every December day at least 10 Mbps
above the October baseline; DL user throughput up by 1 Mbps and 10%,
and at least 0.3 Mbps above September; volume not down by more than 5%.
"""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SCAN = Path("/tmp/eric_escalated_scan.pkl")
NE_TX = Path("/tmp/eric_ne_tx.pkl")
SITE_TX = Path("/tmp/eric_site_tx.pkl")
OSS = Path("/tmp/eric_site_oss.pkl")
CHARTS = Path("/tmp/eric_escalated_charts")
OUT = ROOT / "Escalated_TX_Sites_Ericsson_LongTrend_v1.pptx"

NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x33, 0x33, 0x33)
CREAM = RGBColor(0xFF, 0xF2, 0xCC)
GREEN = RGBColor(0x54, 0x82, 0x35)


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
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.72))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.72), prs.slide_width, Inches(0.07))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GREEN
    stripe.line.fill.background()
    box = slide.shapes.add_textbox(Inches(0.28), Inches(0.06), Inches(12.6), Inches(0.34))
    _set_run(box.text_frame.paragraphs[0], title, 22, WHITE, True)
    sub = slide.shapes.add_textbox(Inches(0.30), Inches(0.40), Inches(12.6), Inches(0.26))
    _set_run(sub.text_frame.paragraphs[0], subtitle, 12, CREAM, False)


def _footer(slide, page, pages, text):
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(7.18), Inches(10.8), Inches(0.24))
    _set_run(foot.text_frame.paragraphs[0], text, 10, RGBColor(0x80, 0x80, 0x80), False)
    num = slide.shapes.add_textbox(Inches(11.4), Inches(7.18), Inches(1.6), Inches(0.24))
    num.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    _set_run(num.text_frame.paragraphs[0], f"{page} / {pages}", 10, RGBColor(0x80, 0x80, 0x80), False)


def _chart(path, tx, oss, title_tx):
    fig, axes = plt.subplots(1, 2, figsize=(12.4, 3.55))
    axes[0].plot(tx["day"], tx["tx"], color="#2F5496", lw=1.4)
    axes[0].set_title(title_tx, loc="left", fontsize=10, color="#1F4E79")
    axes[0].set_ylabel("Mbps", fontsize=8)
    axes[0].axvspan(pd.Timestamp("2026-10-30"), pd.Timestamp("2026-11-01"), color="#FFF2CC", alpha=0.8)
    axes[0].axvspan(pd.Timestamp("2026-12-03"), pd.Timestamp("2026-12-09"), color="#E2EFDA", alpha=0.8)
    axes[0].grid(axis="y", color="#D9D9D9", lw=0.6)
    ax = axes[1]
    ax.bar(oss["day"], oss["vol"], color="#C65911", width=0.8)
    ax.set_ylabel("GB", fontsize=8, color="#C65911")
    twin = ax.twinx()
    twin.plot(oss["day"], oss["tp"], color="#2F5496", lw=1.4)
    twin.set_ylabel("Mbps", fontsize=8, color="#2F5496")
    ax.set_title("Site OSS  ·  volume and DL user throughput", loc="left", fontsize=10, color="#1F4E79")
    ax.axvspan(pd.Timestamp("2026-10-30"), pd.Timestamp("2026-11-01"), color="#FFF2CC", alpha=0.55)
    ax.axvspan(pd.Timestamp("2026-12-03"), pd.Timestamp("2026-12-09"), color="#E2EFDA", alpha=0.55)
    for axis in (axes[0], ax):
        axis.xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
        axis.xaxis.set_major_locator(mdates.DayLocator(interval=14))
        axis.tick_params(labelsize=7)
    fig.tight_layout()
    fig.savefig(path, dpi=110)
    plt.close(fig)


def _table(slide, rows, left, top, width, height, headers, font=9):
    shape = slide.shapes.add_table(1 + len(rows), len(headers), left, top, width, height)
    grid = shape.table
    for col, text in enumerate(headers):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        _set_run(cell.text_frame.paragraphs[0], text, font, WHITE, True)
    for r, row in enumerate(rows, start=1):
        for c, text in enumerate(row):
            cell = grid.cell(r, c)
            _fill(cell, "F7F9FB" if r % 2 else "FFFFFF")
            _set_run(cell.text_frame.paragraphs[0], str(text), font, INK, c == 0)
    return grid


def build():
    CHARTS.mkdir(parents=True, exist_ok=True)
    scan = pd.read_pickle(SCAN)
    ne_tx = pd.read_pickle(NE_TX)
    site_tx = pd.read_pickle(SITE_TX)
    oss = pd.read_pickle(OSS)
    esc = scan.loc[scan["group"] == "escalated"].copy()
    other = scan.loc[scan["group"] == "other immediate"].copy()
    other_tx = other.loc[other["tx_ok"]].sort_values("tx1", ascending=False)
    other_oss = other.loc[other["oss_ok"] & ~other["tx_ok"]].sort_values("tp1", ascending=False)
    esc_oss = esc.loc[esc["oss_ok"] & ~esc["tx_ok"]].sort_values("tp1", ascending=False)
    # Summary, solved, two TX-rise tables, two OSS-rise tables, then every trend.
    pages = 6 + len(esc) + len(other)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Ericsson TX escalation — long trend", "EthernetPort and OSS daily  ·  1 Sep 2026 – 9 Dec 2026  ·  latest check 3–9 Dec")
    counts = [
        ("Escalated ERBS checked", str(len(esc))),
        ("Escalated sites solved on both TX and OSS", str(int(esc["solved"].sum()))),
        ("Escalated TX rose and held, OSS did not clear", str(int((esc["tx_ok"] & ~esc["solved"]).sum()))),
        ("Escalated OSS rose, TX did not rise and hold", str(int((esc["oss_ok"] & ~esc["tx_ok"]).sum()))),
        ("Other Immediate actions sites checked", str(len(other))),
        ("Other sites solved on both TX and OSS", str(int(other["solved"].sum()))),
        ("Other sites where TX rose and held", str(int(other["tx_ok"].sum()))),
    ]
    _table(slide, counts, Inches(0.28), Inches(1.00), Inches(7.3), Inches(3.3), ("Check", "Count"), 12)
    note = slide.shapes.add_textbox(Inches(7.8), Inches(1.00), Inches(5.2), Inches(5.6))
    note.text_frame.word_wrap = True
    lines = [
        "No escalated site, and no other Immediate actions site, is solved on both trends.",
        "TX is the daily maximum In Throughput of that ERBS. OSS is the site rollup, L900 dropped. Port readings above 2000 Mbps are left out as bad counters.",
        "Baseline is 30 Oct–1 Nov. Latest week is 3–9 Dec. Yellow band is the baseline. Green band is the latest week.",
        "Solved needs the TX rise to hold, and DL user throughput to clear both the October window and September.",
    ]
    for i, line in enumerate(lines):
        p = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
        p.space_after = Pt(8)
        _set_run(p, line, 13, NAVY if i == 0 else INK, i == 0)
    _footer(slide, 1, pages, "Ericsson files uploaded 24 Dec 2026. Escalated list is the 227 ERBS sent to the TX team.")

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Solved sites", "Escalated ERBS and other Immediate actions sites")
    box = slide.shapes.add_textbox(Inches(0.4), Inches(1.3), Inches(12.4), Inches(2.2))
    box.text_frame.word_wrap = True
    _set_run(box.text_frame.paragraphs[0], "Solved on both TX and OSS: none.", 22, NAVY, True)
    p = box.text_frame.add_paragraph()
    _set_run(p, "The next slides list the sites where only one trend rose, then every escalated ERBS trend and every other Immediate actions site trend.", 14, INK, False)
    _footer(slide, 2, pages, "A site is solved only when TX and OSS both stay improved through 3–9 Dec.")

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Escalated ERBS where TX rose and held", "OSS long trend did not clear, so these are not solved")
    tx_rows = []
    for item in esc.loc[esc["tx_ok"]].sort_values("tx1", ascending=False).itertuples(index=False):
        tx_rows.append((item.erbs, f"{item.tx0:.0f}", f"{item.tx1:.0f}", f"{item.tp0:.2f}", f"{item.tp1:.2f}", f"{item.tpsep:.2f}"))
    _table(slide, tx_rows, Inches(0.4), Inches(1.05), Inches(12.4), Inches(3.2), ("ERBS", "TX Oct", "TX Dec", "DL TP Oct", "DL TP Dec", "DL TP Sep"), 12)
    _footer(slide, 3, pages, "TX is Mbps. DL user throughput is Mbps.")

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Escalated ERBS where OSS rose", "TX did not rise and hold, so these are not solved")
    oss_rows = []
    for item in esc_oss.itertuples(index=False):
        oss_rows.append((item.erbs, f"{item.tx0:.0f}", f"{item.tx1:.0f}", f"{item.tp0:.2f}", f"{item.tp1:.2f}", f"{item.tpsep:.2f}"))
    _table(slide, oss_rows, Inches(0.4), Inches(1.05), Inches(12.4), Inches(4.4), ("ERBS", "TX Oct", "TX Dec", "DL TP Oct", "DL TP Dec", "DL TP Sep"), 11)
    _footer(slide, 4, pages, "TX is Mbps. DL user throughput is Mbps.")

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Other Immediate actions sites where TX rose and held", "OSS long trend did not clear, so these are not solved")
    other_tx_rows = []
    for item in other_tx.itertuples(index=False):
        other_tx_rows.append((item.site, f"{item.tx0:.0f}", f"{item.tx1:.0f}", f"{item.tp0:.2f}", f"{item.tp1:.2f}", f"{item.tpsep:.2f}"))
    _table(slide, other_tx_rows, Inches(0.4), Inches(1.05), Inches(12.4), Inches(5.0), ("Site", "TX Oct", "TX Dec", "DL TP Oct", "DL TP Dec", "DL TP Sep"), 11)
    _footer(slide, 5, pages, "Site TX is the daily maximum In Throughput across the site. TX and DL user throughput are Mbps.")

    slide = prs.slides.add_slide(blank)
    _header(slide, prs, "Other Immediate actions sites where OSS rose", "TX did not rise and hold, so these are not solved")
    other_oss_rows = []
    for item in other_oss.itertuples(index=False):
        other_oss_rows.append((item.site, f"{item.tx0:.0f}", f"{item.tx1:.0f}", f"{item.tp0:.2f}", f"{item.tp1:.2f}", f"{item.tpsep:.2f}"))
    _table(slide, other_oss_rows, Inches(0.4), Inches(1.05), Inches(12.4), Inches(5.4), ("Site", "TX Oct", "TX Dec", "DL TP Oct", "DL TP Dec", "DL TP Sep"), 11)
    _footer(slide, 6, pages, "TX is Mbps. DL user throughput is Mbps.")

    page = 7
    for item in esc.itertuples(index=False):
        tx = ne_tx.loc[ne_tx["NE Name"] == item.erbs].sort_values("day")
        site_oss = oss.loc[oss["Site Name"] == item.site].sort_values("day")
        png = CHARTS / f"{item.erbs}.png"
        if not png.exists():
            _chart(png, tx, site_oss, f"{item.erbs}  ·  daily max In Throughput")
        slide = prs.slides.add_slide(blank)
        status = "Solved" if item.solved else ("TX rose, OSS not cleared" if item.tx_ok else "Not solved")
        _header(slide, prs, f"{item.erbs}", f"{status}    ·    site {item.site}    ·    escalated")
        slide.shapes.add_picture(str(png), Inches(0.25), Inches(0.95), Inches(12.8), Inches(4.15))
        note = slide.shapes.add_textbox(Inches(0.35), Inches(5.25), Inches(12.6), Inches(1.7))
        note.text_frame.word_wrap = True
        lines = [
            f"TX median {item.tx0:.0f} → {item.tx1:.0f} Mbps. December minimum {item.txmin:.0f} Mbps.",
            f"DL user throughput {item.tp0:.2f} → {item.tp1:.2f} Mbps. September average {item.tpsep:.2f} Mbps.",
            f"Data volume {item.vol0:.0f} → {item.vol1:.0f} GB.",
        ]
        for i, line in enumerate(lines):
            p = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
            _set_run(p, line, 14, NAVY if i == 0 else INK, i == 0)
        _footer(slide, page, pages, "Yellow: 30 Oct–1 Nov. Green: 3–9 Dec.")
        page += 1

    for item in other.sort_values("site").itertuples(index=False):
        tx = site_tx.loc[site_tx["Site Name"] == item.site].sort_values("day")
        site_oss = oss.loc[oss["Site Name"] == item.site].sort_values("day")
        png = CHARTS / f"other_{item.site}.png"
        if not png.exists():
            _chart(png, tx, site_oss, f"{item.site}  ·  site daily max In Throughput")
        slide = prs.slides.add_slide(blank)
        status = "Solved" if item.solved else ("TX rose, OSS not cleared" if item.tx_ok else ("OSS rose, TX not held" if item.oss_ok else "Not solved"))
        _header(slide, prs, f"{item.site}", f"{status}    ·    other Immediate actions site")
        slide.shapes.add_picture(str(png), Inches(0.25), Inches(0.95), Inches(12.8), Inches(4.15))
        note = slide.shapes.add_textbox(Inches(0.35), Inches(5.25), Inches(12.6), Inches(1.7))
        note.text_frame.word_wrap = True
        lines = [
            f"TX median {item.tx0:.0f} → {item.tx1:.0f} Mbps. December minimum {item.txmin:.0f} Mbps.",
            f"DL user throughput {item.tp0:.2f} → {item.tp1:.2f} Mbps. September average {item.tpsep:.2f} Mbps.",
            f"Data volume {item.vol0:.0f} → {item.vol1:.0f} GB.",
        ]
        for i, line in enumerate(lines):
            p = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
            _set_run(p, line, 14, NAVY if i == 0 else INK, i == 0)
        _footer(slide, page, pages, "Other site: on Immediate actions, and not on the escalated ERBS list.")
        page += 1

    prs.save(OUT)
    print(f"wrote {OUT} slides {pages}")


if __name__ == "__main__":
    build()
