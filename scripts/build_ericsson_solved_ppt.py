#!/usr/bin/env python3
"""Ericsson Immediate actions solved check on the long TX and OSS trend.

Population is sheet 7. Immediate actions from
FEGE_Choked_Flat_Sites_Ericsson_v42.xlsx (30 Oct–1 Nov 2026), 402 sites.

TX is the daily site maximum of EthernetPort In Throughput (Mbps),
1 Sep–9 Dec 2026. OSS is the daily site rollup of cell volume and
DL user throughput, with L900 cells dropped.

A site is solved only when both trends agree:
- 3–9 Dec median TX is at least 15 Mbps and 15% above 30 Oct–1 Nov,
  and every December day stays at least 10 Mbps above that baseline
- 3–9 Dec mean DL user throughput is at least 1 Mbps and 10% above
  30 Oct–1 Nov, and at least 0.3 Mbps above the September average
- 3–9 Dec data volume did not fall by more than 5%
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SCAN = Path("/tmp/eric_solved_scan.pkl")
OUT = ROOT / "Solved_Immediate_Actions_Ericsson_LongTrend_v1.pptx"

NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x33, 0x33, 0x33)
CREAM = RGBColor(0xFF, 0xF2, 0xCC)
GREEN = RGBColor(0x54, 0x82, 0x35)


def _set_run(paragraph, text: str, size: int, color: RGBColor, bold: bool = False) -> None:
    paragraph.clear()
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = "Calibri"


def _fill(cell, hex_color: str) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(hex_color)


def _header(slide, prs, title: str, subtitle: str) -> None:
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


def _footer(slide, page: int, pages: int, text: str) -> None:
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(7.18), Inches(10.8), Inches(0.26))
    _set_run(foot.text_frame.paragraphs[0], text, 10, RGBColor(0x80, 0x80, 0x80), False)
    num = slide.shapes.add_textbox(Inches(11.4), Inches(7.18), Inches(1.6), Inches(0.26))
    num.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    _set_run(num.text_frame.paragraphs[0], f"{page} / {pages}", 10, RGBColor(0x80, 0x80, 0x80), False)


def _short_tag(tag: str) -> str:
    if ">100 GB" in tag:
        return ">100 GB"
    if "MaxUser" in tag:
        return "<5 Mbps, users ≥500"
    if "<5Mbps" in tag:
        return "<5 Mbps"
    if "5-8" in tag:
        return "5–8 Mbps"
    return "8–10 Mbps"


def build() -> Path:
    table = pd.read_pickle(SCAN)
    solved = table.loc[table["solved"]]
    tx_only = table.loc[table["tx_ok"] & ~table["solved"]].sort_values(["tx1", "site"], ascending=[False, True])
    pages = 2
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    _header(
        slide,
        prs,
        "Ericsson Immediate actions — solved check",
        "EthernetPort and OSS daily    ·    1 Sep 2026 – 9 Dec 2026    ·    latest check 3–9 Dec",
    )
    counts = [
        ("Immediate actions checked", str(len(table))),
        ("Solved on both TX and OSS", str(int(table["solved"].sum()))),
        ("TX rose and held, OSS did not clear", str(int((table["tx_ok"] & ~table["solved"]).sum()))),
        ("OSS rose, TX did not rise and hold", str(int((table["oss_ok"] & ~table["tx_ok"]).sum()))),
        ("Neither trend cleared", str(int((~table["tx_ok"] & ~table["oss_ok"]).sum()))),
    ]
    shape = slide.shapes.add_table(1 + len(counts), 2, Inches(0.28), Inches(1.05), Inches(6.6), Inches(2.35))
    grid = shape.table
    grid.columns[0].width = Inches(4.8)
    grid.columns[1].width = Inches(1.8)
    for col, text in enumerate(("Check", "Sites")):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        _set_run(cell.text_frame.paragraphs[0], text, 12, WHITE, True)
    for row_i, (label, value) in enumerate(counts, start=1):
        grid.cell(row_i, 0).text = ""
        grid.cell(row_i, 1).text = ""
        _fill(grid.cell(row_i, 0), "E2EFDA" if row_i == 2 else "F7F9FB")
        _fill(grid.cell(row_i, 1), "E2EFDA" if row_i == 2 else "F7F9FB")
        _set_run(grid.cell(row_i, 0).text_frame.paragraphs[0], label, 12, INK, row_i == 2)
        grid.cell(row_i, 1).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(grid.cell(row_i, 1).text_frame.paragraphs[0], value, 12, NAVY, True)

    note = slide.shapes.add_textbox(Inches(7.05), Inches(1.05), Inches(5.95), Inches(5.6))
    note.text_frame.word_wrap = True
    lines = [
        "No Immediate actions site is solved on both trends.",
        "Source: Ericsson files on Transport-Network-KPI-Check_Ericsson, uploaded 24 Dec 2026. TX is EthernetPort In Throughput. OSS is daily cell KPI.",
        "List: 7. Immediate actions from the v42 report, window 30 Oct–1 Nov 2026.",
        "TX: 3–9 Dec median daily site maximum is at least 15 Mbps and 15% above 30 Oct–1 Nov, and every December day stays at least 10 Mbps above that baseline.",
        "OSS: 3–9 Dec mean DL user throughput is at least 1 Mbps and 10% above 30 Oct–1 Nov, at least 0.3 Mbps above the September average, and volume did not fall by more than 5%. L900 cells are dropped.",
        f"Solved sites: {len(solved)}.",
    ]
    for i, line in enumerate(lines):
        paragraph = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
        paragraph.space_after = Pt(8)
        _set_run(paragraph, line, 13, NAVY if i == 0 else INK, i == 0)
    _footer(slide, 1, pages, "Ericsson TX is the daily maximum In Throughput across every NE and EthernetPort at the site.")

    slide = prs.slides.add_slide(blank)
    _header(
        slide,
        prs,
        "TX rose, OSS long trend did not clear",
        "These 14 sites are not solved. December throughput did not clear the OSS rule.",
    )
    headers = ("Site", "Priority", "TX 30 Oct–1 Nov", "TX 3–9 Dec", "DL TP Sep", "DL TP Oct", "DL TP Dec", "Why OSS did not clear")
    shape = slide.shapes.add_table(1 + len(tx_only), len(headers), Inches(0.18), Inches(1.02), Inches(12.95), Inches(5.95))
    grid = shape.table
    widths = (1.15, 1.55, 1.45, 1.25, 1.05, 1.10, 1.10, 4.30)
    for index, width in enumerate(widths):
        grid.columns[index].width = Inches(width)
    for col, text in enumerate(headers):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(cell.text_frame.paragraphs[0], text, 10, WHITE, True)
    for row_i, item in enumerate(tx_only.itertuples(index=False), start=1):
        reasons = []
        if not (item.tp1 - item.tp0 >= 1 and item.tp1 >= item.tp0 * 1.10):
            reasons.append(f"DL TP {item.tp0:.2f} → {item.tp1:.2f}")
        if not (item.tp1 >= item.tpsep + 0.3):
            reasons.append(f"Dec {item.tp1:.2f} vs Sep {item.tpsep:.2f}")
        if not (item.vol1 >= item.vol0 * 0.95):
            reasons.append(f"volume {item.vol0:.0f} → {item.vol1:.0f} GB")
        values = (
            item.site,
            _short_tag(str(item.tag)),
            f"{item.tx0:.0f}",
            f"{item.tx1:.0f}",
            f"{item.tpsep:.2f}",
            f"{item.tp0:.2f}",
            f"{item.tp1:.2f}",
            "; ".join(reasons),
        )
        for col, text in enumerate(values):
            cell = grid.cell(row_i, col)
            _fill(cell, "FFF2CC" if row_i % 2 else "FFFFFF")
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER if col < 7 else PP_ALIGN.LEFT
            _set_run(cell.text_frame.paragraphs[0], text, 10, INK, col == 0)
    _footer(slide, 2, pages, "TX is Mbps. DL user throughput is Mbps. A site stays unsolved when the OSS long trend does not clear.")

    prs.save(OUT)
    print(f"wrote {OUT} solved {len(solved)} tx_only {len(tx_only)}")
    return OUT


if __name__ == "__main__":
    build()
