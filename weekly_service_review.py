"""
Audi EHD Weekly Service Review
==============================

Builds the weekly service review deck from the PowerPoint template and the
weekly queue export (CSV or Excel).

Changes made to the template:
    Slide 1  - "Date" placeholder is set to the week's date range.
    Slide 4  - The pasted KSL table picture is replaced by an editable table
               with KSL 2 and KSL 4 only, one column per day, shown as %.
                   KSL 2 = "Service Level %" column
                   KSL 4 = "Answer %" column
               Figures are coloured green / orange / red against the targets
               (see KSL_ROWS). The title becomes "KSL Overview CW <nn>".
               The text below the table is left as it is.
    Slide 5  - The pasted chart picture is replaced by an editable line chart
               of offered calls ("Offer" column) per day, with data labels and
               a dotted linear trend line. The title becomes
               "KSL Overview CW <nn> – Telephony". The text below is unchanged.
    Slide 3  - "CW xx" in the text box is replaced by the calendar week.
    All other slides are kept as they are.

"Interval Start" is the date column. If the file holds several rows for the
same day (e.g. several queues), they are combined: Service Level % is weighted
by answered calls and Answer % by offered calls.

Usage:
    1. Set TEMPLATE_PATH, DATA_PATH and OUTPUT_DIR below (or pass them on the
       command line, see --help).
    2. Run:  python weekly_service_review.py
    The output is named "Audi_EHD_Weekly_Service_Review_CW<nn>.pptx".

Requires:  pip install python-pptx pandas openpyxl
"""

import argparse
import os
import sys
from datetime import datetime

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
TEMPLATE_PATH = "Audi_EHD_Weekly_Service_Review_-_Capgemini.pptx"
DATA_PATH = "WeeklyQ.csv"
OUTPUT_DIR = "."

# (label, name, expected value text, data column, target, orange minimum)
# A value >= target is green, >= orange minimum is orange, else red.
KSL_ROWS = [
    ("KSL 2", "Telefonische Erreichbarkeit", "90% / 60s", "Service Level %", 0.90, 0.85),
    ("KSL 4", "Telefonische Annahmequote", "95%", "Answer %", 0.95, 0.90),
]

CHART_TITLE = "Audi Volumes Calls"

# Template colours (taken from the original table / chart pictures)
NAVY = RGBColor(0x0B, 0x1F, 0x5C)      # header fill
GREY = RGBColor(0xBF, 0xBF, 0xBF)      # month sub-header fill
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
GREEN = RGBColor(0x00, 0xB0, 0x50)
ORANGE = RGBColor(0xFF, 0xC0, 0x00)
RED = RGBColor(0xFF, 0x00, 0x00)
LINE_BLUE = RGBColor(0x1F, 0x5C, 0x7A)  # chart line

SLIDE_KSL = 4        # 1-based slide numbers in the template
SLIDE_TELEPHONY = 5
SLIDE_CSAT = 3


# --------------------------------------------------------------------------
# Data
# --------------------------------------------------------------------------
def _to_num(series):
    return pd.to_numeric(series.astype(str).str.strip().replace({"": None, "nan": None}),
                         errors="coerce")


def load_daily(path):
    """Return one row per day: Date, Offer, Answer, Service Level %, Answer %."""
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path, dtype=str)
    else:
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    df = df[df["Interval Start"].astype(str).str.strip() != ""].copy()

    df["Date"] = pd.to_datetime(df["Interval Start"].astype(str).str.strip(),
                                format="mixed", dayfirst=False).dt.normalize()
    for col in ("Offer", "Answer", "Service Level %", "Answer %"):
        df[col] = _to_num(df[col])

    rows = []
    for date, g in df.groupby("Date", sort=True):
        offer = g["Offer"].fillna(0).sum()
        answer = g["Answer"].fillna(0).sum()
        if len(g) == 1:
            sl = g["Service Level %"].iloc[0]
            ans_pct = g["Answer %"].iloc[0]
        else:
            w = g["Answer"].fillna(0)
            sl = (g["Service Level %"] * w).sum() / w.sum() if w.sum() else None
            w = g["Offer"].fillna(0)
            ans_pct = (g["Answer %"] * w).sum() / w.sum() if w.sum() else None
        rows.append({"Date": date, "Offer": int(offer), "Answer": int(answer),
                     "Service Level %": sl, "Answer %": ans_pct})
    if not rows:
        sys.exit("No data rows found in " + path)
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------
# PowerPoint helpers
# --------------------------------------------------------------------------
def remove_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def find_picture(slide):
    pics = [s for s in slide.shapes if s.shape_type == 13]  # PICTURE
    return max(pics, key=lambda s: s.width * s.height) if pics else None


def replace_in_runs(shape, old, new):
    """Replace text inside runs so formatting is kept."""
    if not shape.has_text_frame:
        return
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)


def set_title(slide, text):
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.type in (1, 3):  # TITLE / CENTER_TITLE
            tf = shape.text_frame
            first = tf.paragraphs[0]
            if first.runs:
                first.runs[0].text = text
                for r in first.runs[1:]:
                    r._r.getparent().remove(r._r)
            else:
                first.text = text
            for p in tf.paragraphs[1:]:
                p._p.getparent().remove(p._p)
            return


def style_cell(cell, text, size=10, bold=False, color=BLACK, fill=None,
               align=PP_ALIGN.CENTER):
    cell.text = ""
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = cell.margin_right = Emu(45720)
    cell.margin_top = cell.margin_bottom = Emu(18288)
    if fill is None:
        cell.fill.background()
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill


def kpi_colour(value, target, minimum):
    if value is None or pd.isna(value):
        return BLACK
    if value >= target - 1e-9:
        return GREEN
    if value >= minimum - 1e-9:
        return ORANGE
    return RED


def fmt_pct(value):
    return "–" if value is None or pd.isna(value) else f"{value * 100:.1f}%"


# --------------------------------------------------------------------------
# Slide builders
# --------------------------------------------------------------------------
def build_ksl_table(slide, daily, cw):
    set_title(slide, f"KSL Overview CW {cw:02d}")
    pic = find_picture(slide)
    if pic is not None:
        left, top, width = pic.left, pic.top, pic.width
        remove_shape(pic)
    else:
        left, top, width = Emu(786581), Emu(1042593), Emu(10423693)

    n_days = len(daily)
    n_cols = 3 + n_days
    n_rows = 2 + len(KSL_ROWS)
    row_h = Emu(420000)
    shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, row_h * n_rows)
    table = shape.table

    # Plain table look (no built-in banding)
    tbl_pr = shape._element.graphic.graphicData.tbl.tblPr
    tbl_pr.set("firstRow", "0")
    tbl_pr.set("bandRow", "0")

    fixed = [Emu(800000), Emu(2700000), Emu(1700000)]
    day_w = int((width - sum(fixed)) / n_days)
    for i, w in enumerate(fixed):
        table.columns[i].width = w
    for j in range(n_days):
        table.columns[3 + j].width = Emu(day_w)
    for r in table.rows:
        r.height = row_h

    # Header row 1
    style_cell(table.cell(0, 0), "", fill=NAVY)
    style_cell(table.cell(0, 1), "Service Level Name", bold=True, color=WHITE, fill=NAVY)
    style_cell(table.cell(0, 2), "Expected Value after CR", bold=True, color=WHITE, fill=NAVY)
    for j, d in enumerate(daily["Date"]):
        style_cell(table.cell(0, 3 + j), d.strftime("%a %d"), bold=True, color=WHITE, fill=NAVY)

    # Header row 2 (month), merged across consecutive days of the same month
    for c in range(3):
        style_cell(table.cell(1, c), "", fill=NAVY)
    table.cell(0, 0).merge(table.cell(1, 0))
    table.cell(0, 1).merge(table.cell(1, 1))
    table.cell(0, 2).merge(table.cell(1, 2))
    months = list(daily["Date"].dt.strftime("%b %Y"))
    j = 0
    while j < n_days:
        k = j
        while k + 1 < n_days and months[k + 1] == months[j]:
            k += 1
        for c in range(j, k + 1):
            style_cell(table.cell(1, 3 + c), "", fill=GREY)
        style_cell(table.cell(1, 3 + j), months[j], bold=True, fill=GREY)
        if k > j:
            table.cell(1, 3 + j).merge(table.cell(1, 3 + k))
        j = k + 1

    # KSL rows
    for i, (label, name, expected, col, target, minimum) in enumerate(KSL_ROWS):
        r = 2 + i
        style_cell(table.cell(r, 0), label, align=PP_ALIGN.LEFT)
        style_cell(table.cell(r, 1), name)
        style_cell(table.cell(r, 2), expected)
        for j, v in enumerate(daily[col]):
            style_cell(table.cell(r, 3 + j), fmt_pct(v), bold=True,
                       color=kpi_colour(v, target, minimum))


def build_offer_chart(slide, daily, cw):
    set_title(slide, f"KSL Overview CW {cw:02d} – Telephony")
    pic = find_picture(slide)
    if pic is not None:
        left, top, width, height = pic.left, pic.top, pic.width, pic.height
        remove_shape(pic)
    else:
        left, top, width, height = Emu(2554380), Emu(1160206), Emu(6902245), Emu(3358116)

    data = CategoryChartData()
    data.categories = [d.strftime("%a %d %b") for d in daily["Date"]]
    data.add_series("Offered Calls", [int(v) for v in daily["Offer"]])

    gframe = slide.shapes.add_chart(XL_CHART_TYPE.LINE, left, top, width, height, data)
    chart = gframe.chart
    chart.has_legend = False
    chart.has_title = True
    chart.chart_title.text_frame.text = CHART_TITLE
    tp = chart.chart_title.text_frame.paragraphs[0]
    tp.runs[0].font.size = Pt(14)
    tp.runs[0].font.bold = False
    tp.runs[0].font.color.rgb = RGBColor(0x40, 0x40, 0x40)

    plot = chart.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.size = Pt(10)
    dl.number_format = "0"
    dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.ABOVE

    series = plot.series[0]
    series.smooth = False
    series.format.line.color.rgb = LINE_BLUE
    series.format.line.width = Pt(2.5)
    series.marker.style = XL_MARKER_STYLE.NONE

    # Dotted linear trend line (python-pptx has no API for this -> raw XML)
    ser = series._element
    trend = etree.SubElement(ser, qn("c:trendline"))
    sppr = etree.SubElement(trend, qn("c:spPr"))
    ln = etree.SubElement(sppr, qn("a:ln"), w="12700", cap="rnd")
    fill = etree.SubElement(ln, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr"), val=str(LINE_BLUE))
    etree.SubElement(ln, qn("a:prstDash"), val="sysDot")
    etree.SubElement(trend, qn("c:trendlineType"), val="linear")
    etree.SubElement(trend, qn("c:dispRSqr"), val="0")
    etree.SubElement(trend, qn("c:dispEq"), val="0")
    # c:trendline must come before c:cat / c:val in the schema
    cat = ser.find(qn("c:cat"))
    if cat is not None:
        ser.remove(trend)
        cat.addprevious(trend)

    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(10)
        axis.tick_labels.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
        axis.format.line.fill.background()
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xD9, 0xD9, 0xD9)
    chart.value_axis.tick_labels.number_format = "0"
    chart.value_axis.tick_labels.number_format_is_linked = False


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def build_deck(template_path, data_path, output_dir):
    daily = load_daily(data_path)
    first, last = daily["Date"].min(), daily["Date"].max()
    cw = first.isocalendar()[1]

    prs = Presentation(template_path)
    slides = prs.slides

    # Slide 1: date range
    for shape in slides[0].shapes:
        if shape.has_text_frame and shape.text_frame.text.strip() == "Date":
            shape.text_frame.paragraphs[0].runs[0].text = (
                f"CW {cw:02d} | {first:%d %b} – {last:%d %b %Y}")

    # Slide 3: "CW xx" -> CW nn
    for shape in slides[SLIDE_CSAT - 1].shapes:
        replace_in_runs(shape, "CW xx", f"CW {cw:02d}")

    build_ksl_table(slides[SLIDE_KSL - 1], daily, cw)
    build_offer_chart(slides[SLIDE_TELEPHONY - 1], daily, cw)

    os.makedirs(output_dir, exist_ok=True)
    out = os.path.join(output_dir, f"Audi_EHD_Weekly_Service_Review_CW{cw:02d}.pptx")
    prs.save(out)

    # Console summary
    print(f"Saved: {out}")
    print(f"CW {cw:02d}: {first:%a %d %b %Y} – {last:%a %d %b %Y}\n")
    header = f"{'Day':<12}" + "".join(f"{r[0]:>9}" for r in KSL_ROWS) + f"{'Offered':>9}"
    print(header)
    for _, row in daily.iterrows():
        vals = "".join(f"{fmt_pct(row[r[3]]):>9}" for r in KSL_ROWS)
        print(f"{row['Date']:%a %d %b}  {vals}{row['Offer']:>9}")
    return out


def main():
    ap = argparse.ArgumentParser(description="Build the Audi EHD weekly service review deck.")
    ap.add_argument("--template", default=TEMPLATE_PATH, help="PowerPoint template (.pptx)")
    ap.add_argument("--data", default=DATA_PATH, help="Weekly queue export (.csv or .xlsx)")
    ap.add_argument("--out-dir", default=OUTPUT_DIR, help="Folder for the output deck")
    args = ap.parse_args()
    build_deck(args.template, args.data, args.out_dir)


if __name__ == "__main__":
    main()
