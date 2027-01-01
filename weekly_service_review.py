"""
Audi EHD Weekly Service Review
==============================

Fills the weekly service review deck from:
    - the weekly queue export (CSV or Excel)   -> KSL table + offered calls
    - the CSAT survey export (xlsx, "CF SL-250 Positive Service Desk Survey
      Result Rate - Details")                  -> CSAT chart + text
    - an optional image                        -> "Re-Scope" slide

The template is last week's finished deck (e.g.
Audi_EHD_Weekly_Service_Review_CW50.pptx). Slides are found by their title,
so their order may change:

    Title slide           "CW nn" in the title and "Date From d-m-yyyy to
                          d-m-yyyy" (first / last day of the queue export).
    Customer Satisfaction Editable column chart, one pair of bars per day:
                          Negative surveys (Target Reached = no) and positive
                          surveys (Target Reached = yes), in the deck's theme
                          colours (see CSAT_NEGATIVE / CSAT_POSITIVE).
                          Only surveys whose "Survey Time" falls in the week
                          (Mon-Sun) of the queue export are counted.
                          Text below: CW, overall sample size, number of
                          negative and of positive surveys.
    KSL Overview CW nn    Daily table: KSL 2 = "Service Level %",
                          KSL 4 = "Answer %", as percentages, coloured green /
                          orange / red against the targets (see KSL_ROWS).
                          A day column is added or removed when the week has
                          more or fewer days. The text below is not changed.
    ... – Telephony       Line chart of offered calls ("Offer") per day.
                          The text below is not changed.
    Re-Scope ...          The picture is replaced by --image (kept in the same
                          box, aspect ratio kept). Without --image it is kept.
    All other slides (Agenda, Improvement Plan, staffing, back cover) are kept
    as they are.

"Interval Start" is the date column of the queue export. If it holds several
rows for the same day (e.g. several queues), they are combined: Service
Level % is weighted by answered calls and Answer % by offered calls.

Usage:
    1. Set the paths below (or pass them on the command line, see --help).
    2. Run:  python weekly_service_review.py
    The output is named "Audi_EHD_Weekly_Service_Review_CW<nn>.pptx".

Example:
    python weekly_service_review.py --template Audi_EHD_Weekly_Service_Review_CW50.pptx
        --data WeeklyQ.csv --survey "1_100_CF SL-250 ....xlsx" --image rescope.png

Requires:  pip install python-pptx pandas openpyxl
"""

import argparse
import copy
import os
import re
import sys
import warnings

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.chart import XL_LEGEND_POSITION, XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

warnings.filterwarnings("ignore", message="Workbook contains no default style")

# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
TEMPLATE_PATH = "Audi_EHD_Weekly_Service_Review_CW50.pptx"
DATA_PATH = "WeeklyQ.csv"
SURVEY_PATH = "1_100_CF SL-250 Positive Service Desk Survey Result Rate.xlsx"
IMAGE_PATH = None          # picture for the "Re-Scope" slide, or None to keep it
OUTPUT_DIR = "."

# (label, name, expected value text, data column, target, orange minimum)
# A value >= target is green, >= orange minimum is orange, else red.
KSL_ROWS = [
    ("KSL 2", "Telefonische Erreichbarkeit", "90% / 60s", "Service Level %", 0.90, 0.85),
    ("KSL 4", "Telefonische Annahmequote", "95%", "Answer %", 0.95, 0.90),
]

SURVEY_TIME_COL = "Survey Time (Timezone based)"
SURVEY_RESULT_COL = "Target Reached"

GREEN = RGBColor(0x00, 0xB0, 0x50)
ORANGE = RGBColor(0xFF, 0xC0, 0x00)
RED = RGBColor(0xFF, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
# CSAT bars use the template's theme colours ("Capgemini Bright 2026"):
# accent 2 = bright blue #1DB8F2, accent 1 = Capgemini blue #0058AB.
CSAT_NEGATIVE = MSO_THEME_COLOR.ACCENT_2
CSAT_POSITIVE = MSO_THEME_COLOR.ACCENT_1
LABEL_GREY = RGBColor(0x40, 0x40, 0x40)
AXIS_GREY = RGBColor(0x59, 0x59, 0x59)
GRID_GREY = RGBColor(0xD9, 0xD9, 0xD9)

# Chart box on the CSAT slide, used when the slide has neither a chart nor a
# picture to take the position from.
CSAT_BOX = (Emu(1809135), Emu(1272905), Emu(8000792), Emu(3501142))


# --------------------------------------------------------------------------
# Data
# --------------------------------------------------------------------------
def _to_num(series):
    return pd.to_numeric(series.astype(str).str.strip().replace({"": None, "nan": None}),
                         errors="coerce")


def load_daily(path):
    """Queue export -> one row per day: Date, Offer, Answer, Service Level %, Answer %."""
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path, dtype=str)
    else:
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    df = df[df["Interval Start"].astype(str).str.strip().replace("nan", "") != ""].copy()

    df["Date"] = pd.to_datetime(df["Interval Start"].astype(str).str.strip(),
                                format="mixed", dayfirst=False).dt.normalize()
    for col in ("Offer", "Answer", "Service Level %", "Answer %"):
        df[col] = _to_num(df[col])

    rows = []
    for date, g in df.groupby("Date", sort=True):
        if len(g) == 1:
            sl, ans_pct = g["Service Level %"].iloc[0], g["Answer %"].iloc[0]
        else:
            w = g["Answer"].fillna(0)
            sl = (g["Service Level %"] * w).sum() / w.sum() if w.sum() else None
            w = g["Offer"].fillna(0)
            ans_pct = (g["Answer %"] * w).sum() / w.sum() if w.sum() else None
        rows.append({"Date": date, "Offer": int(g["Offer"].fillna(0).sum()),
                     "Service Level %": sl, "Answer %": ans_pct})
    if not rows:
        sys.exit("No data rows found in " + path)
    return pd.DataFrame(rows)


def load_csat(path, week_start):
    """Survey export -> one row per day of the week: Date, Negative, Positive."""
    raw = pd.read_excel(path, header=None)
    is_header = raw.apply(lambda r: (r.astype(str).str.strip() == SURVEY_RESULT_COL).any(), axis=1)
    if not is_header.any():
        sys.exit(f"Column '{SURVEY_RESULT_COL}' not found in {path}")
    df = pd.read_excel(path, header=int(is_header.idxmax()))
    df.columns = [str(c).strip() for c in df.columns]

    df["Time"] = pd.to_datetime(df[SURVEY_TIME_COL], errors="coerce", dayfirst=True)
    week_end = week_start + pd.Timedelta(days=7)
    df = df[(df["Time"] >= week_start) & (df["Time"] < week_end)].copy()
    df["Result"] = df[SURVEY_RESULT_COL].astype(str).str.strip().str.lower()
    df = df[df["Result"].isin(["yes", "no"])]
    df["Date"] = df["Time"].dt.normalize()

    counts = (pd.crosstab(df["Date"], df["Result"])
              .reindex(columns=["no", "yes"], fill_value=0)
              .rename(columns={"no": "Negative", "yes": "Positive"})
              .reset_index())
    return counts


# --------------------------------------------------------------------------
# PowerPoint helpers
# --------------------------------------------------------------------------
def remove_element(el):
    el.getparent().remove(el)


def find_slide(prs, pattern, exclude=None):
    for slide in prs.slides:
        title = slide.shapes.title
        text = title.text_frame.text if title is not None else ""
        if re.search(pattern, text, re.I) and not (exclude and re.search(exclude, text, re.I)):
            return slide
    return None


def largest(slide, kind):
    shapes = [s for s in slide.shapes if
              (kind == "picture" and s.shape_type == 13) or
              (kind == "chart" and s.has_chart) or
              (kind == "table" and s.has_table)]
    return max(shapes, key=lambda s: s.width * s.height) if shapes else None


def set_cw(shape, cw):
    """Replace the week number after "CW" in a shape's text, keeping formatting.
    Handles "CW50", "CW 50", "CW xx" and the number split over several runs."""
    if shape is None or not shape.has_text_frame:
        return
    num = str(cw)
    for para in shape.text_frame.paragraphs:
        runs = list(para.runs)
        for i, run in enumerate(runs):
            if re.search(r"CW ?(\d{1,2}|xx)\b", run.text):
                run.text = re.sub(r"(CW ?)(\d{1,2}|xx)\b", lambda m: m.group(1) + num, run.text)
            elif run.text.endswith("CW ") or run.text.endswith("CW"):
                # number in the following run(s), e.g. "CW " + "5" + "0 "
                first = True
                for nxt in runs[i + 1:]:
                    m = re.match(r"^(\d{1,2}|xx)?(\s*)$", nxt.text) if not first else \
                        re.match(r"^(\d{1,2}|xx)(.*)$", nxt.text, re.S)
                    if not m:
                        break
                    if first:
                        nxt.text = num + m.group(2)
                        first = False
                        if m.group(2):
                            break
                    elif m.group(1):
                        remove_element(nxt._r)
                    else:
                        break


def set_value_after_label(para, value):
    """In a paragraph like "Overall Sample size: 95", set the part after the
    colon to value, in the red value style."""
    runs = list(para.runs)
    label_i = next((i for i, r in enumerate(runs) if ":" in r.text), None)
    if label_i is None:
        return
    label = runs[label_i]
    head, _, tail = label.text.partition(":")
    label.text = head + ": "
    rest = runs[label_i + 1:]
    if rest:
        value_run = rest[0]
        for r in rest[1:]:
            remove_element(r._r)
    else:   # template text "…: xx" in one run -> new red run
        new_r = copy.deepcopy(label._r)
        label._r.addnext(new_r)
        value_run = para.runs[label_i + 1]
        value_run.font.color.rgb = RED
    value_run.text = str(value)


def set_cell_text(cell, text, color=None):
    """Set a table cell's text keeping its first run's formatting."""
    p = cell.text_frame.paragraphs[0]
    for extra in cell.text_frame.paragraphs[1:]:
        remove_element(extra._p)
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            remove_element(r._r)
        run = runs[0]
    else:
        run = p.add_run()
        run.text = text
    if color is not None:
        run.font.color.rgb = color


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


def month_label(dates, cw):
    months = []
    for d in dates:
        m = f"{d:%B %Y}"
        if m not in months:
            months.append(m)
    return " / ".join(months) + f" – CW {cw}"


# --------------------------------------------------------------------------
# Slides
# --------------------------------------------------------------------------
def fill_title_slide(slide, cw, first, last):
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        set_cw(shape, cw)
        text = shape.text_frame.text
        if text.strip().startswith("Date"):
            para = shape.text_frame.paragraphs[0]
            runs = para.runs
            date_txt = f"{first.day}-{first.month}-{first.year}"
            end_txt = f" to {last.day}-{last.month}-{last.year}"
            if len(runs) >= 3:                       # "Date From " | d1 | " to d2"
                runs[0].text = "Date From "
                runs[1].text = date_txt
                runs[2].text = end_txt
                for r in runs[3:]:
                    remove_element(r._r)
            elif runs:
                runs[0].text = "Date From " + date_txt + end_txt
                for r in runs[1:]:
                    remove_element(r._r)


def fill_ksl_table(slide, daily, cw):
    set_cw(slide.shapes.title, cw)
    shape = largest(slide, "table")
    if shape is None:
        sys.exit("KSL slide: no table found in the template")
    tbl = shape._element.graphic.graphicData.tbl
    grid = tbl.tblGrid
    rows = tbl.tr_lst
    first_day_col = 3
    n_days = len(daily)

    # Add / remove day columns so the table has one column per day
    cols = grid.findall(qn("a:gridCol"))
    have = len(cols) - first_day_col
    total_w = sum(int(c.get("w")) for c in cols[first_day_col:])
    while have < n_days:
        grid.append(copy.deepcopy(cols[-1]))
        for tr in rows:
            tr.append(copy.deepcopy(tr.tc_lst[-1]))
        have += 1
        cols = grid.findall(qn("a:gridCol"))
    while have > n_days:
        remove_element(cols[-1])
        for tr in rows:
            remove_element(tr.tc_lst[-1])
        have -= 1
        cols = grid.findall(qn("a:gridCol"))
    for i, c in enumerate(cols[first_day_col:]):
        c.set("w", str(total_w // n_days))
        ext = c.find(".//{http://schemas.microsoft.com/office/drawing/2014/main}colId")
        if ext is not None:
            ext.set("val", str(20000 + first_day_col + i))

    table = shape.table
    # Row 0: day names
    for j, d in enumerate(daily["Date"]):
        set_cell_text(table.cell(0, first_day_col + j), f"{d:%a %d %b}")

    # Row 1: month + CW, merged across all day columns
    tcs = rows[1].tc_lst
    for j, tc in enumerate(tcs[first_day_col:]):
        for attr in ("gridSpan", "hMerge"):
            if attr in tc.attrib:
                del tc.attrib[attr]
        if j == 0:
            if n_days > 1:
                tc.set("gridSpan", str(n_days))
        else:
            tc.set("hMerge", "1")
    set_cell_text(table.cell(1, first_day_col), month_label(daily["Date"], cw))

    # KSL rows (matched by the label in the first column)
    for label, name, expected, col, target, minimum in KSL_ROWS:
        r = next((i for i in range(len(rows)) if table.cell(i, 0).text.strip() == label), None)
        if r is None:
            print(f"Warning: row '{label}' not found in the KSL table")
            continue
        set_cell_text(table.cell(r, 1), name)
        set_cell_text(table.cell(r, 2), expected)
        for j, v in enumerate(daily[col]):
            set_cell_text(table.cell(r, first_day_col + j), fmt_pct(v),
                          kpi_colour(v, target, minimum))


def fill_offer_chart(slide, daily, cw):
    set_cw(slide.shapes.title, cw)
    shape = largest(slide, "chart")
    if shape is None:
        sys.exit("Telephony slide: no chart found in the template")
    chart = shape.chart
    data = CategoryChartData()
    data.categories = [f"{d:%a %d %b}" for d in daily["Date"]]
    data.add_series(chart.plots[0].series[0].name or "Offered Calls",
                    [int(v) for v in daily["Offer"]])
    chart.replace_data(data)


def _style_csat_chart(chart):
    chart.has_title = False
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(10)
    chart.legend.font.color.rgb = AXIS_GREY
    plot = chart.plots[0]
    plot.gap_width = 180
    plot.overlap = -35
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.size = Pt(10)
    dl.font.bold = True
    dl.font.color.rgb = LABEL_GREY
    dl.number_format = "0"
    dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    for ser, color in zip(plot.series, (CSAT_NEGATIVE, CSAT_POSITIVE)):
        ser.format.fill.solid()
        ser.format.fill.fore_color.theme_color = color
        ser.format.line.fill.background()
        ser.invert_if_negative = False

    va = chart.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = GRID_GREY
    va.major_gridlines.format.line.width = Pt(0.75)
    va.tick_label_position = XL_TICK_LABEL_POSITION.NONE
    va.format.line.fill.background()
    va.minimum_scale = 0

    ca = chart.category_axis
    ca.tick_labels.font.size = Pt(10)
    ca.tick_labels.font.color.rgb = AXIS_GREY
    ca.format.line.color.rgb = GRID_GREY
    ca.has_major_gridlines = False
    ca.major_tick_mark = XL_TICK_MARK.NONE
    va.major_tick_mark = XL_TICK_MARK.NONE


def fill_csat_slide(slide, csat):
    # Chart: reuse an existing chart, otherwise replace the picture with one
    data = CategoryChartData()
    data.categories = [f"{d.day}-{d:%b}" for d in csat["Date"]]
    data.add_series("Negative surveys", [int(v) for v in csat["Negative"]])
    data.add_series("Positive surveys", [int(v) for v in csat["Positive"]])

    chart_shape = largest(slide, "chart")
    if chart_shape is not None:
        chart_shape.chart.replace_data(data)
        chart = chart_shape.chart
    else:
        pic = largest(slide, "picture")
        if pic is not None:
            box = (pic.left, pic.top, pic.width, pic.height)
            remove_element(pic._element)
        else:
            box = CSAT_BOX
        chart_shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *box, data)
        chart_shape.name = "CSAT per Day"
        chart = chart_shape.chart
    _style_csat_chart(chart)

    # Text below the chart
    negative, positive = int(csat["Negative"].sum()), int(csat["Positive"].sum())
    values = {"overall sample": negative + positive,
              "negative surveys": negative,
              "positive surveys": positive}
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            text = para.text.lower()
            for key, v in values.items():
                if text.startswith(key) or key in text.split(":")[0]:
                    set_value_after_label(para, v)
    return negative, positive


def place_image(slide, image_path):
    pic = largest(slide, "picture")
    if pic is not None:
        left, top, box_w, box_h = pic.left, pic.top, pic.width, pic.height
        remove_element(pic._element)
    else:
        left, top, box_w, box_h = Emu(375994), Emu(1114048), Emu(11440012), Emu(5019879)
    new = slide.shapes.add_picture(image_path, left, top)
    scale = min(box_w / new.width, box_h / new.height)
    new.width, new.height = int(new.width * scale), int(new.height * scale)
    new.left = int(left + (box_w - new.width) / 2)
    new.top = int(top + (box_h - new.height) / 2)


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def build_deck(template_path, data_path, survey_path, image_path, output_dir):
    daily = load_daily(data_path)
    first, last = daily["Date"].min(), daily["Date"].max()
    iso = first.isocalendar()
    cw = iso[1]
    week_start = first - pd.Timedelta(days=first.weekday())
    csat = load_csat(survey_path, week_start)

    prs = Presentation(template_path)

    fill_title_slide(prs.slides[0], cw, first, last)

    csat_slide = find_slide(prs, r"Customer Satisfaction|Kundenzufriedenheit")
    if csat_slide is None:
        sys.exit("Customer Satisfaction slide not found in the template")
    if csat.empty:
        print("Warning: no surveys found for this week")
    for shape in csat_slide.shapes:
        set_cw(shape, cw)
    negative, positive = fill_csat_slide(csat_slide, csat)

    ksl_slide = find_slide(prs, r"KSL Overview", exclude=r"Telephony")
    fill_ksl_table(ksl_slide, daily, cw)

    tel_slide = find_slide(prs, r"Telephony")
    fill_offer_chart(tel_slide, daily, cw)

    if image_path:
        rescope = find_slide(prs, r"Re-Scope")
        if rescope is None:
            print("Warning: 'Re-Scope' slide not found; image not placed")
        else:
            place_image(rescope, image_path)

    os.makedirs(output_dir, exist_ok=True)
    out = os.path.join(output_dir, f"Audi_EHD_Weekly_Service_Review_CW{cw:02d}.pptx")
    prs.save(out)

    # Console summary
    print(f"Saved: {out}")
    print(f"CW {cw}: {first:%a %d %b %Y} – {last:%a %d %b %Y}\n")
    print(f"{'Day':<12}" + "".join(f"{r[0]:>9}" for r in KSL_ROWS) + f"{'Offered':>9}")
    for _, row in daily.iterrows():
        vals = "".join(f"{fmt_pct(row[r[3]]):>9}" for r in KSL_ROWS)
        print(f"{row['Date']:%a %d %b}  {vals}{row['Offer']:>9}")
    print(f"\nCSAT{'':<8}{'Negative':>9}{'Positive':>9}")
    for _, row in csat.iterrows():
        print(f"{row['Date']:%a %d %b}  {row['Negative']:>9}{row['Positive']:>9}")
    print(f"Sample size: {negative + positive}  negative: {negative}  positive: {positive}")
    if not image_path:
        print("\nNo --image given: the Re-Scope slide picture was kept as it is.")
    return out


def main():
    ap = argparse.ArgumentParser(description="Build the Audi EHD weekly service review deck.")
    ap.add_argument("--template", default=TEMPLATE_PATH, help="Last week's deck / template (.pptx)")
    ap.add_argument("--data", default=DATA_PATH, help="Weekly queue export (.csv or .xlsx)")
    ap.add_argument("--survey", default=SURVEY_PATH, help="CSAT survey export (.xlsx)")
    ap.add_argument("--image", default=IMAGE_PATH, help="Picture for the Re-Scope slide")
    ap.add_argument("--out-dir", default=OUTPUT_DIR, help="Folder for the output deck")
    args = ap.parse_args()
    build_deck(args.template, args.data, args.survey, args.image, args.out_dir)


if __name__ == "__main__":
    main()
