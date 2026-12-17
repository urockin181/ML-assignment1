#!/usr/bin/env python3

# =========================================================================== #
#  FILE PATHS - paste your paths here
#
#  In Windows Explorer right-click the folder -> "Copy as path"
#  (Windows 10: Shift + right-click). Then on the matching line below, select
#  the two empty quotes "" and paste over them - the paste brings its own
#  quotes. Keep the  r  in front, so the line looks like
#      DATA_FOLDER = r"C:\Users\me\Betriebsstatus\data"
#
#  DATA_FOLDER must contain exactly one .csv (the QMetrics export - the
#  report date is read from its "Interval Start" column) and
#  exactly one .xlsx (the "1_100_IM Raw Data Report" ticket export).
#  Complaints: a subfolder "Beschwerde" inside DATA_FOLDER with one .xlsx
#  (the Beschwerde Management file) fills the Beschwerden table on slide 3.
#
#  OUTPUT_PATH can be a folder (the file name is created automatically,
#  e.g. "Audi EHD Betriebsstatus 30-11-2026 - Capgemini.pptx") or a full
#  .pptx file path.
#  Leave a path as r"" and the script asks for it when it runs.
#
#  The PowerPoint template needs no path: keep it in the same folder as this
#  script. It is found by its name ("...Betriebsstatus...JJJJ...pptx", e.g.
#  "Audi EHD Betriebsstatus TTMMJJJJ - Capgemini.pptx").
# =========================================================================== #
DATA_FOLDER = r""
OUTPUT_PATH = r""
# =========================================================================== #

"""
Audi EHD - Täglicher Betriebsstatus generator.

Builds the daily status deck from the PowerPoint template, the Genesys
QMetrics export (CSV) and the IM Raw Data Report ticket export (XLSX, sheets
"Incident Records" and "Request Records").

    python betriebsstatus_report.py \
        --data     ./data               # folder: 1 QMetrics .csv + 1 IM .xlsx
        --output   ./reports            # folder or full .pptx path
        [--sc-volumen 507]              # asked interactively if omitted

Folders are taken from the command line, else from the FILE PATHS block at the
top of this file, else asked for at the prompt. The template is found next to
this script (--template overrides that). SC Volumen is always asked for
unless --sc-volumen is given, and KSL 4 unless --ksl4 is given.

Figures
-------
KSL 2 - Tel. Erreichbarkeit  = sum(Handled In SLA) / sum(Answer)    (QMetrics)
KSL 4 - Tel. Annahmequote    = entered by the user (e.g. 98,50)
Anrufe Brutto                = sum(Answer)                          (QMetrics)
Tickets (IM Raw Data Report, Incident + Request sheet) whose Open Time is on
the report date, split by Call Code (see CALL_CODE_RULES):
  Anrufe Netto               = Call Code "Phone"
  Mail                       = Call Code "E-Mail"
  Chat                       = Call Code "Chat"
  SelfService                = Call Code containing "myServe"
  and whose Open Group is in OPEN_GROUPS (switch: FILTER_BY_OPEN_GROUP)
SC Volumen                   = entered by the user
Beschwerden (slide 3 table)  = DATA_FOLDER/Beschwerde/*.xlsx, rows whose
                               "Opened At" is on the report date:
                               Ticketnummer = Complaint Ticket,
                               Open time = Opened At,
                               Verursacher = Responsible Group,
                               Status = Complaint Status

The report date comes from the QMetrics "Interval Start" column
("11/30/26 12:00 AM" -> 30.11.2026); the file name is only a fallback.
"""

import argparse
import copy
import re
import sys
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #
KSL2_TARGET = 90.0   # % – Tel. Erreichbarkeit
KSL4_TARGET = 95.0   # % – Tel. Annahmequote
# Slide 3 KSL cell colours
OK_FILL = "D6EFDA"    # light green  : target met
WARN_FILL = "FFE0B3"  # light orange : below target, but >= WARN_LIMIT
NOK_FILL = "F8D7DC"   # red          : below WARN_LIMIT
WARN_LIMIT = 85.0     # %

KSL_DECIMALS = 2      # decimal places for KSL 2 / KSL 4
BAR_HEADROOM = 1.15   # axis max = largest bar on the slide x this factor
GAUGE_VALUE_PT = 12   # font size of the % value inside the slide-2 gauges
DECIMAL_SEP = ","     # German decimal comma; set to "." for 98.50 %

# Ticket figures: tickets opened on the report date, counted by Call Code.
#   figure        : (how the Call Code is compared, text)
CALL_CODE_RULES = {
    "netto":       ("equals",   "Phone"),     # Anrufe Netto
    "mail":        ("equals",   "E-Mail"),    # Mail
    "chat":        ("equals",   "Chat"),      # Chat
    "selfservice": ("contains", "myServe"),   # SelfService (myServeSST, ...)
}

# Set to True to also require the ticket's Open Group to be one of
# OPEN_GROUPS below.
FILTER_BY_OPEN_GROUP = True

# Open Group values that count (only used when FILTER_BY_OPEN_GROUP = True).
# Compared ignoring upper/lower case and extra spaces (the export writes "...EHDD 365565  Parallelbetrieb" with two spaces).
OPEN_GROUPS = [
    "EHDD Backoffice Support AUDI Germany",
    "EHDD Clearing Support AUDI Germany",
    "EHDD TRAINING Support AUDI Germany",
    "EHDD 36565 Service Desk AUDI Germany",
    "Service Desk AUDI Germany EHDD 365565 Parallelbetrieb",
]
COMPLAINT_FOLDER = "Beschwerde"          # subfolder of DATA_FOLDER
COMPLAINT_TIME_FORMAT = "%Y-%m-%d %H:%M"  # how "Open time" is written

SELF_SERVICE_CATEGORY = "myServe"
CHAT_CATEGORY = "HCL Chats"
SC_VOLUME_CATEGORY = "Audi"

WEEKDAYS_DE = ["Montag", "Dienstag", "Mittwoch", "Donnerstag",
               "Freitag", "Samstag", "Sonntag"]
MONTHS = {"jan": 1, "feb": 2, "mar": 3, "mär": 3, "mrz": 3, "apr": 4,
          "may": 5, "mai": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9,
          "oct": 10, "okt": 10, "nov": 11, "dec": 12, "dez": 12}

SLIDE_W_IN = 13.333
MARGIN_IN = 0.3


# --------------------------------------------------------------------------- #
# Input helpers
# --------------------------------------------------------------------------- #
def ask_path(value, prompt, must_exist=True):
    while True:
        if not value:
            value = input(prompt).strip()
        value = value.strip().strip('"').strip("'")
        p = Path(value).expanduser()
        if not must_exist or p.exists():
            return p
        print(f"  File not found: {p}")
        value = None


def ask_folder(value, prompt):
    while True:
        p = ask_path(value, prompt)
        if p.is_dir():
            return p
        print(f"  Not a folder: {p}")
        value = None


def find_data_files(folder):
    """Exactly one .csv (QMetrics) and one .xlsx (IM Raw Data Report).
    Excel's "~$..." lock files (present while a file is open) are ignored."""
    def pick(ext, what):
        files = sorted(p for p in folder.glob(f"*{ext}")
                       if p.is_file() and not p.name.startswith("~$"))
        if len(files) == 1:
            print(f"{what}: {files[0].name}")
            return files[0]
        if not files:
            sys.exit(f"No {ext} file ({what}) found in {folder}")
        names = "\n".join(f"    {p.name}" for p in files)
        sys.exit(f"{len(files)} {ext} files found in {folder}, expected one "
                 f"({what}):\n{names}\nLeave only today's file in the folder.")
    return pick(".csv", "QMetrics"), pick(".xlsx", "IM Raw Data Report")


def find_template():
    """The template lives next to this script. Its name contains
    "Betriebsstatus" and the date placeholder "JJJJ"; finished reports carry a
    real date instead, so they are never picked up by mistake."""
    folder = Path(__file__).resolve().parent
    found = sorted(p for p in folder.glob("*.pptx")
                   if "betriebsstatus" in p.name.lower()
                   and "jjjj" in p.name.lower()
                   and not p.name.startswith("~$"))      # PowerPoint lock file
    if not found:
        sys.exit(
            f"No template found in {folder}\n"
            "Put the template (e.g. 'Audi EHD Betriebsstatus TTMMJJJJ - "
            "Capgemini.pptx') in the same folder as this script.")
    if len(found) > 1:
        print("  More than one template found, using the first:")
        for p in found:
            print(f"    {p.name}")
    print(f"Template: {found[0].name}")
    return found[0]


def ask_percent(value, prompt):
    """A percentage typed as 98,50 / 98.5 / 98,5 % (0 to 100)."""
    while True:
        if value is None or str(value).strip() == "":
            value = input(prompt).strip()
        text = str(value).replace("%", "").replace(",", ".").strip()
        try:
            n = float(text)
            if 0 <= n <= 100:
                return n
        except ValueError:
            pass
        print("  Please enter a percentage between 0 and 100, e.g. 98,50")
        value = None


def ask_int(value, prompt):
    while True:
        if value is None or str(value).strip() == "":
            value = input(prompt).strip()
        try:
            n = int(str(value).strip())
            if n >= 0:
                return n
        except ValueError:
            pass
        print("  Please enter a whole number >= 0.")
        value = None


# --------------------------------------------------------------------------- #
# Data
# --------------------------------------------------------------------------- #
def _date_from_name(qmetrics_path):
    """Fallback only: 30Nov26 / 30-11-2026 / 30.11.2026 in the file name."""
    name = qmetrics_path.stem
    m = re.search(r"(\d{1,2})[\s._-]?([A-Za-zä]{3})[a-z]*[\s._-]?(\d{2,4})", name)
    if m and m.group(2).lower() in MONTHS:
        d, mon, y = int(m.group(1)), MONTHS[m.group(2).lower()], int(m.group(3))
        return date(y + 2000 if y < 100 else y, mon, d)
    m = re.search(r"(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{2,4})", name)
    if m:
        d, mon, y = (int(g) for g in m.groups())
        return date(y + 2000 if y < 100 else y, mon, d)
    return None


def report_date_from(qmetrics_path, qm):
    """The report date is the date in the QMetrics "Interval Start" column.

    Genesys writes it US style, month first: "11/30/26 12:00 AM". If the
    intervals span several dates, the date with the most intervals wins."""
    if "Interval Start" in qm.columns:
        text = qm["Interval Start"].dropna().astype(str).str.strip()
        starts = pd.to_datetime(text, format="%m/%d/%y %I:%M %p", errors="coerce")
        if starts.isna().all():                     # other export settings
            starts = pd.to_datetime(text, format="mixed", errors="coerce")
        days = starts.dropna().dt.date.value_counts()
        if not days.empty:
            if len(days) > 1:
                listed = ", ".join(f"{d:%d.%m.%Y} ({n})" for d, n in days.items())
                print(f"  Note: Interval Start holds several dates: {listed}; "
                      f"using {days.index[0]:%d.%m.%Y}.")
            return days.index[0]
    fallback = _date_from_name(qmetrics_path)
    if fallback is None:
        sys.exit("Could not read the report date from the QMetrics "
                 "'Interval Start' column or the file name.")
    print("  Note: 'Interval Start' not readable; date taken from the file name.")
    return fallback


def pct(numerator, denominator):
    return 100.0 * numerator / denominator if denominator else 0.0


def round_pct(value):
    """Round half-up to KSL_DECIMALS places (98.505 -> 98.51)."""
    step = Decimal(1).scaleb(-KSL_DECIMALS)
    return float(Decimal(str(value)).quantize(step, rounding=ROUND_HALF_UP))


def fmt_pct(value):
    """KSL value as shown on the slides, e.g. 98,50 %."""
    text = f"{round_pct(value):.{KSL_DECIMALS}f}"
    return text.replace(".", DECIMAL_SEP) + " %"


def load_qmetrics(path):
    qm = pd.read_csv(path, dtype=str)
    qm.columns = [c.strip().rstrip("*").strip() for c in qm.columns]

    def total(col):
        return pd.to_numeric(qm[col], errors="coerce").fillna(0).sum()

    offer, answer, in_sla = total("Offer"), total("Answer"), total("Handled In SLA")
    return qm, {
        "offer": int(offer),
        "answer": int(answer),
        "handled_in_sla": int(in_sla),
        "ksl2": pct(in_sla, answer),
    }


def _norm(text):
    """Lower case, single spaces - for comparing names and column headers."""
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _column(header, wanted):
    """Position of the first column whose header starts with `wanted`
    ("Open Time\n(Timezone based)" -> "open time ..."). Headers repeat in
    this export (e.g. "CI Type"), so columns are picked by position."""
    for i, h in enumerate(header):
        if _norm(h).startswith(wanted):
            return i
    return None


def load_complaints(data_dir, report_date):
    """Complaints opened on the report date from the Beschwerde workbook.

    Returns a list of (Ticketnummer, Open time, Verursacher, Status). A missing
    folder or file only gives a note; the Beschwerden table then stays empty."""
    folder = next((p for p in data_dir.iterdir()
                   if p.is_dir() and p.name.lower() == COMPLAINT_FOLDER.lower()),
                  None)
    if folder is None:
        print(f"  Note: no '{COMPLAINT_FOLDER}' folder in {data_dir}; "
              "Beschwerden table left empty.")
        return []
    files = sorted(p for p in folder.glob("*.xlsx")
                   if p.is_file() and not p.name.startswith("~$"))
    if len(files) != 1:
        names = ", ".join(p.name for p in files) or "none"
        sys.exit(f"Expected one .xlsx in {folder}, found: {names}")
    print(f"Beschwerde: {files[0].name}")

    wanted = {"complaint ticket": "ticket", "opened at": "opened",
              "responsible group": "group", "complaint status": "status"}
    for name, raw in pd.read_excel(files[0], sheet_name=None, header=None).items():
        for i in range(min(25, len(raw))):
            header = [_norm(v) for v in raw.iloc[i]]
            if not all(k in header for k in wanted):
                continue
            cols = {v: header.index(k) for k, v in wanted.items()}
            rows = raw.iloc[i + 1:]
            opened = pd.to_datetime(rows.iloc[:, cols["opened"]], errors="coerce")
            today = rows[opened.dt.date == report_date].copy()
            today["__opened"] = opened[today.index]
            today = today.sort_values("__opened")

            def text(row, key):
                v = row.iloc[cols[key]]
                return "" if pd.isna(v) else str(v).strip()

            return [(text(r, "ticket"), r["__opened"].strftime(COMPLAINT_TIME_FORMAT),
                     text(r, "group"), text(r, "status"))
                    for _, r in today.iterrows()]
    sys.exit(f"No sheet in {files[0].name} has the columns Complaint Ticket, "
             "Opened At, Responsible Group and Complaint Status.")


def _code_matches(code, rule):
    how, text = rule
    if how == "equals":
        return code.str.lower() == text.lower()
    if how == "contains":
        return code.str.contains(text, case=False, regex=False)
    raise ValueError(f"Unknown Call Code rule {rule!r}")


def load_tickets(path, report_date):
    """Anrufe Netto, Mail, Chat and SelfService from the IM Raw Data Report.

    Every sheet with "Open Time" and "Call Code" columns is used (Incident
    Records and Request Records). The header row is searched for, because the
    incident sheet has a title block above it."""
    groups = {_norm(g) for g in OPEN_GROUPS}
    needed = ["open time", "call code"] + (["open group"] if FILTER_BY_OPEN_GROUP else [])
    result = {key: 0 for key in CALL_CODE_RULES}
    result["per_sheet"] = {}
    used = 0
    for name, raw in pd.read_excel(path, sheet_name=None, header=None).items():
        header_row = next(
            (i for i in range(min(25, len(raw)))
             if all(_column(list(raw.iloc[i]), k) is not None for k in needed)),
            None)
        if header_row is None:
            print(f"  (sheet '{name}' skipped: no header with "
                  f"{', '.join(repr(k.title()) for k in needed)})")
            continue
        header = list(raw.iloc[header_row])
        cols = {k: _column(header, k) for k in needed}
        rows = raw.iloc[header_row + 1:].dropna(how="all")
        opened = pd.to_datetime(rows.iloc[:, cols["open time"]],
                                errors="coerce", dayfirst=True)
        code = rows.iloc[:, cols["call code"]].fillna("").astype(str).str.strip()
        selected = opened.dt.date == report_date
        if FILTER_BY_OPEN_GROUP:
            selected &= rows.iloc[:, cols["open group"]].map(_norm).isin(groups)

        counts = {key: int((selected & _code_matches(code, rule)).sum())
                  for key, rule in CALL_CODE_RULES.items()}
        for key, n in counts.items():
            result[key] += n
        result["per_sheet"][name] = counts
        used += 1
    if not used:
        sys.exit("No sheet with 'Open Time' and 'Call Code' columns found in "
                 f"{path.name}.")
    return result


# --------------------------------------------------------------------------- #
# PowerPoint helpers
# --------------------------------------------------------------------------- #
def shape(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(f"Shape '{name}' not found on slide {slide.slide_id}")


def set_runs(text_frame, mapping):
    """Replace text inside runs, keeping each run's formatting."""
    for para in text_frame.paragraphs:
        for run in para.runs:
            for old, new in mapping.items():
                if old in run.text:
                    run.text = run.text.replace(old, new)


def set_single_text(sh, text):
    """Put text into the first run, blank the others (formatting kept)."""
    runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def set_cell_text(cell, text):
    runs = [r for p in cell.text_frame.paragraphs for r in p.runs]
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def set_cell_fill(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    fill = tcPr.find(qn("a:solidFill"))
    if fill is None:
        fill = etree.SubElement(tcPr, qn("a:solidFill"))
    for child in list(fill):
        fill.remove(child)
    etree.SubElement(fill, qn("a:srgbClr")).set("val", hex_color)


def shared_axis_max(columns):
    """One value-axis maximum for every bar chart on a slide, so bar heights
    are comparable across charts (365 is drawn shorter than 928). The extra
    headroom keeps the data label above the tallest bar inside the chart."""
    top = max((v for _, _, _, vals in columns for v in vals), default=0)
    return (top if top > 0 else 1) * BAR_HEADROOM


def replace_bar(chart, categories, values, label_size_pt, axis_max):
    data = CategoryChartData()
    data.categories = categories
    data.add_series("Volumen", values)
    chart.replace_data(data)
    # Shared maximum across the slide (see shared_axis_max)
    scaling = chart._chartSpace.find(".//" + qn("c:valAx") + "/" + qn("c:scaling"))
    mx = scaling.find(qn("c:max"))
    if mx is None:
        mx = etree.SubElement(scaling, qn("c:max"))
    mx.set("val", str(axis_max))
    # Same plot geometry and category-label size for every bar chart
    plot_layout = chart._chartSpace.find(".//" + qn("c:plotArea") + "/" + qn("c:layout"))
    if plot_layout is not None:
        for child in list(plot_layout):
            plot_layout.remove(child)
    for rpr in chart._chartSpace.findall(
            ".//" + qn("c:catAx") + "//" + qn("a:defRPr")):
        rpr.set("sz", str(int(label_size_pt * 100)))


def replace_gauge(chart, percent):
    """Half-doughnut gauge, kept exactly as in the template (no rotation).

    The doughnut starts at 12 o'clock and runs clockwise over
    "Ist rechts" (filled), "Rest" (grey), "Ausgeblendet" (hidden lower half)
    and "Ist links" (filled left quarter). From 50 % up this is the template's
    own 4-point series. Below 50 % the left quarter has to be part filled, part
    grey, so a fifth grey point "Rest links" is appended after "Ist links".
    """
    p = round(max(0.0, min(100.0, percent)), 2)
    data = CategoryChartData()
    if p >= 50:
        data.categories = ["Ist rechts", "Rest", "Ausgeblendet", "Ist links"]
        data.add_series("KSL", (round(p - 50, 2), round(100 - p, 2), 100, 50))
    else:
        data.categories = ["Ist rechts", "Rest", "Ausgeblendet", "Ist links", "Rest links"]
        data.add_series("KSL", (0, 50, 100, p, round(50 - p, 2)))
    chart.replace_data(data)

    ser = chart._chartSpace.find(".//" + qn("c:ser"))
    dpts = ser.findall(qn("c:dPt"))
    if p < 50 and len(dpts) == 4:
        grey = copy.deepcopy(dpts[1])            # same look as "Rest"
        grey.find(qn("c:idx")).set("val", "4")
        ext = grey.find(qn("c:extLst"))
        if ext is not None:
            grey.remove(ext)
        dpts[3].addnext(grey)


def place(sh, x=None, y=None, w=None, h=None):
    if x is not None:
        sh.left = Inches(x)
    if y is not None:
        sh.top = Inches(y)
    if w is not None:
        sh.width = Inches(w)
    if h is not None:
        sh.height = Inches(h)


def center_x(sh, cx):
    sh.left = Emu(int(Inches(cx) - sh.width / 2))


def set_table_width(tbl_shape, width_in):
    cols = tbl_shape.table.columns
    total = sum(c.width for c in cols)
    target = int(Inches(width_in))
    acc = 0
    for i, c in enumerate(cols):
        w = target - acc if i == len(cols) - 1 else int(c.width * target / total)
        c.width = Emu(w)
        acc += w
    tbl_shape.width = Emu(target)


def ksl_fill(value, target):
    if value >= target:
        return OK_FILL
    if value >= WARN_LIMIT:
        return WARN_FILL
    return NOK_FILL


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# --------------------------------------------------------------------------- #
# Slide builders
# --------------------------------------------------------------------------- #
def _next_shape_id(slide):
    ids = [int(e.get("id")) for e in slide.shapes._spTree.iter(qn("p:cNvPr"))]
    return max(ids, default=0) + 1


def clone_label(slide, src, name, text):
    """Copy of a text box (same font, size, colour) with new text."""
    el = copy.deepcopy(src._element)
    cnv = el.find(".//" + qn("p:cNvPr"))
    cnv.set("id", str(_next_shape_id(slide)))
    cnv.set("name", name)
    slide.shapes._spTree.append(el)
    new = shape(slide, name)
    set_single_text(new, text)
    return new


def clone_chart(slide, src, name):
    """Copy of a bar chart with its own chart part and workbook, so it can
    hold different data. The template has no Chat chart; it is made from the
    Mail chart so it looks exactly the same."""
    data = CategoryChartData()
    data.categories = ["x"]
    data.add_series("Volumen", (1,))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                src.left, src.top, src.width, src.height, data)
    gf.name = name
    new_cs = gf.chart._chartSpace
    rid = new_cs.find(qn("c:externalData")).get(qn("r:id"))
    for child in list(new_cs):
        new_cs.remove(child)
    for child in src.chart._chartSpace:
        new_cs.append(copy.deepcopy(child))
    new_cs.find(qn("c:externalData")).set(qn("r:id"), rid)
    return gf


def build_slide1(slide, d):
    set_runs(shape(slide, "Text Placeholder 17").text_frame,
             {"DD/MM/YYYY": d.strftime("%d/%m/%Y")})


def header_common(slide, d):
    weekday = WEEKDAYS_DE[d.weekday()]
    tb = shape(slide, "TextBox 19")
    runs = tb.text_frame.paragraphs[0].runs
    runs[-1].text = f"{weekday}, {d.strftime('%d.%m.%Y')}"
    footer = shape(slide, "Footer Placeholder 17")
    for r in footer.text_frame.paragraphs[0].runs:
        r.text = re.sub(r"\d{2}\.\d{2}\.\d{4}", d.strftime("%d.%m.%Y"), r.text)
    # Title and date line on the same left margin as the content
    place(shape(slide, "Title 4"), x=MARGIN_IN, w=SLIDE_W_IN - 2 * MARGIN_IN)
    place(tb, x=MARGIN_IN)


def build_slide2(slide, d, k):
    header_common(slide, d)
    content_w = SLIDE_W_IN - 2 * MARGIN_IN

    # ---- KSL gauges: same size, same height, mirrored around the centre ----
    gauges = [
        ("TextBox 20", "Chart 21", "TextBox 22", "TextBox 23", k["ksl2"]),
        ("TextBox 24", "Chart 25", "TextBox 26", "TextBox 27", k["ksl4"]),
    ]
    for i, (lbl, ch, val, goal, value) in enumerate(gauges):
        cx = MARGIN_IN + content_w * (0.25 if i == 0 else 0.75)
        lbl_s, ch_s, val_s, goal_s = (shape(slide, n) for n in (lbl, ch, val, goal))
        place(lbl_s, y=1.36, w=3.0, h=0.3)
        place(ch_s, y=1.57, w=2.08, h=2.08)
        place(val_s, y=2.31, w=1.6, h=0.3)
        place(goal_s, y=2.74, w=2.0, h=0.3)
        for s in (lbl_s, ch_s, val_s, goal_s):
            center_x(s, cx)
        replace_gauge(ch_s.chart, value)
        set_single_text(val_s, fmt_pct(value))
        # Two decimals make the number wider; shrink it so it stays inside
        # the white centre of the gauge (blue text on the blue arc is unreadable).
        for r in val_s.text_frame.paragraphs[0].runs:
            r.font.size = Pt(GAUGE_VALUE_PT)

    # ---- Volumes: five equal columns, Tagesvolumen = 4, SC Volumen = 1 ----
    clone_label(slide, shape(slide, "TextBox 42"), "Chat Label", "Chat")
    clone_chart(slide, shape(slide, "Chart 43"), "Chat Chart")
    gap = 0.3
    col_w = (content_w - 4 * gap) / 5
    col_x = [MARGIN_IN + i * (col_w + gap) for i in range(5)]
    place(shape(slide, "TextBox 36"), x=col_x[0], y=3.35, w=4 * col_w + 3 * gap, h=0.35)
    place(shape(slide, "TextBox 37"), x=col_x[4], y=3.35, w=col_w, h=0.35)

    columns = [
        ("TextBox 38", "Chart 39", ["Brutto", "Netto"], [k["answer"], k["netto"]]),
        ("TextBox 42", "Chart 43", ["Netto"], [k["mail"]]),
        ("Chat Label", "Chat Chart", [CHAT_CATEGORY], [k["chat"]]),
        ("TextBox 44", "Chart 45", [SELF_SERVICE_CATEGORY], [k["selfservice"]]),
        ("TextBox 48", "Chart 9", [SC_VOLUME_CATEGORY], [k["sc_volume"]]),
    ]
    axis_max = shared_axis_max(columns)
    for i, (lbl, ch, cats, vals) in enumerate(columns):
        lbl_s, ch_s = shape(slide, lbl), shape(slide, ch)
        place(lbl_s, x=col_x[i], y=3.80, w=col_w, h=0.27)
        place(ch_s, y=4.05, w=min(1.8, col_w), h=1.25)
        center_x(ch_s, col_x[i] + col_w / 2)
        replace_bar(ch_s.chart, cats, vals, label_size_pt=9, axis_max=axis_max)

    # ---- Definitions: one row grid, labels and texts on the same baseline ----
    pairs = [("TextBox 51", "TextBox 52"), ("TextBox 53", "TextBox 54"),
             ("TextBox 55", "TextBox 56"), ("TextBox 57", "TextBox 58"),
             ("TextBox 59", "TextBox 60"), ("TextBox 61", "TextBox 62"),
             ("TextBox 63", "TextBox 64")]
    for i, (a, b) in enumerate(pairs):
        y = 5.76 + i * 0.195
        h = 0.18 if i < len(pairs) - 1 else 0.54
        place(shape(slide, a), x=MARGIN_IN, y=y, w=3.05, h=h)
        place(shape(slide, b), x=3.4, y=y, w=SLIDE_W_IN - MARGIN_IN - 3.4, h=h)
    place(shape(slide, "TextBox 50"), x=MARGIN_IN, w=content_w)


def fill_complaints(tbl_shape, complaints):
    """Write the complaints into the Beschwerden table (header + rows).
    The template has one empty row; more rows are copies of it. Rows get
    lower when there are several, so the table stays above the footer."""
    a_tbl = tbl_shape.table._tbl
    rows = a_tbl.findall(qn("a:tr"))
    header_tr, body_tr = rows[0], rows[1]
    run_style = header_tr.find(".//" + qn("a:rPr"))    # 9 pt, same colour/font
    for _ in range(len(complaints) - 1):
        a_tbl.append(copy.deepcopy(body_tr))
    body = a_tbl.findall(qn("a:tr"))[1:]

    free_in = 7.20 - tbl_shape.top / 914400 - int(header_tr.get("h")) / 914400
    row_in = min(0.42, max(0.22, free_in / max(1, len(body))))
    for tr, values in zip(body, complaints):
        tr.set("h", str(int(Inches(row_in))))
        for tc, value in zip(tr.findall(qn("a:tc")), values):
            para = tc.find(".//" + qn("a:p"))
            for r in para.findall(qn("a:r")):
                para.remove(r)
            run = etree.SubElement(para, qn("a:r"))
            run.append(copy.deepcopy(run_style))
            etree.SubElement(run, qn("a:t")).text = value
            end = para.find(qn("a:endParaRPr"))
            if end is not None:                        # must stay last
                para.remove(end)
                para.append(end)
    total = int(header_tr.get("h")) + sum(int(tr.get("h")) for tr in body)
    tbl_shape.height = Emu(total)
    if tbl_shape.top / 914400 + total / 914400 > 7.25:
        print(f"  Note: {len(complaints)} complaints - the Beschwerden table "
              "reaches the footer; check slide 3.")


def build_slide3(slide, d, k):
    header_common(slide, d)
    left_w, right_w, gap = 9.1, 3.4, 0.3
    margin = (SLIDE_W_IN - left_w - right_w - gap) / 2
    left_x, right_x = margin, margin + left_w + gap

    for name in ("Table 20", "Table 21", "Table 22", "Table 37",
                 "Table 38", "Table 39", "Table 40"):
        tbl = shape(slide, name)
        set_table_width(tbl, left_w)
        place(tbl, x=left_x)
    place(shape(slide, "Table 41"), x=right_x)
    set_table_width(shape(slide, "Table 41"), right_w)
    place(shape(slide, "TextBox 42"), x=right_x + 0.04, w=right_w - 0.08)

    # KSL values + traffic-light fill
    cells = shape(slide, "Table 21").table.rows[1].cells
    for cell, value, target in ((cells[0], k["ksl2"], KSL2_TARGET),
                                (cells[1], k["ksl4"], KSL4_TARGET)):
        shown = round_pct(value)   # colour follows the number on the slide
        set_cell_text(cell, fmt_pct(value))
        set_cell_fill(cell, ksl_fill(shown, target))

    # Volumes: five equal columns across the left block
    clone_label(slide, shape(slide, "TextBox 27"), "Chat Label", "Chat")
    clone_chart(slide, shape(slide, "Chart 3"), "Chat Chart")
    col_w = left_w / 5
    columns = [
        ("TextBox 23", "Chart 24", ["Brutto", "Netto"], [k["answer"], k["netto"]]),
        ("TextBox 27", "Chart 3", ["Netto"], [k["mail"]]),
        ("Chat Label", "Chat Chart", [CHAT_CATEGORY], [k["chat"]]),
        ("TextBox 29", "Chart 30", [SELF_SERVICE_CATEGORY], [k["selfservice"]]),
        ("TextBox 33", "Chart 34", [SC_VOLUME_CATEGORY], [k["sc_volume"]]),
    ]
    axis_max = shared_axis_max(columns)
    for i, (lbl, ch, cats, vals) in enumerate(columns):
        x0 = left_x + i * col_w
        lbl_s, ch_s = shape(slide, lbl), shape(slide, ch)
        place(lbl_s, x=x0, y=3.17, w=col_w, h=0.28)
        for p in lbl_s.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
        place(ch_s, y=3.45, w=min(1.65, col_w - 0.1), h=1.28)
        center_x(ch_s, x0 + col_w / 2)
        replace_bar(ch_s.chart, cats, vals, label_size_pt=8, axis_max=axis_max)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Audi EHD daily status deck")
    ap.add_argument("--template", help="template .pptx (default: found next to this script)")
    ap.add_argument("--data", help="folder with the QMetrics .csv and the IM Raw Data Report .xlsx")
    ap.add_argument("--output", help="output folder or .pptx file")
    ap.add_argument("--ksl4", help="KSL 4 Tel. Annahmequote in %% (asked if omitted)")
    ap.add_argument("--sc-volumen", dest="sc_volume",
                    help="SC Volumen (asked if omitted)")
    a = ap.parse_args()

    template = (ask_path(a.template, "Path to the PowerPoint template (.pptx): ")
                if a.template else find_template())
    data_dir = ask_folder(a.data or DATA_FOLDER,
                          "Data folder (QMetrics .csv + IM Raw Data Report .xlsx): ")
    qm_path, tk_path = find_data_files(data_dir)
    out_arg = ask_path(a.output or OUTPUT_PATH,
                       "Output folder (or full .pptx path): ", must_exist=False)

    qm, k = load_qmetrics(qm_path)
    d = report_date_from(qm_path, qm)
    print(f"Report date: {WEEKDAYS_DE[d.weekday()]}, {d:%d.%m.%Y}")

    k.update(load_tickets(tk_path, d))
    k["complaints"] = load_complaints(data_dir, d)
    k["ksl4"] = ask_percent(a.ksl4, f"KSL 4 Tel. Annahmequote for {d:%d.%m.%Y} (%): ")
    k["sc_volume"] = ask_int(a.sc_volume, f"SC Volumen for {d:%d.%m.%Y}: ")

    out_name = template.name
    for token in ("TT-MM-JJJJ", "TTMMJJJJ"):
        out_name = out_name.replace(token, d.strftime("%d-%m-%Y"))
    if out_name == template.name:
        out_name = f"Audi_EHD_Betriebsstatus_{d:%d-%m-%Y}_-_Capgemini.pptx"
    out_path = out_arg if out_arg.suffix.lower() == ".pptx" else out_arg / out_name
    out_path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(template)
    s1, s2, s3 = prs.slides[0], prs.slides[1], prs.slides[2]
    build_slide1(s1, d)
    build_slide2(s2, d, k)
    build_slide3(s3, d, k)
    if k["complaints"]:
        fill_complaints(shape(s3, "Table 40"), k["complaints"])

    src = (f"Quellen: {qm_path.name} (KSL, Anrufe Brutto), {tk_path.name} "
           f"(Anrufe Netto, Mail, Chat, SelfService); KSL 4 und SC Volumen manuell eingegeben. "
           f"Generiert am {datetime.now():%d.%m.%Y %H:%M}.")
    set_notes(s2, src)
    set_notes(s3, src)
    prs.save(out_path)

    print(f"""
  KSL 2 Tel. Erreichbarkeit : {k['handled_in_sla']}/{k['answer']} = {k['ksl2']:.2f} %  (Ziel {KSL2_TARGET:.0f} %)
  KSL 4 Tel. Annahmequote   : {k['ksl4']:.2f} % (entered)  (Ziel {KSL4_TARGET:.0f} %)
  Anrufe Brutto / Netto     : {k['answer']} / {k['netto']}
  Mail                      : {k['mail']}
  Chat                      : {k['chat']}
  SelfService (myServe)     : {k['selfservice']}
  SC Volumen                : {k['sc_volume']}
  Beschwerden               : {len(k['complaints'])}""" + "".join(
    f"\n    {t}  {o}  {g}  {st}" for t, o, g, st in k["complaints"]) + f"""
  Tickets opened {d:%d.%m.%Y}{' (listed Open Groups only)' if FILTER_BY_OPEN_GROUP else ''}, per sheet  Netto / Mail / Chat / SelfService:
""" + "\n".join(f"    {n:<20}: {c['netto']} / {c['mail']} / {c['chat']} / {c['selfservice']}"
                for n, c in k["per_sheet"].items()) + f"""

Saved: {out_path}""")


if __name__ == "__main__":
    main()
