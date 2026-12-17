"""
Late Login Report
=================

Compares the scheduled shift start of every L1 Agent (from the schedule workbook)
with the actual "Log In" time recorded in the Agent Status Summary export,
and writes an Excel report.

Input files:
    - Schedule workbook        (Name | Role | one column per date)
    - Agent Status Summary CSV (Interval Start, Agent Name, Log In, ...)
    - Names Verification file  (Agent Name | System Agent Name) - maps schedule
      names to the name used in the system when the two are spelled differently.

Output columns:
    Date | Agent Name | TL | Scheduled Start | Actual Login | Logged In Late? |
    Late (Minutes)

The Agent Name is the schedule name; it is matched to the system name in the
background using the Names Verification file.

"Actual Login" cells are highlighted red when the agent logged in after the
scheduled start time. Rows whose Scheduled Start is a leave / absence code
(Sick, Paternity, Maternity, SH, Annual) are highlighted in full, one colour per
code (see LEAVE_COLOURS). Rows are sorted by Late (Minutes), highest first.
A "Summary" sheet holds pivot-style tables (overview, by scheduled start,
by minutes late) built with Excel formulas.
When the system has no matching agent or no login time,
those cells are left blank.

Usage:
    1. Set DATA_DIR below to the folder holding the Agent Status Summary CSV
       (it must be the only .csv file there), and set SCHEDULE_PATH,
       NAMES_PATH and OUTPUT_PATH below.
    The date from the status file is added to the OUTPUT_PATH file name, e.g.
    LoginStatus.xlsx -> "LoginStatus-17 Dec 26.xlsx".
    2. Run:  python late_login_report.py
"""

import csv
import os
import re
from datetime import datetime, date, time

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# File paths - edit these
# --------------------------------------------------------------------------- #
# By default the files are expected in the same folder as this script.
# To use another location, replace with a full path, e.g.
#   SCHEDULE_PATH = r"C:\Users\me\Reports\Schedule Dec.xlsx"


SCHEDULE_PATH = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\LateAgents\Data\Schedule Dec.xlsx"
NAMES_PATH = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\LateAgents\Data\Names-Verification.xlsx"
OUTPUT_PATH = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\LateAgents\LoginStatus.xlsx"

# >>> SET THIS: full path of the folder holding the Agent Status Summary export.
# The CSV's name can change from day to day - the script uses whichever .csv file
# is in this folder (there must be exactly one). Keep the r before the quotes, e.g.
#   DATA_DIR = r"C:\Users\me\Reports\data"
DATA_DIR = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\LateAgents\Data"

ROLE_FILTER = "L1 Agent"

# Whole-row highlight colours for leave / absence codes in Scheduled Start
# (matched ignoring capitals and spaces). Add more codes here if needed.
LEAVE_COLOURS = {
    "Sick":      "F8CBAD",   # orange
    "Paternity": "FFE699",   # yellow
    "Maternity": "E2C6F2",   # purple
    "SH":        "BDD7EE",   # blue
    "Annual":    "C6EFCE",   # green
}


# --------------------------------------------------------------------------- #
# Name matching (the two systems spell names differently)
# --------------------------------------------------------------------------- #
def name_tokens(name):
    """'Nouran El-Sayed' -> ['nouran', 'elsayed'];  'Nouran el Sayed' -> same."""
    parts = [p for p in re.split(r"[\s\-]+", str(name).lower().strip()) if p]
    tokens, i = [], 0
    while i < len(parts):
        if parts[i] in ("el", "al") and i + 1 < len(parts):
            tokens.append(parts[i] + parts[i + 1])
            i += 2
        else:
            tokens.append(parts[i])
            i += 1
    return tokens


def norm_name(name):
    """Normalised key used to compare names."""
    return " ".join(name_tokens(name))


def resolve_names(schedule_names, system_names, verified):
    """Map each schedule name to its system name.

    1. Names Verification file (schedule name -> system name)
    2. Otherwise the same name in the system (ignoring case, hyphens, 'el ')
    Returns {schedule_name: system_name or None}.
    """
    sys_by_norm = {norm_name(n): n for n in system_names}
    result = {}
    for sched in schedule_names:
        target = verified.get(norm_name(sched), sched)
        result[sched] = sys_by_norm.get(norm_name(target))
    return result


# --------------------------------------------------------------------------- #
# Reading inputs
# --------------------------------------------------------------------------- #
HEADER_DATE_FORMATS = (
    "%d %B %Y",     # 07 December 2026 / 8 December 2026
    "%B %d %Y",     # December 1 2026  (from "Tuesday, December 1, 2026")
    "%d %b %Y",     # 07 Dec 2026
    "%b %d %Y",     # Dec 1 2026
    "%d-%b-%Y",     # 07-Dec-2026
    "%d-%B-%Y",     # 07-December-2026
    "%Y-%m-%d",     # 2026-12-07
    "%d/%m/%Y",     # 07/12/2026
    "%m/%d/%Y",     # 12/07/2026
    "%d/%m/%y",
    "%m/%d/%y",
)
WEEKDAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday",
            "mon", "tue", "tues", "wed", "thu", "thur", "thurs", "fri", "sat", "sun")


def parse_header_date(value):
    """Read a schedule column header as a date. Accepts real Excel dates and
    text such as 'Tuesday, December 1, 2026', '07 December 2026', '2026-12-07'."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not isinstance(value, str):
        return None
    text = re.sub(r"[,\.]", " ", value).strip()
    words = text.split()
    if words and words[0].lower() in WEEKDAYS:      # drop a leading weekday name
        words = words[1:]
    text = re.sub(r"(\d+)(st|nd|rd|th)\b", r"\1", " ".join(words), flags=re.I)  # 1st -> 1
    for fmt in HEADER_DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def read_schedule(path):
    """Returns list of dicts {name, tl, shifts: {date: '07:00-16:00'}} for L1 Agents."""
    wb = load_workbook(path, data_only=True)
    agents = []
    for ws in wb.worksheets:
        header_row, date_cols, tl_col = None, {}, None
        for row in ws.iter_rows():
            if str(row[0].value or "").strip().lower() == "name":
                header_row = row[0].row
                for cell in row[2:]:
                    d = parse_header_date(cell.value)
                    if d:
                        date_cols[cell.column] = d
                    elif str(cell.value or "").strip().lower() in ("tl", "team leader"):
                        tl_col = cell.column
                break
        if header_row is None:
            continue

        for row in ws.iter_rows(min_row=header_row + 1):
            name = row[0].value
            role = str(row[1].value or "").strip()
            if not name or role.lower() != ROLE_FILTER.lower():
                continue
            shifts = {d: row[col - 1].value for col, d in date_cols.items()}
            tl = row[tl_col - 1].value if tl_col else None
            agents.append({"name": str(name).strip(), "shifts": shifts,
                           "tl": str(tl).strip() if tl else None})
    return agents


def read_names_verification(path):
    """Returns {normalised schedule name: system name} from the verification file."""
    wb = load_workbook(path, data_only=True)
    mapping = {}
    for ws in wb.worksheets:
        name_col = sys_col = None
        for row in ws.iter_rows():
            if name_col is None:
                headers = {str(c.value or "").strip().lower(): c.column for c in row}
                if "agent name" in headers and "system agent name" in headers:
                    name_col = headers["agent name"]
                    sys_col = headers["system agent name"]
                continue
            sched = row[name_col - 1].value
            system = row[sys_col - 1].value
            if sched and system:
                mapping[norm_name(sched)] = str(system).strip()
    return mapping


def parse_shift_start(value):
    """'07:00-16:00' -> time(7, 0). Returns None for 'Off', 'Annual', blanks, etc."""
    if value is None:
        return None
    if isinstance(value, time):
        return value
    if isinstance(value, datetime):
        return value.time()
    m = re.match(r"\s*(\d{1,2}):(\d{2})", str(value))
    if not m:
        return None
    return time(int(m.group(1)), int(m.group(2)))


def parse_status_datetime(value):
    value = (value or "").strip()
    if not value:
        return None
    for fmt in ("%m/%d/%y %I:%M %p", "%m/%d/%Y %I:%M %p", "%m/%d/%y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    return None


def read_status(path):
    """Returns (interval_date, {agent_name: login_datetime_or_None})."""
    logins, interval_date = {}, None
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if interval_date is None:
                start = parse_status_datetime(row.get("Interval Start"))
                interval_date = start.date() if start else None
            name = (row.get("Agent Name") or "").strip()
            if name:
                logins[name] = parse_status_datetime(row.get("Log In"))
    return interval_date, logins


# --------------------------------------------------------------------------- #
# Report
# --------------------------------------------------------------------------- #
def build_rows(schedule, status_path, verified):
    report_date, logins = read_status(status_path)
    if report_date is None:
        raise SystemExit(f"Could not read the 'Interval Start' date in {status_path}")
    schedule_dates = sorted({d for agent in schedule for d in agent["shifts"]})
    if report_date not in schedule_dates:
        found = ", ".join(d.strftime("%d %b %Y") for d in schedule_dates) or "none"
        raise SystemExit(
            f"The status file is for {report_date:%d %b %Y}, but that date is not in the "
            f"schedule.\nDates found in the schedule: {found}\n"
            "Check that SCHEDULE_PATH points to the right week's schedule.")
    matches = resolve_names([a["name"] for a in schedule], list(logins), verified)

    rows = []
    for agent in schedule:
        shift_value = agent["shifts"].get(report_date)
        start = parse_shift_start(shift_value)
        sys_name = matches[agent["name"]]
        login_dt = logins.get(sys_name) if sys_name else None

        late_flag, late_minutes = None, None
        if start is not None and login_dt is not None:
            diff = (login_dt - datetime.combine(report_date, start)).total_seconds() / 60
            if diff > 0:
                late_flag, late_minutes = "Yes", int(round(diff))
            else:
                late_flag, late_minutes = "No", 0

        rows.append({
            "date": report_date,
            "name": agent["name"],
            "tl": agent["tl"],
            "sys_name": sys_name,
            # show 'Annual', 'Sick', etc. as-is when there is no shift time
            "start": start if start is not None else (shift_value or None),
            "login": login_dt.time() if login_dt else None,
            "late_flag": late_flag,
            "late": late_minutes,
        })
    return rows


def write_summary(wb, data_ws, rows):
    """Add a 'Summary' sheet with pivot-style tables.

    Every number is an Excel formula (COUNTIFS / SUMIFS ...) that points at the
    main sheet, so the tables recalculate if the data there is edited.
    """
    ws = wb.create_sheet("Summary")
    last = len(rows) + 1
    sheet = f"'{data_ws.title}'"
    rng = lambda col: f"{sheet}!${col}$2:${col}${last}"
    DATE, NAME, TL, START, LOGIN, FLAG, MINS = (rng(c) for c in "ABCDEFG")

    title_font = Font(bold=True, size=14, color="1F4E78")
    section_font = Font(bold=True, size=12, color="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    total_fill = PatternFill("solid", fgColor="D9E1F2")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def header(row, labels, start_col=1):
        for i, label in enumerate(labels):
            c = ws.cell(row, start_col + i, label)
            c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border

    def body(row, values, fmts=None, bold=False, fill=None):
        for i, v in enumerate(values):
            c = ws.cell(row, 1 + i, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if i == 0 else "center")
            if fmts and fmts[i]:
                c.number_format = fmts[i]
            if bold:
                c.font = Font(bold=True)
            if fill:
                c.fill = fill

    report_date = rows[0]["date"] if rows else None
    ws["A1"] = "Late Login Summary - L1 Agents"
    ws["A1"].font = title_font
    ws["A2"] = report_date
    ws["A2"].number_format = "dddd, dd mmmm yyyy"

    # ---- 1. Overview ----------------------------------------------------- #
    r = 4
    ws.cell(r, 1, "Overview").font = section_font
    r += 1
    header(r, ["Measure", "Value"])
    overview = [
        ("Scheduled L1 Agents", f"=COUNTA({NAME})", "0"),
        ("Logged In", f'=COUNTIF({FLAG},"Yes")+COUNTIF({FLAG},"No")', "0"),
        ("Late", f'=COUNTIF({FLAG},"Yes")', "0"),
        ("On Time", f'=COUNTIF({FLAG},"No")', "0"),
        ("No Login / Not in System", f'=COUNTIF({FLAG},"")', "0"),
        ("Late % (of logged in)", "=IFERROR(B8/B7,0)", "0.0%"),
        ("On Time % (of logged in)", "=IFERROR(B9/B7,0)", "0.0%"),
        ("Total Late Minutes", f"=SUM({MINS})", "0"),
        ("Average Late Minutes (late agents)", f'=IFERROR(AVERAGEIF({FLAG},"Yes",{MINS}),0)', "0.0"),
        ("Maximum Late Minutes", f"=MAX({MINS})", "0"),
    ]
    for label, formula, fmt in overview:
        r += 1
        body(r, [label, formula], [None, fmt])

    # ---- 2. By scheduled start ------------------------------------------- #
    r += 3
    ws.cell(r, 1, "By Scheduled Start").font = section_font
    r += 1
    header(r, ["Scheduled Start", "Agents", "Late", "On Time", "No Login / Not in System",
               "Late %", "Total Late Min", "Avg Late Min"])
    first = r + 1
    starts = {x["start"] for x in rows if x["start"] is not None}
    ordered = sorted((v for v in starts if isinstance(v, time))) + \
        sorted((v for v in starts if not isinstance(v, time)), key=str)
    for start in ordered:
        r += 1
        k = f"$A{r}"
        body(r, [
            start,
            f"=COUNTIF({START},{k})",
            f'=COUNTIFS({START},{k},{FLAG},"Yes")',
            f'=COUNTIFS({START},{k},{FLAG},"No")',
            f'=COUNTIFS({START},{k},{FLAG},"")',
            f"=IFERROR(C{r}/(C{r}+D{r}),0)",
            f"=SUMIFS({MINS},{START},{k})",
            f'=IFERROR(AVERAGEIFS({MINS},{START},{k},{FLAG},"Yes"),0)',
        ], ["hh:mm", "0", "0", "0", "0", "0.0%", "0", "0.0"])
    lastr = r
    r += 1
    body(r, ["Grand Total"] + [f"=SUM({c}{first}:{c}{lastr})" for c in "BCDE"]
         + [f"=IFERROR(C{r}/(C{r}+D{r}),0)", f"=SUM(G{first}:G{lastr})",
            f'=IFERROR(AVERAGEIF({FLAG},"Yes",{MINS}),0)'],
         [None, "0", "0", "0", "0", "0.0%", "0", "0.0"], bold=True, fill=total_fill)

    # ---- 3. Lateness bands ------------------------------------------------ #
    r += 3
    ws.cell(r, 1, "Late Agents by Minutes Late").font = section_font
    r += 1
    header(r, ["Minutes Late", "Agents", "% of Late Agents", "Total Late Min"])
    bands = [("1 - 5 min", 1, 5), ("6 - 15 min", 6, 15), ("16 - 30 min", 16, 30),
             ("31 - 60 min", 31, 60), ("Over 60 min", 61, None)]
    first = r + 1
    for label, lo, hi in bands:
        r += 1
        crit = f'{MINS},">={lo}"' + (f',{MINS},"<={hi}"' if hi else "")
        body(r, [label, f"=COUNTIFS({crit})", f"=IFERROR(B{r}/SUM(B${first}:B${first + len(bands) - 1}),0)",
                 f"=SUMIFS({MINS},{crit})"], [None, "0", "0.0%", "0"])
    lastr = r
    r += 1
    body(r, ["Grand Total", f"=SUM(B{first}:B{lastr})", f"=SUM(C{first}:C{lastr})",
             f"=SUM(D{first}:D{lastr})"], [None, "0", "0.0%", "0"], bold=True, fill=total_fill)

    for col, w in zip("ABCDEFGH", [36, 10, 10, 10, 24, 10, 15, 13]):
        ws.column_dimensions[col].width = w


def write_report(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Login vs Schedule"

    headers = ["Date", "Agent Name", "TL", "Scheduled Start",
               "Actual Login", "Logged In Late?", "Late (Minutes)"]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    red_font = Font(color="9C0006", bold=True)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    leave_fills = {code.replace(" ", "").lower(): PatternFill("solid", fgColor=colour)
                   for code, colour in LEAVE_COLOURS.items()}

    for r in rows:
        # Matching to the system name happens in the background (see
        # resolve_names); only the schedule name is shown in the report.
        ws.append([r["date"], r["name"], r["tl"], r["start"],
                   r["login"], r["late_flag"], r["late"]])
        i = ws.max_row
        ws.cell(i, 1).number_format = "dd-mmm-yyyy"
        ws.cell(i, 4).number_format = "hh:mm"
        ws.cell(i, 5).number_format = "hh:mm"
        for col in range(1, len(headers) + 1):
            ws.cell(i, col).border = border
            if col != 2:
                ws.cell(i, col).alignment = Alignment(horizontal="center")

        # Leave / absence code -> colour the whole row
        if isinstance(r["start"], str):
            fill = leave_fills.get(r["start"].replace(" ", "").lower())
            if fill:
                for col in range(1, len(headers) + 1):
                    ws.cell(i, col).fill = fill

        if r["late_flag"] == "Yes":
            ws.cell(i, 5).fill = red_fill
            ws.cell(i, 5).font = red_font

    widths = [14, 28, 12, 16, 14, 16, 15]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Colour legend to the right of the table
    lc = len(headers) + 2
    ws.cell(1, lc, "Legend").font = Font(bold=True)
    ws.column_dimensions[get_column_letter(lc)].width = 16
    legend = [("Late login", red_fill)] + \
        [(code, PatternFill("solid", fgColor=colour)) for code, colour in LEAVE_COLOURS.items()]
    for n, (label, fill) in enumerate(legend, start=2):
        c = ws.cell(n, lc, label)
        c.fill, c.border = fill, border

    write_summary(wb, ws, rows)
    wb.save(output_path)


def find_status_csv(folder):
    """Return the path of the single .csv file in `folder`."""
    folder = folder.strip().strip('"').strip("'")
    if not folder:
        raise SystemExit("DATA_DIR is not set.\n"
                         "Open the script and set DATA_DIR at the top to the full path of "
                         "the folder holding the Agent Status Summary CSV.")
    if not os.path.isdir(folder):
        raise SystemExit(f"Data folder not found: {folder}\n"
                         "Check DATA_DIR at the top of the script.")
    csvs = sorted(f for f in os.listdir(folder)
                  if f.lower().endswith(".csv") and os.path.isfile(os.path.join(folder, f)))
    if not csvs:
        raise SystemExit(f"No .csv file found in {folder}\n"
                         "Put the Agent Status Summary CSV in this folder.")
    if len(csvs) > 1:
        raise SystemExit(f"Expected one .csv file in {folder} but found {len(csvs)}:\n  "
                         + "\n  ".join(csvs)
                         + "\nLeave only the Agent Status Summary CSV in this folder.")
    return os.path.join(folder, csvs[0])


def dated_output_path(path, report_date):
    """'...\\LoginStatus.xlsx' -> '...\\LoginStatus-17 Dec 26.xlsx'."""
    folder, filename = os.path.split(path)
    stem, ext = os.path.splitext(filename)
    if folder and not os.path.isdir(folder):
        raise SystemExit(f"Output folder not found: {folder}\n"
                         "Check OUTPUT_PATH at the top of the script.")
    return os.path.join(folder, f"{stem}-{report_date:%d %b %y}{ext or '.xlsx'}")


def main():
    for path in (SCHEDULE_PATH, NAMES_PATH):
        if not os.path.isfile(path):
            raise SystemExit(f"File not found: {path}\n"
                             "Check the paths at the top of the script.")
    status_path = find_status_csv(DATA_DIR)
    print(f"Agent Status Summary: {status_path}")

    schedule = read_schedule(SCHEDULE_PATH)
    verified = read_names_verification(NAMES_PATH)
    rows = build_rows(schedule, status_path, verified)
    # Sort by Late (Minutes), highest first; rows with no value go to the bottom
    rows.sort(key=lambda r: (r["late"] is None, -(r["late"] or 0)))
    output_path = dated_output_path(OUTPUT_PATH, rows[0]["date"])
    try:
        write_report(rows, output_path)
    except PermissionError:
        raise SystemExit(f"Could not save {output_path}\n"
                         "The file is probably open in Excel - close it and run again.")

    late = sum(r["late_flag"] == "Yes" for r in rows)
    on_time = sum(r["late_flag"] == "No" for r in rows)
    print(f"L1 Agents: {len(rows)} | late: {late} | on time: {on_time} | "
          f"blank (not in system / no login): {len(rows) - late - on_time}")
    print(f"Report saved to {output_path}")

    missing = [r["name"] for r in rows if not r["sys_name"]]
    if missing:
        print("Not found in the system (add to the Names Verification file if spelled differently):")
        for n in missing:
            print(f"  - {n}")


if __name__ == "__main__":
    main()