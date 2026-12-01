"""
Late Login Report
=================

Compares the scheduled shift start of every L1 Agent (from the schedule workbook)
with the actual "Log In" time recorded in the Agent Status Summary export(s),
and writes an Excel report.

Output columns:
    Date | Agent Name | System Agent Name | Scheduled Start | Actual Login |
    Status | Late (Minutes)

"Actual Login" cells are highlighted red when the agent logged in after the
scheduled start time.

Usage:
    python late_login_report.py <schedule.xlsx> <status.csv> [more status.csv ...] [-o output.xlsx]

    e.g.
    python late_login_report.py "C:/Reports/Schedule Dec.xlsx" \
        "C:/Reports/2026-12-01 Agent Status Summary.csv" -o "C:/Reports/Late_Login_Report.xlsx"

If the paths are not given on the command line, the script asks for them.
Several status CSVs (one per day) can be passed; each one is matched against
the schedule column for its own "Interval Start" date.
"""

import argparse
import csv
import os
import re
from datetime import datetime, date, time
from difflib import SequenceMatcher

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROLE_FILTER = "L1 Agent"
TOKEN_SIMILARITY = 0.8  # how close two name parts must be to count as equal

# If the automatic name matching picks the wrong person (or nobody), map the
# schedule name to the exact "Agent Name" from the status CSV here.
NAME_OVERRIDES = {
    # "Schedule Name": "Agent Name In Status File",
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


def similar(a, b):
    return SequenceMatcher(None, a, b).ratio()


def token_match_score(sched_tokens, sys_tokens):
    """Every schedule token must match a different system token (order-free).
    Returns the average similarity, or None if not all tokens are matched."""
    available = list(sys_tokens)
    scores = []
    for t in sched_tokens:
        best, best_score = None, 0.0
        for s in available:
            sc = similar(t, s)
            if sc > best_score:
                best, best_score = s, sc
        if best is None or best_score < TOKEN_SIMILARITY:
            return None
        available.remove(best)
        scores.append(best_score)
    return sum(scores) / len(scores)


def resolve_names(schedule_names, system_names, skills=None):
    """Match schedule names to status-file names one-to-one.

    Passes run from strongest to weakest, and a system name that is already
    taken cannot be reused:
      1. manual override   2. exact (ignoring case/hyphens/'el ')
      3. fuzzy, order-independent name parts
      4. first name only (when it is unique on both sides, and the system agent
         has the main L1 skill - the skill most common among agents matched
         in passes 1-3)
    Returns {schedule_name: (system_name or None, match_note)}.
    """
    result, taken = {}, set()
    sys_tokens = {n: name_tokens(n) for n in system_names}

    def claim(sched, sys_name, note):
        result[sched] = (sys_name, note)
        taken.add(sys_name)

    # 1. Manual overrides
    for sched in schedule_names:
        if sched in NAME_OVERRIDES:
            claim(sched, NAME_OVERRIDES[sched], "Manual override")

    # 2. Exact (normalised)
    by_norm = {" ".join(t): n for n, t in sys_tokens.items()}
    for sched in schedule_names:
        if sched in result:
            continue
        sys_name = by_norm.get(" ".join(name_tokens(sched)))
        if sys_name and sys_name not in taken:
            claim(sched, sys_name, "Exact")

    # 3. Fuzzy - best-scoring pairs claimed first
    pairs = []
    for sched in schedule_names:
        if sched in result:
            continue
        toks = name_tokens(sched)
        for n, st in sys_tokens.items():
            if n in taken:
                continue
            score = token_match_score(toks, st)
            if score is not None:
                pairs.append((-score, len(st) - len(toks), sched, n))
    for _, _, sched, n in sorted(pairs):
        if sched not in result and n not in taken:
            claim(sched, n, "Fuzzy - please verify")

    # 4. First name only, when unique among the still-unmatched names
    skills = skills or {}
    skill_count = {}
    for n in taken:
        for sk in skills.get(n, []):
            skill_count[sk] = skill_count.get(sk, 0) + 1
    main_skill = max(skill_count, key=skill_count.get) if skill_count else None

    pending = [s for s in schedule_names if s not in result]
    free = [n for n in system_names if n not in taken
            and (main_skill is None or main_skill in skills.get(n, []))]
    for sched in pending:
        first = name_tokens(sched)[:1]
        if not first:
            continue
        same_sched = [s for s in pending if name_tokens(s)[:1] == first]
        same_sys = [n for n in free if sys_tokens[n][:1] == first]
        if len(same_sched) == 1 and len(same_sys) == 1:
            claim(sched, same_sys[0], "First name only - please verify")

    for sched in schedule_names:
        result.setdefault(sched, (None, "Not found in status file"))
    return result


# --------------------------------------------------------------------------- #
# Reading inputs
# --------------------------------------------------------------------------- #
def parse_header_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%A, %B %d, %Y", "%B %d, %Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                pass
    return None


def read_schedule(path):
    """Returns list of dicts: {name, role, shifts: {date: '07:00-16:00'}} for L1 Agents."""
    wb = load_workbook(path, data_only=True)
    agents = []
    for ws in wb.worksheets:
        header_row, date_cols = None, {}
        for row in ws.iter_rows():
            if str(row[0].value or "").strip().lower() == "name":
                header_row = row[0].row
                for cell in row[2:]:
                    d = parse_header_date(cell.value)
                    if d:
                        date_cols[cell.column] = d
                break
        if header_row is None:
            continue

        for row in ws.iter_rows(min_row=header_row + 1):
            name = row[0].value
            role = str(row[1].value or "").strip()
            if not name or role.lower() != ROLE_FILTER.lower():
                continue
            shifts = {d: row[col - 1].value for col, d in date_cols.items()}
            agents.append({"name": str(name).strip(), "shifts": shifts})
    return agents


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
    """Returns (interval_date, {agent_name: login_datetime_or_None},
    {agent_name: [skills]})."""
    logins, skills, interval_date = {}, {}, None
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if interval_date is None:
                start = parse_status_datetime(row.get("Interval Start"))
                interval_date = start.date() if start else None
            name = (row.get("Agent Name") or "").strip()
            if name:
                logins[name] = parse_status_datetime(row.get("Log In"))
                skills[name] = [x.strip() for x in (row.get("Skills") or "").split(";") if x.strip()]
    return interval_date, logins, skills


# --------------------------------------------------------------------------- #
# Report
# --------------------------------------------------------------------------- #
def build_rows(schedule, status_files):
    rows = []
    for path in status_files:
        report_date, logins, skills = read_status(path)
        matches = resolve_names([a["name"] for a in schedule], list(logins), skills)

        for agent in schedule:
            shift_value = agent["shifts"].get(report_date)
            start = parse_shift_start(shift_value)
            sys_name, note = matches[agent["name"]]
            login_dt = logins.get(sys_name) if sys_name else None

            late_minutes = None
            if start is None:
                status = str(shift_value).strip() if shift_value else "Not Scheduled"
            elif sys_name is None:
                status = "Agent Not Found"
            elif login_dt is None:
                status = "No Login"
            else:
                scheduled_dt = datetime.combine(report_date, start)
                diff = (login_dt - scheduled_dt).total_seconds() / 60
                if diff > 0:
                    status, late_minutes = "Late", int(round(diff))
                else:
                    status, late_minutes = "On Time", 0

            rows.append({
                "date": report_date,
                "name": agent["name"],
                "sys_name": sys_name or "",
                "note": note,
                "start": start,
                "login": login_dt.time() if login_dt else None,
                "status": status,
                "late": late_minutes,
            })
    return rows


def write_report(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Login vs Schedule"

    headers = ["Date", "Agent Name", "System Agent Name", "Name Match",
               "Scheduled Start", "Actual Login", "Logged In Late?", "Late (Minutes)"]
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

    for r in rows:
        is_late = r["status"] == "Late"
        ws.append([
            r["date"], r["name"], r["sys_name"], r["note"], r["start"], r["login"],
            "Yes" if is_late else ("No" if r["status"] == "On Time" else r["status"]),
            r["late"],
        ])
        i = ws.max_row
        ws.cell(i, 1).number_format = "dd-mmm-yyyy"
        ws.cell(i, 5).number_format = "hh:mm"
        ws.cell(i, 6).number_format = "hh:mm"
        for col in range(1, len(headers) + 1):
            ws.cell(i, col).border = border
            if col not in (2, 3, 4):
                ws.cell(i, col).alignment = Alignment(horizontal="center")
        if is_late:
            ws.cell(i, 6).fill = red_fill
            ws.cell(i, 6).font = red_font

    widths = [14, 26, 32, 30, 16, 14, 16, 15]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(output_path)


def ask_path(prompt):
    """Ask for a file path until an existing file is given."""
    while True:
        path = input(prompt).strip().strip('"').strip("'")
        if os.path.isfile(path):
            return path
        print(f"  File not found: {path}")


def main():
    p = argparse.ArgumentParser(
        description="L1 Agent scheduled start vs actual login report")
    p.add_argument("schedule_path", nargs="?",
                   help="path to the schedule workbook (e.g. 'Schedule Dec.xlsx')")
    p.add_argument("status_paths", nargs="*",
                   help="path(s) to Agent Status Summary CSV file(s)")
    p.add_argument("-o", "--output", default="Late_Login_Report.xlsx",
                   help="path of the Excel report to create")
    args = p.parse_args()

    # Prompt for any path not given on the command line
    schedule_path = args.schedule_path or ask_path("Path to schedule Excel file: ")
    status_paths = args.status_paths or [ask_path("Path to Agent Status Summary CSV file: ")]

    for path in [schedule_path, *status_paths]:
        if not os.path.isfile(path):
            p.error(f"file not found: {path}")

    schedule = read_schedule(schedule_path)
    rows = build_rows(schedule, status_paths)
    write_report(rows, args.output)

    late = sum(r["status"] == "Late" for r in rows)
    on_time = sum(r["status"] == "On Time" for r in rows)
    print(f"L1 Agents: {len(schedule)} | rows: {len(rows)} | late: {late} | on time: {on_time}")
    print(f"Report saved to {os.path.abspath(args.output)}")
    for r in rows:
        if r["note"] not in ("Exact", "Manual override"):
            print(f"  [{r['note']}] {r['name']} -> {r['sys_name'] or '-'}")


if __name__ == "__main__":
    main()
