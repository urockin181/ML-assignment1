#!/usr/bin/env python3
"""
Daily extract: clean the AUDI/VW hiring workbook and keep only rows for the
Service Desk Analyst - German role family, tier A4 only:

    A4  "Associate Service Desk Analyst - German"  (entry tier -- KEPT)
    A5  "Service Desk Analyst - German"             (senior tier -- EXCLUDED)

The A5 "Senior" tier is recognized (so it gets a clean "excluded" log line)
but dropped everywhere it appears, per TARGET_TIERS at the top of this file.
Flip that back to {"A4", "A5"} to include the senior tier again.

Each sheet in the source workbook names this role family differently, so the
script keeps one alias table (ROLE_ALIASES_BY_SHEET below) mapping every
known spelling, on every sheet, to its tier -- and rewrites matched cells to
a clean, canonical spelling for that sheet along the way.

What it does
------------
- Deletes every sheet NOT listed in SHEETS_TO_KEEP outright (edit that list
  to change what survives). The sheets that do stay keep their original
  order and column layout otherwise.
- Drops every row, in every role-bearing sheet, that isn't part of this role
  family at all (a genuinely different role).
- Rows that ARE this role family but the wrong tier (A5, out of scope -- see
  TARGET_TIERS) are NOT dropped on Candidate Tracker or Offering Sheet:
  they're moved to a companion sheet instead -- "Candidate Tracker - Other"
  and "Offering Sheet - Other Grades" -- with the exact same columns
  and the same cleanup applied (dates, Offer Status cross-reference, etc.).
  On every other role-bearing sheet (SD Analyst Overview) out-of-scope rows
  are still dropped outright, same as before this existed.
- Trims whitespace / non-breaking spaces everywhere, fixes header typos,
  normalizes status values and dates, exactly as the earlier full-workbook
  cleaner did.
- Fixes a specific, verified inconsistency: in Offering Sheet, "Skills" is
  sometimes copy-pasted from the wrong tier (e.g. Grade A5 with the A4
  "Associate..." label). Grade is the reliable field there, so it's also
  what decides A4-vs-A5 for that sheet's tier filter, not the Skills text --
  otherwise a mislabeled A5 row would slip through as "A4" by its text alone.
- Drops any Offering Sheet row that isn't a real record -- completely
  blank, or missing Candidate Full Name even if other columns have
  leftover values -- see drop_blank_offering_rows. Runs before the role
  filter, so this kind of junk never ends up relocated to the Other Grades
  companion sheet as if it were a real record.
- Drops any Candidate Tracker row whose Project isn't in TARGET_PROJECTS
  (currently "AUDI" and "VW") -- see drop_non_target_project_rows. Runs before
  the role filter too, so an off-project row never ends up kept on the
  main sheet or relocated to Candidate Tracker - Other either; it's gone
  from the output entirely, independent of its role or tier.
- Fills Candidate Tracker's "Offered" column (never set by recruiters) from
  Offering Sheet's "Offer Status", matched by candidate name -- see
  populate_offered_from_offering_sheet. Most rows legitimately stay blank:
  only candidates who've actually reached an offer appear in Offering Sheet
  at all, and some Offering Sheet candidates won't be in Candidate Tracker
  either (they're no longer "active pipeline" once they have an offer).
- Adds a standalone "Sourced" sheet, a copy of SD Analyst Overview's
  Sourced/Screened summary block (SOURCED_RANGE) -- see build_sourced_sheet.
  SD Analyst Overview itself is then stripped down to ONLY its main table --
  that summary block and both charts reading from it are removed from it
  (see strip_sheet_to_table_only) now that the numbers live on their own
  sheet instead.
- Anything it can't confidently resolve is left alone and reported in the
  log -- including a loud warning for any role-like text that doesn't match
  a known alias, so a new typo or naming drift doesn't silently vanish.
- Prints a summary of everything it did to the console (no log file is
  written), since the output workbook itself must stay identical in shape
  to the input.

Usage
-----
    python extract_sd_analyst_german.py
        Cleans INPUT_PATH and writes to OUTPUT_PATH, both edited into this
        file below (look for '>>> EDIT THIS <<<'). Nothing to type each day.

    python extract_sd_analyst_german.py INPUT.xlsx OUTPUT.xlsx
        Overrides both paths for this one run, without touching the file --
        handy for testing against a different export.

The input file is never modified -- only OUTPUT_PATH is written.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Border, Alignment

# --------------------------------------------------------------------------
# >>> EDIT THIS <<<
# Full path to the raw daily export. Point this at wherever that file lands
# each day (e.g. a synced OneDrive/Downloads folder) and just re-run the
# script -- no command-line arguments needed.
#
# Windows example:  r"C:\Users\yourname\Documents\AUDI_VW_Final_Funnel.xlsx"
# Mac/Linux example: "/Users/yourname/Documents/AUDI_VW_Final_Funnel.xlsx"
# --------------------------------------------------------------------------
INPUT_PATH = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\AUDI_VW_Final_Funnel_DB\Data\AUDI_VW_Final_Funnel_V2.xlsx"

# Full path for the cleaned file. This is NOT optional to think about --
# pick exactly where you want it (e.g. the folder Power BI reads from).
# Windows example: r"C:\Users\yourname\Documents\SD_Analyst_German_clean.xlsx"
OUTPUT_PATH = r"C:\Users\aalzorka\OneDrive - Capgemini\Desktop\VW Project\AUDI_VW_Final_Funnel_DB\Data\AUDI_VW_Final_Funnel_V2_Clean.xlsx"


# Only these sheets survive into the output; every other sheet in the source
# workbook is deleted outright (not just left unfiltered). Edit this list
# directly if a different set is needed -- it's the one place that decides
# what ends up in the file.
SHEETS_TO_KEEP = [
    "Candidate Tracker",
    "Offering Sheet",
    "SD Analyst Overview",
]

# A standalone "Sourced" sheet is added to the output, holding a copy of
# this cell range from the given source sheet (SD Analyst Overview's small
# Sourced/Screened summary block). SOURCED_FROM_SHEET is then stripped down
# to just its main table -- this range and the charts reading from it are
# removed from it afterward, since the numbers now live on their own sheet.
SOURCED_SHEET = "Sourced"
SOURCED_FROM_SHEET = "SD Analyst Overview"
SOURCED_RANGE = "C34:D35"

# --------------------------------------------------------------------------
# Role family alias table.
#
# Key: normalized text (see normalize_role_text) as it's been seen spelled,
# on any sheet, ever. Value: (tier, canonical spelling for THIS sheet).
# Add a new row here the day a new spelling shows up -- the log will tell
# you when one doesn't match anything below.
# --------------------------------------------------------------------------

CANDIDATE_SHEET = "Candidate Tracker"

# Which tiers of the role family to actually keep. Both tiers are still
# recognized below (so a real A5 row gets a clean, informative "excluded"
# log line instead of the scarier "unrecognized role" warning) -- this is
# the one knob that controls what ends up in the output. Put "A5" back in
# this set to include the senior tier again.
TARGET_TIERS = {"A4"}

# Candidate Tracker is scoped to these projects only -- a row for any
# other project (or blank) doesn't belong in the output at all, so it's
# dropped outright before role/tier filtering even sees it. See
# drop_non_target_project_rows.
TARGET_PROJECTS = {"AUDI", "VW"}

ROLE_ALIASES_BY_SHEET = {
    "Candidate Tracker": {
        "column": "Role Applied",
        # Rows for this role family that are out of TARGET_TIERS scope (e.g.
        # A5 while TARGET_TIERS = {"A4"}) aren't dropped -- they're moved to
        # this companion sheet instead, with the exact same columns. See
        # filter_role_rows / build_other_grades_sheet.
        "other_grades_sheet": "Candidate Tracker - Other",  # Excel sheet names cap at 31 chars
        "aliases": {
            "sd analyst german": ("A4", "SD Analyst German"),
            "snr sd analyst german": ("A5", "Snr SD Analyst German"),
        },
    },
    "Offering Sheet": {
        "column": "Skills",
        # Grade is the field recruiters fill in deliberately here (Skills is
        # often stale copy-paste -- see fix_offering_sheet_skills), so for
        # this sheet only, an explicit Grade column wins the tier decision.
        "grade_overrides_tier": True,
        "other_grades_sheet": "Offering Sheet - Other Grades",
        "aliases": {
            "associate service desk analyst - german": ("A4", "Associate Service Desk Analyst - German"),
            "service desk analyst - german": ("A5", "Service Desk Analyst - German"),
        },
    },
    # Already scoped entirely to this role family in practice, but still
    # worth running through the same tier filter/typo-fix for consistency.
    "SD Analyst Overview": {
        "column": "Role",
        "aliases": {
            "sd analayst": ("A4", "SD Analyst"),
            "sd analyst": ("A4", "SD Analyst"),
            "snr sd analyst": ("A5", "Snr SD Analyst"),
        },
    },
}

# A soft signal that a dropped value MIGHT be a misspelled member of this
# family rather than a genuinely different role -- triggers a loud log line
# instead of a silent drop.
SOFT_SIGNAL_WORDS = ("service desk", "sd analy", "sd agent")

# Offering Sheet: which Skills text a kept row should have, purely as a
# function of Grade (Grade is the field recruiters fill in deliberately;
# Skills is often stale copy-paste -- see the log for confirmed cases).
GRADE_TO_SKILLS = {
    "A4": "Associate Service Desk Analyst - German",
    "A5": "Service Desk Analyst - German",
}

STATUS_COLUMNS = {"HR Screening", "Technical", "Ops", "Accepted", "Offer Status"}
STATUS_SYNONYMS = {
    "done": "Done", "pass": "Passed", "passed": "Passed", "fail": "Failed", "failed": "Failed",
    "ncns": "NCNS", "no show": "NCNS", "reschedule": "Rescheduled", "rescheduled": "Rescheduled",
    "cancel": "Cancelled", "canceled": "Cancelled", "cancelled": "Cancelled",
    "accept": "Accepted", "accepted": "Accepted", "reject": "Rejected", "rejected": "Rejected",
    "pending": "Pending", "in progress": "In Progress", "not started": "Not Started",
    "joined": "Joined", "internal": "Internal",
}
PROJECT_SYNONYMS = {"audi": "AUDI", "vw": "VW", "volkswagen": "VW"}
NON_HIRE_STATUSES = {"Rejected", "Cancelled", "NCNS", "Failed"}
NAME_LIKE_COLUMNS = {"Name", "Recruiter", "Candidate Full Name"}
DATE_FORMATS = ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%d-%b-%Y", "%d %b %Y", "%d-%B-%Y", "%d %B %Y")
MONTHS_PATTERN = re.compile(r"^(\d+)\s*months?$", re.IGNORECASE)

# Header spelling fixes, applied by sheet (typos seen in the source file).
HEADER_FIXES: dict = {}

STRAY_PUNCTUATION = set("`~!@#$%^&*_+-=|\\")


# --------------------------------------------------------------------------
# Generic helpers
# --------------------------------------------------------------------------

def normalize_whitespace(value: str) -> str:
    value = unicodedata.normalize("NFKC", value)
    value = value.replace("\xa0", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_role_text(value) -> str:
    if not isinstance(value, str):
        return ""
    return normalize_whitespace(value).lower()


def smart_title_case(value: str) -> str:
    words = value.split(" ")
    fixed = []
    for w in words:
        upper = w.upper()
        if upper in {"SD", "HR", "UX", "XMO", "IT", "QA", "VW", "BU", "CIS"}:
            fixed.append(upper)
        elif "-" in w:
            fixed.append("-".join(p.capitalize() for p in w.split("-")))
        else:
            fixed.append(w.capitalize())
    return " ".join(fixed)


def normalize_status(value: str) -> str:
    key = value.strip().lower()
    return STATUS_SYNONYMS.get(key, smart_title_case(value))


def normalize_project(value: str) -> str:
    key = value.strip().lower()
    return PROJECT_SYNONYMS.get(key, smart_title_case(value))


def add_months(dt: datetime, n: int) -> datetime:
    month_index = dt.month - 1 + n
    year = dt.year + month_index // 12
    month = month_index % 12 + 1
    days_in_month = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    day = min(dt.day, days_in_month[month - 1])
    return dt.replace(year=year, month=month, day=day)


def parse_month_name(text: str):
    for fmt in ("%B", "%b"):
        try:
            return datetime.strptime(text.strip().title(), fmt).month
        except ValueError:
            continue
    return None


def parse_date(value):
    if isinstance(value, datetime):
        return value
    if not isinstance(value, str):
        return None
    text = normalize_whitespace(value)
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


# --------------------------------------------------------------------------
# Logging
# --------------------------------------------------------------------------

class Log:
    def __init__(self):
        self.lines: list[str] = []
        self.fixed_count = 0
        self.dropped_count = 0
        self.warnings: list[str] = []

    def note(self, text: str):
        self.lines.append(text)

    def fixed(self, text: str):
        self.fixed_count += 1
        self.lines.append("[fixed]   " + text)

    def dropped(self, sheet: str, n: int):
        self.dropped_count += n
        self.lines.append(f"[dropped] {sheet}: removed {n} row(s) outside the role family")

    def excluded(self, sheet: str, n: int, tier: str):
        self.dropped_count += n
        self.lines.append(f"[excluded] {sheet}: removed {n} row(s) -- tier {tier} is out of scope "
                           f"(TARGET_TIERS = {sorted(TARGET_TIERS)})")

    def moved(self, sheet: str, n: int, grade: str, dest: str):
        # Not counted in dropped_count -- these rows aren't removed from the
        # workbook, just relocated to a companion sheet. `grade` groups the
        # line (the row's Grade value, or "ungraded/unrecognized") -- it
        # isn't necessarily the role-family tier: a Grade of A4 can still
        # land here for a row that's a completely different role (e.g. SD
        # Team Leader), not just the target family's off-tier rows.
        self.lines.append(f"[moved]   {sheet}: moved {n} row(s) to '{dest}' -- Grade {grade}, not "
                           f"the target role/tier (TARGET_TIERS = {sorted(TARGET_TIERS)})")

    def filled(self, text: str, n: int):
        self.fixed_count += n
        self.lines.append("[fixed]   " + text)

    def warn(self, text: str):
        self.warnings.append(text)
        self.lines.append("[REVIEW]  " + text)

    def render(self) -> str:
        header = [
            f"SD Analyst German / Associate SD Analyst German -- daily extract log",
            f"Run at: {datetime.now().isoformat(timespec='seconds')}",
            f"Cells normalized: {self.fixed_count}   Rows dropped: {self.dropped_count}   "
            f"Items needing review: {len(self.warnings)}",
            "-" * 78,
        ]
        return "\n".join(header + self.lines) + "\n"


# --------------------------------------------------------------------------
# Cell-level cleaning (applied to every sheet, every cell, before filtering)
# --------------------------------------------------------------------------

def sheet_key(name: str) -> str:
    """Sheet tab names in this workbook have shown up with stray trailing
    whitespace (e.g. 'Roles Overview '); match config by the trimmed name
    so a sloppy tab name never silently breaks filtering."""
    return name.strip() if isinstance(name, str) else name


def fix_chart_sheet_references(ws, old_name: str, new_name: str, log: Log):
    """Renaming a sheet (ws.title = ...) doesn't cascade to its own charts --
    a chart's series/category references are plain formula strings baked in
    at save time (e.g. "'Old Name'!$C$2:$K$2"), and openpyxl doesn't rewrite
    them when the sheet they point at gets renamed. Left alone, every chart
    on a renamed sheet ends up pointing at a sheet name that no longer
    exists, and Excel shows it blank or #REF. Only needs to handle
    references to THIS sheet, quoted (every sheet name here has a space)."""
    if old_name == new_name or not getattr(ws, "_charts", None):
        return
    old_ref, new_ref = f"'{old_name}'!", f"'{new_name}'!"
    fixed = 0
    for chart in ws._charts:
        for series in chart.series:
            for ref_holder in (
                getattr(series.val, "numRef", None) if series.val else None,
                getattr(series.cat, "numRef", None) if series.cat else None,
                getattr(series.cat, "strRef", None) if series.cat else None,
            ):
                if ref_holder is not None and ref_holder.f and old_ref in ref_holder.f:
                    ref_holder.f = ref_holder.f.replace(old_ref, new_ref)
                    fixed += 1
    if fixed:
        log.fixed(f"{new_name}: repointed {fixed} chart series reference(s) from the sheet's old "
                  f"name ('{old_name}') to its new one -- otherwise the chart would show blank/#REF")


def unmerge_all(ws, log: Log):
    """Split every merged range on this sheet back into plain cells, before
    anything else touches the sheet. Has to happen first, not later: once a
    row gets deleted (filter_role_rows, clean_candidate_tracker_dates),
    openpyxl does NOT update ws.merged_cells.ranges to match -- the ranges
    stay pointing at pre-deletion row numbers, desynced from the actual
    grid, and unmerging them at that point leaves cells that still behave
    like read-only MergedCell objects. Doing it up front avoids that
    entirely. Whatever text was in a merge stays on its original top-left
    cell; other sheet logic (including trim_to_main_table) treats it like
    any other cell from here on."""
    ranges = list(ws.merged_cells.ranges)
    for merged_range in ranges:
        ws.unmerge_cells(str(merged_range))
    if ranges:
        log.fixed(f"{ws.title}: split {len(ranges)} merged cell range(s) apart "
                   f"({', '.join(str(r) for r in ranges)})")


def clear_stale_hyperlinks(ws, log: Log):
    """Strip every hyperlink on this sheet, before anything else touches it
    -- same reasoning and same "has to happen first" requirement as
    unmerge_all. openpyxl's Hyperlink object caches its own cell coordinate
    in `.ref` at load time, and when a row gets deleted later, delete_rows'
    internal cell-move (_move_cell) relocates the cell's value/row/column
    but never updates that cached `.ref` -- it's the same class of bug as
    the merged-cells desync above, just for a different piece of per-cell
    metadata openpyxl doesn't keep in sync.

    Left alone this corrupts the saved file: on write, the stale ref (e.g.
    "B201" from the cell's ORIGINAL position) gets serialized as a
    hyperlink pointing at whatever cell now happens to sit at that address
    -- often nothing, if rows were trimmed away. On reload, openpyxl
    auto-creates a blank cell there to attach the hyperlink to, and its own
    Cell.hyperlink setter auto-fills that blank cell's value from the
    hyperlink's target (e.g. literally "mailto:someone@example.com") since
    the cell had no value of its own -- producing a phantom trailing row
    with nothing but a raw mailto: string in it, and silently growing the
    sheet's row count to match.

    The cell's own visible value (already includes the display text, e.g.
    the email address itself) is completely unaffected by this -- only the
    click-through hyperlink is lost."""
    cleared = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.hyperlink is not None:
                cell.hyperlink = None
                cleared += 1
    if cleared:
        log.fixed(f"{ws.title}: removed {cleared} hyperlink(s) (openpyxl doesn't keep a "
                  "hyperlink's cell reference in sync with later row deletions -- left in place, "
                  "this corrupts the saved file with a phantom row; the visible text is unaffected)")


def clean_headers(ws, log: Log):
    fixes = HEADER_FIXES.get(sheet_key(ws.title), {})
    headers = []
    for cell in ws[1]:
        raw = cell.value
        if isinstance(raw, str):
            clean = normalize_whitespace(raw)
            if clean in fixes:
                log.fixed(f"{ws.title}!{cell.coordinate}: header '{clean}' -> '{fixes[clean]}'")
                clean = fixes[clean]
            if clean != raw:
                cell.value = clean if clean else None
                log.fixed_count += 1
            headers.append(clean)
        else:
            headers.append(raw)
    return headers


def clean_cell_generic(cell, header, log: Log):
    """Whitespace/casing cleanup for one data cell. Returns the (possibly
    updated) value. Role and date columns are handled separately."""
    value = cell.value
    if cell.data_type == "f" or not isinstance(value, str):
        return value

    cleaned = normalize_whitespace(value)
    if not cleaned:
        if value != cleaned:
            log.fixed_count += 1
        return None

    if header in NAME_LIKE_COLUMNS:
        cleaned = smart_title_case(cleaned)
    elif header == "Project":
        cleaned = normalize_project(cleaned)
    elif header in STATUS_COLUMNS:
        cleaned = normalize_status(cleaned)
    elif header == "Grade":
        cleaned = cleaned.upper()

    if cleaned != value:
        log.fixed_count += 1
    return cleaned


def resize_tables_to_fit(ws, log: Log):
    """An Excel Table (ListObject) needs two things kept in sync with the
    sheet, and openpyxl does neither automatically:

    1. Its declared ref -- ws.delete_rows() doesn't shrink it, so after
       filtering it keeps claiming the old (now too-large) row range.
    2. Its cached per-column names -- a completely separate copy of the
       header text baked into the table definition, unaffected by editing
       the header cells themselves.

    Either mismatch alone is exactly what Excel's "we found a problem with
    some content" recovery prompt is warning about; both are fixed here so
    the table entry in the file matches what's actually on the sheet."""
    for table in list(ws.tables.values()):
        min_col, min_row, max_col, _old_max_row = range_boundaries(table.ref)
        new_max_row = max(ws.max_row, min_row)  # keep at least the header row
        new_ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{new_max_row}"
        if new_ref != table.ref:
            log.fixed(f"{ws.title}: table '{table.name}' resized {table.ref} -> {new_ref} "
                      "(prevents the 'we found a problem with some content' Excel warning)")
            table.ref = new_ref
            if table.autoFilter is not None:
                table.autoFilter.ref = new_ref

        for i, col in enumerate(table.tableColumns):
            header_cell = ws.cell(row=min_row, column=min_col + i)
            actual = header_cell.value
            if actual and col.name != actual:
                log.fixed(f"{ws.title}: table '{table.name}' column name '{col.name}' -> '{actual}' "
                          "(was out of sync with the actual header cell)")
                col.name = actual


def resize_autofilter(ws, log: Log):
    """A plain worksheet-level AutoFilter (ws.auto_filter.ref) -- the kind
    a sheet has without being a formal Excel Table -- has exactly the same
    stale-range problem resize_tables_to_fit fixes for Table refs, and
    delete_rows doesn't touch it either. Offering Sheet is the case that
    actually hits this: it has a plain AutoFilter, not a Table, so
    resize_tables_to_fit's `if ws.tables:` guard never runs for it, and
    after row deletions the filter range kept claiming rows well past the
    real data. Harmless to the data itself, but Excel's column filter
    dropdowns then show a "(Blanks)" entry for those nonexistent rows,
    which is exactly what looked like "blank records in the table"."""
    ref = ws.auto_filter.ref
    if not ref:
        return
    min_col, min_row, max_col, old_max_row = range_boundaries(ref)
    new_max_row = max(ws.max_row, min_row)
    new_max_col = max(ws.max_column, min_col)
    new_ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(new_max_col)}{new_max_row}"
    if new_ref != ref:
        log.fixed(f"{ws.title}: AutoFilter range {ref} -> {new_ref} (was still claiming rows "
                  "beyond the real data -- Excel's filter dropdowns would show a '(Blanks)' "
                  "entry for them)")
        ws.auto_filter.ref = new_ref


def clear_stray_punctuation_rows(ws, headers, log: Log):
    """A row whose only non-blank cell is a single punctuation character
    (a stray keystroke, e.g. a lone backtick) gets that cell cleared."""
    for row in ws.iter_rows(min_row=2):
        values = [c.value for c in row]
        non_blank = [v for v in values if v not in (None, "")]
        if len(non_blank) == 1 and isinstance(non_blank[0], str) and non_blank[0].strip() in STRAY_PUNCTUATION:
            for cell in row:
                if cell.value == non_blank[0]:
                    log.fixed(f"{ws.title}!{cell.coordinate}: cleared stray character {non_blank[0]!r}")
                    cell.value = None


def _contiguous_span(ws, r, max_col, min_len=2):
    """The leftmost run of >= min_len contiguous non-blank cells in row r.
    Two isolated numbers three columns apart (a stray "20 ... 100" note)
    don't count as a span just because there happen to be two of them --
    a real header's cells sit right next to each other. Returns
    (left_col, right_col) of the first qualifying run, or None."""
    c = 1
    while c <= max_col:
        if ws.cell(row=r, column=c).value in (None, ""):
            c += 1
            continue
        left = c
        right = c
        while right + 1 <= max_col and ws.cell(row=r, column=right + 1).value not in (None, ""):
            right += 1
        if right - left + 1 >= min_len:
            return left, right
        c = right + 1
    return None


def trim_to_main_table(ws, log: Log):
    """Keep only the one real table on this sheet, moved to start at A1 --
    drops anything else on the sheet (a stray note in a far column, a
    second mini-table, leftover text near the real table), and closes any
    gap where the table itself doesn't start at column A / row 1.

    Detects the table by: the first row with a contiguous run of 2+
    non-blank cells is the header (NOT just "2+ non-blank cells anywhere
    in the row" -- a couple of stray numbers sitting apart from each
    other, like a hand-typed "20 ... 100" summary above the real table,
    doesn't count); the table's rows run from the header down to the row
    before the first fully-blank row within those columns (so trailing
    blank padding rows are dropped too).

    Skipped entirely if the sheet has any charts: a chart's series can
    reference cells anywhere on the sheet (a second mini-table well below
    the main one feeding a pie chart, for instance), and openpyxl doesn't
    track or update those references when rows/columns are deleted or
    cells rewritten -- trimming "everything outside the one real table"
    would silently break the chart (Excel then reports the file as
    corrupted on open, even though this script itself wouldn't error).
    Safer to leave a charted sheet's layout untouched than to guess which
    cells a chart still needs."""
    if getattr(ws, "_charts", None):
        log.note(f"{ws.title}: has {len(ws._charts)} chart(s) -- skipped trim_to_main_table "
                 "(can't safely tell which cells a chart's series still reference)")
        return

    max_row, max_col = ws.max_row, ws.max_column
    header_row = None
    left_col = right_col = None
    for r in range(1, min(max_row, 20) + 1):
        span = _contiguous_span(ws, r, max_col)
        if span is not None:
            header_row = r
            left_col, right_col = span
            break
    if header_row is None:
        return  # nothing table-shaped here -- leave the sheet as-is

    last_row = header_row
    r = header_row + 1
    while r <= max_row:
        row_vals = [ws.cell(row=r, column=c).value for c in range(left_col, right_col + 1)]
        if all(v in (None, "") for v in row_vals):
            break
        last_row = r
        r += 1

    if header_row == 1 and left_col == 1 and last_row == max_row and right_col == max_col:
        return  # already exactly the table -- nothing to do

    stray = any(
        ws.cell(row=r, column=c).value not in (None, "")
        for r in range(1, max_row + 1)
        for c in range(1, max_col + 1)
        if not (header_row <= r <= last_row and left_col <= c <= right_col)
    )

    if header_row == 1 and left_col == 1:
        # The table already starts at A1 -- nothing needs to move, so just
        # delete the excess trailing rows/columns and leave every kept
        # cell's formatting exactly as it was. (The destructive clear +
        # style-reset below is only needed when content actually has to
        # shift position -- see the header_row/left_col != 1 branch.)
        if max_row > last_row:
            ws.delete_rows(last_row + 1, max_row - last_row)
        if max_col > right_col:
            ws.delete_cols(right_col + 1, max_col - right_col)
        detail = f"columns A-{get_column_letter(right_col)}"
        if stray:
            detail += "; dropped other content found outside that table"
        log.fixed(f"{ws.title}: trimmed to its one real table ({detail}) -- "
                  "already at A1, formatting untouched")
        return

    # Past this point header_row != 1 or left_col != 1 -- content genuinely
    # has to move, which is why this branch needs the destructive rebuild
    # below (and loses per-cell formatting as a result; the A1-already-true
    # case above never reaches here, so it never pays that cost).
    if ws.tables:
        # An Excel Table's ref is anchored to a specific top-left cell --
        # moving the table's content to A1 without moving the Table
        # definition with it would leave that ref pointing at the wrong
        # block entirely (not just the wrong size, which resize_tables_to_fit
        # fixes). No sheet we've seen actually needs a Table moved, so
        # rather than risk writing a bad ref, drop the (now-empty-anyway)
        # Table registration and keep the plain cell data.
        for name in list(ws.tables.keys()):
            log.warn(f"{ws.title}: table '{name}' removed -- its data was moved to A1 by the "
                     "trim step and a shifted Table definition can't be safely rewritten")
            del ws.tables[name]

    block = [
        [(ws.cell(row=r, column=c).value, ws.cell(row=r, column=c).number_format)
         for c in range(left_col, right_col + 1)]
        for r in range(header_row, last_row + 1)
    ]

    # Reset every cell on the sheet -- value AND style. Cells keep their
    # font/fill/border/alignment when only .value is reassigned, so without
    # this, a cell that happens to land where some old row/column used to
    # be (a manually-highlighted "current wave" row, an old header's bold)
    # carries that look over onto whatever data now sits there -- exactly
    # the "table format isn't unified" look this is fixing.
    blank_font, blank_fill = Font(), PatternFill()
    blank_border, blank_align = Border(), Alignment()
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.value = None
            cell.font = blank_font
            cell.fill = blank_fill
            cell.border = blank_border
            cell.alignment = blank_align
            cell.number_format = "General"

    for i, row_data in enumerate(block, start=1):
        for j, (value, number_format) in enumerate(row_data, start=1):
            cell = ws.cell(row=i, column=j)
            cell.value = value
            if number_format and number_format != "General":
                cell.number_format = number_format

    # Clearing cell values above didn't remove the row/column objects
    # themselves -- without this, the sheet still reports its old (blank)
    # extent and Excel shows empty trailing rows/columns below/right of
    # the table that's now actually there.
    new_row_count = len(block)
    new_col_count = right_col - left_col + 1
    if max_row > new_row_count:
        ws.delete_rows(new_row_count + 1, max_row - new_row_count)
    if max_col > new_col_count:
        ws.delete_cols(new_col_count + 1, max_col - new_col_count)

    detail = f"was header row {header_row}, columns {get_column_letter(left_col)}-{get_column_letter(right_col)}"
    if stray:
        detail += "; dropped other content found outside that table"
    log.fixed(f"{ws.title}: trimmed to its one real table, re-anchored at A1 ({detail})")


# --------------------------------------------------------------------------
# Role-family filtering
# --------------------------------------------------------------------------

def _row_disposition(ws, row_num, role_col, grade_col, aliases):
    """Where a role-bearing row belongs, used identically by filter_role_rows
    and extract_other_grade_rows. Returns one of:
    - ("keep", tier, canonical)   -- this role family, tier in TARGET_TIERS
    - ("other", tier, canonical)  -- this role family, but the wrong tier (e.g. A5)
    - ("other", None, None)       -- some other role/grade entirely (no alias match)
    "other" is the catch-all for "everything that isn't the target A4 role" --
    a companion sheet, when configured, is meant to hold ALL of that, not
    just the recognized family's off-tier rows."""
    text = ws.cell(row=row_num, column=role_col).value
    key = normalize_role_text(text)
    if not key:
        return "other", None, None
    match = aliases.get(key)
    if match is None:
        return "other", None, None
    tier, canonical = match
    if grade_col is not None:
        grade_val = ws.cell(row=row_num, column=grade_col).value
        if grade_val in ("A4", "A5") and grade_val != tier:
            tier = grade_val  # Grade is authoritative for this sheet -- see config comment
    return ("keep", tier, canonical) if tier in TARGET_TIERS else ("other", tier, canonical)


def filter_role_rows(ws, headers, log: Log):
    """Decide which rows stay on this sheet for sheets that have a role
    column. Rewrites the matched cell to the sheet's canonical spelling for
    recognized role-family rows. No-op for sheets not in ROLE_ALIASES_BY_SHEET.

    Every row that ISN'T the target role+tier (TARGET_TIERS) is handled two
    ways, per config["other_grades_sheet"]:
    - configured (Candidate Tracker, Offering Sheet): left in place here,
      whatever the reason it doesn't qualify -- recognized role family but
      wrong tier (A5), a completely different role/grade, or unrecognized
      text. They get the rest of this sheet's per-row cleanup (date
      normalization etc.) same as kept rows, then extract_other_grade_rows
      pulls them all out once that's done, so the companion sheet ends up
      holding every non-A4 record, cleaned exactly like the main sheet.
    - not configured (SD Analyst Overview): dropped outright, same as
      before this feature existed.

    Returns tiers: row_num -> tier, for kept rows only (used downstream by
    Offering Sheet's Skills fix).
    """
    config = ROLE_ALIASES_BY_SHEET.get(sheet_key(ws.title))
    if config is None:
        return None  # not a role-bearing sheet -- keep everything

    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    role_col = col_index.get(config["column"])
    if role_col is None:
        log.warn(f"{ws.title}: expected column '{config['column']}' not found -- sheet left unfiltered")
        return None
    grade_col = col_index.get("Grade") if config.get("grade_overrides_tier") else None
    dest_name = config.get("other_grades_sheet")
    aliases = config["aliases"]

    tiers = {}  # row_num -> tier, kept rows only
    other_rows = []

    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        if all(c.value in (None, "") for c in row):
            continue  # fully blank rows are handled elsewhere
        cell = ws.cell(row=row_num, column=role_col)
        text = cell.value
        key = normalize_role_text(text)
        disposition, tier, canonical = _row_disposition(ws, row_num, role_col, grade_col, aliases)

        if disposition == "keep":
            if isinstance(text, str) and normalize_whitespace(text) != canonical:
                log.fixed(f"{ws.title}!{cell.coordinate}: '{text.strip()}' -> '{canonical}'")
            cell.value = canonical
            tiers[row_num] = tier
            continue

        # disposition == "other" from here on.
        if canonical is not None:
            # Recognized role family, just the wrong tier -- canonicalize
            # its spelling too, so the companion sheet is just as clean.
            # Unconditional, like the "keep" case above: a text value that's
            # already equal to canonical AFTER normalize_whitespace (e.g. it
            # only differs by a trailing space) still needs the actual cell
            # value replaced, or that trailing space survives untouched.
            cell.value = canonical
        elif isinstance(text, str) and text.strip():
            # Some other role/grade entirely, or a typo -- still tidy up
            # whitespace/casing so it's presentable on the companion sheet.
            cleaned = smart_title_case(normalize_whitespace(text))
            if cleaned != text:
                cell.value = cleaned
            if key and any(sig in key for sig in SOFT_SIGNAL_WORDS):
                dest_note = f"moved to '{dest_name}'" if dest_name else "row dropped"
                log.warn(f"{ws.title}!{cell.coordinate}: '{text}' looks role-family-ish but matches "
                         f"no known alias -- please check for a new typo/spelling ({dest_note})")

        other_rows.append(row_num)

    if dest_name:
        # Don't log the "moved" summary here -- clean_candidate_tracker_dates
        # (blank-name rows) and other per-row cleanup still run on these rows
        # before extract_other_grade_rows actually pulls them out, so the
        # count at this point can overstate what ends up on the companion
        # sheet. extract_other_grade_rows logs the real, final count instead.
        pass
    elif other_rows:
        log.dropped(ws.title, len(other_rows))

    if not dest_name:
        for row_num in reversed(sorted(other_rows)):
            ws.delete_rows(row_num)
    # else: leave other_rows in place -- extract_other_grade_rows pulls them
    # out later, after this sheet's other per-row cleanup has run.

    return tiers


def extract_other_grade_rows(ws, headers, log: Log):
    """Companion to filter_role_rows: pulls every row it deliberately left in
    place (anything that isn't the target A4 role -- wrong tier, a different
    role/grade entirely, or unrecognized text -- on a sheet with
    other_grades_sheet configured) out of ws and returns them as snapshots
    ready for build_other_grades_sheet. Must run AFTER this sheet's other
    per-row cleanup (date normalization, Offering Sheet Skills fix) so the
    relocated rows come out just as clean as the ones that stayed.
    Re-derives which rows qualify from the current sheet state rather than
    reusing row numbers from filter_role_rows, since any row-deleting
    cleanup in between (e.g. clean_candidate_tracker_dates dropping a
    blank-name row) can shift them."""
    config = ROLE_ALIASES_BY_SHEET.get(sheet_key(ws.title))
    dest_name = config.get("other_grades_sheet") if config else None
    if not dest_name:
        return dest_name, []

    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    role_col = col_index.get(config["column"])
    if role_col is None:
        return dest_name, []
    grade_col = col_index.get("Grade") if config.get("grade_overrides_tier") else None
    # For grouping the log line only -- independent of grade_col above,
    # which is None unless this sheet's tier decision itself defers to
    # Grade (Candidate Tracker's tier comes from Role Applied text alone,
    # but it still has a Grade column worth grouping the log line by).
    log_grade_col = col_index.get("Grade")
    aliases = config["aliases"]
    num_cols = len(headers)

    other_rows = []
    other_by_group: dict[str, int] = {}
    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        if all(c.value in (None, "") for c in row):
            continue
        disposition, _tier, _canonical = _row_disposition(ws, row_num, role_col, grade_col, aliases)
        if disposition != "other":
            continue
        other_rows.append(row_num)
        grade_val = ws.cell(row=row_num, column=log_grade_col).value if log_grade_col else None
        group = str(grade_val).strip() if grade_val not in (None, "") else "ungraded/unrecognized"
        other_by_group[group] = other_by_group.get(group, 0) + 1

    for group, n in sorted(other_by_group.items()):
        log.moved(ws.title, n, group, dest_name)

    snapshots = [
        [(ws.cell(row=row_num, column=c).value, ws.cell(row=row_num, column=c).number_format)
         for c in range(1, num_cols + 1)]
        for row_num in other_rows
    ]
    for row_num in reversed(other_rows):
        ws.delete_rows(row_num)

    return dest_name, snapshots


def build_other_grades_sheet(wb, dest_name, headers, snapshots, after_sheet, log: Log):
    """Create (or replace) the companion sheet holding rows relocated by
    extract_other_grade_rows, with the exact same header row as the main
    sheet, positioned right after it."""
    if dest_name in wb.sheetnames:
        del wb[dest_name]
    if not snapshots:
        return  # nothing to relocate -- don't create an empty companion sheet
    index = wb.sheetnames.index(after_sheet) + 1
    dest = wb.create_sheet(dest_name, index)
    for c, value in enumerate(headers, start=1):
        dest.cell(row=1, column=c).value = value
    for i, row_data in enumerate(snapshots, start=2):
        for c, (value, number_format) in enumerate(row_data, start=1):
            cell = dest.cell(row=i, column=c)
            cell.value = value
            if number_format and number_format != "General":
                cell.number_format = number_format
    log.note(f"{dest_name}: created with {len(snapshots)} row(s) relocated from '{after_sheet}' "
             f"(role family, but tier outside TARGET_TIERS = {sorted(TARGET_TIERS)})")


def build_sourced_sheet(wb, log: Log):
    """Adds a standalone SOURCED_SHEET containing a copy of SOURCED_RANGE
    from SOURCED_FROM_SHEET (SD Analyst Overview's small Sourced/Screened
    summary block), BEFORE strip_sheet_to_table_only removes that block
    (and the charts reading from it) from the source sheet -- see the call
    order in clean_workbook. Must run first, or there'd be nothing left to
    copy."""
    if SOURCED_FROM_SHEET not in wb.sheetnames:
        log.warn(f"{SOURCED_FROM_SHEET} not found -- can't build '{SOURCED_SHEET}' sheet")
        return
    src = wb[SOURCED_FROM_SHEET]
    min_col, min_row, max_col, max_row = range_boundaries(SOURCED_RANGE)

    if SOURCED_SHEET in wb.sheetnames:
        del wb[SOURCED_SHEET]
    dest = wb.create_sheet(SOURCED_SHEET)
    for i, r in enumerate(range(min_row, max_row + 1), start=1):
        for j, c in enumerate(range(min_col, max_col + 1), start=1):
            src_cell = src.cell(row=r, column=c)
            dest_cell = dest.cell(row=i, column=j)
            value = src_cell.value
            if i == 1 and isinstance(value, str) and not value.endswith(" "):
                # Header row -- "Sourced"/"Screened" are wanted with a
                # trailing space, by explicit request, even though the
                # generic cleanup upstream already stripped it off.
                value = value + " "
            dest_cell.value = value
            if src_cell.number_format and src_cell.number_format != "General":
                dest_cell.number_format = src_cell.number_format
    log.note(f"{SOURCED_SHEET}: created from {SOURCED_FROM_SHEET}!{SOURCED_RANGE}")


def strip_sheet_to_table_only(ws, log: Log):
    """Removes every chart on ws, then runs trim_to_main_table on it --
    trim_to_main_table normally refuses to touch a sheet with charts (it
    can't tell which cells a chart's series still need, see its own
    docstring), so this is the explicit, deliberate override for a sheet
    where the user wants ONLY the main table left, charts included. Call
    this only after anything a chart depended on (e.g. SD Analyst
    Overview's Sourced/Screened block) has already been copied out by
    build_sourced_sheet -- this deletes that data for good."""
    n = len(getattr(ws, "_charts", []) or [])
    if n:
        ws._charts = []
        log.fixed(f"{ws.title}: removed {n} chart(s) so only the table remains on this sheet")
    trim_to_main_table(ws, log)


def normalize_date_columns(ws, headers, log: Log, skip=()):
    """Every column whose header contains "date" gets the same treatment
    everywhere in the workbook: a real Excel date, formatted DD.MM.YYYY --
    not a text string in whatever format that sheet happened to use (e.g.
    SD Analyst Overview's "Join Date" showed up as text like '01-Sep-2026',
    inconsistent with the real dates every other sheet already has).
    `skip` names columns handled elsewhere with extra logic of their own
    (Candidate Tracker's Date/Joining Date -- see clean_candidate_tracker_dates)
    so this doesn't redo or fight with that."""
    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    date_cols = [(h, c) for h, c in col_index.items()
                 if re.search(r"\bdate\b", h, re.IGNORECASE) and h not in skip]
    for header, col in date_cols:
        for row in ws.iter_rows(min_row=2):
            cell = ws.cell(row=row[0].row, column=col)
            if isinstance(cell.value, datetime):
                # Already a real date -- may still have whatever number
                # format that cell happened to carry in the source file
                # (e.g. "d-mmm"); unify it even though the value's fine.
                if cell.number_format != "DD.MM.YYYY":
                    log.fixed(f"{ws.title}!{cell.coordinate}: number format "
                              f"'{cell.number_format}' -> 'DD.MM.YYYY' (value unchanged)")
                    cell.number_format = "DD.MM.YYYY"
                continue
            if not isinstance(cell.value, str) or not cell.value.strip():
                continue
            parsed = parse_date(cell.value)
            if parsed is not None:
                log.fixed(f"{ws.title}!{cell.coordinate}: '{cell.value}' -> real date "
                          f"(was text, now matches the DD.MM.YYYY dates used elsewhere)")
                cell.value = parsed
                cell.number_format = "DD.MM.YYYY"
            else:
                if cell.number_format != "General":
                    # A leftover date-style number format on a cell that
                    # actually holds text (e.g. "TBC") is harmless --
                    # Excel ignores it for non-numeric values -- but it's
                    # misleading metadata, so clear it along with the warning.
                    cell.number_format = "General"
                log.warn(f"{ws.title}!{cell.coordinate}: '{cell.value}' in date column '{header}' "
                         "isn't a recognizable date -- left as text")


def drop_blank_offering_rows(ws, headers, log: Log):
    """Removes any Offering Sheet row that isn't a real record -- either
    completely blank, or missing the one column that actually identifies
    one (Candidate Full Name) even if other columns happen to have leftover
    values. Must run before filter_role_rows: a fully blank row is normally
    just skipped there (never deleted -- it would otherwise sit in the
    sheet forever), and a row with no name but some other column filled in
    (e.g. a stray Grade/Skills left over from a copy-paste) would otherwise
    get treated as a real off-tier record and relocated to the Other
    Grades companion sheet instead of being dropped as the junk it is."""
    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    name_col = col_index.get("Candidate Full Name")

    rows_to_drop = []
    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        if all(c.value in (None, "") for c in row):
            rows_to_drop.append(row_num)
        elif name_col and not ws.cell(row=row_num, column=name_col).value:
            rows_to_drop.append(row_num)

    for row_num in rows_to_drop:
        log.dropped_count += 1
        log.note(f"[dropped] {ws.title}!row {row_num}: blank record (no Candidate Full Name) -- removed")
    for row_num in reversed(rows_to_drop):
        ws.delete_rows(row_num)


def drop_non_target_project_rows(ws, headers, log: Log):
    """Candidate Tracker is scoped to TARGET_PROJECTS only -- a row for any
    other project (or with Project blank) is dropped outright here, before
    role/tier filtering runs. Has to happen first, or an off-project row
    would otherwise either (a) stay on the main sheet if its role/tier
    happens to match, or (b) get relocated to the Other Grades companion
    sheet if its tier doesn't -- neither belongs in the output at all, since
    the project itself disqualifies it, independent of role or tier.
    Project is already normalized to its canonical spelling (e.g. "AUDI",
    "VW") by this point -- see normalize_project in the generic per-cell
    cleanup pass that runs earlier in clean_workbook."""
    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    project_col = col_index.get("Project")
    if project_col is None:
        log.warn(f"{ws.title}: expected column 'Project' not found -- project filter skipped")
        return

    rows_to_drop = []
    dropped_by_project: dict[str, int] = {}
    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        if all(c.value in (None, "") for c in row):
            continue  # fully blank rows are handled elsewhere
        project = ws.cell(row=row_num, column=project_col).value
        if project in TARGET_PROJECTS:
            continue
        rows_to_drop.append(row_num)
        label = project if project not in (None, "") else "(blank)"
        dropped_by_project[label] = dropped_by_project.get(label, 0) + 1

    for label, n in sorted(dropped_by_project.items()):
        log.dropped_count += n
        log.note(f"[dropped] {ws.title}: removed {n} row(s) -- Project '{label}' is not in "
                 f"TARGET_PROJECTS ({sorted(TARGET_PROJECTS)})")
    for row_num in reversed(rows_to_drop):
        ws.delete_rows(row_num)


def fix_offering_sheet_skills(ws, headers, log: Log):
    """Grade is the reliable field in Offering Sheet -- re-derive Skills
    from it for every remaining row, fixing stale copy-pasted tier labels."""
    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    skills_col = col_index.get("Skills")
    grade_col = col_index.get("Grade")
    if skills_col is None or grade_col is None:
        return
    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        grade = ws.cell(row=row_num, column=grade_col).value
        expected = GRADE_TO_SKILLS.get(str(grade).strip().upper() if grade else None)
        if expected is None:
            continue
        skills_cell = ws.cell(row=row_num, column=skills_col)
        if skills_cell.value != expected:
            log.fixed(
                f"{ws.title}!{skills_cell.coordinate}: Skills '{skills_cell.value}' -> '{expected}' "
                f"(to match Grade {grade})"
            )
            skills_cell.value = expected


# --------------------------------------------------------------------------
# Candidate Tracker specific cleaning (dates, Joining Date, missing fields)
# --------------------------------------------------------------------------

def clean_candidate_tracker_dates(ws, headers, log: Log):
    col_index = {h: i + 1 for i, h in enumerate(headers) if h}
    date_col = col_index.get("Date")
    joining_col = col_index.get("Joining Date")
    accepted_col = col_index.get("Accepted")
    name_col = col_index.get("Name")
    if date_col is None:
        return

    years = []
    for row in ws.iter_rows(min_row=2):
        parsed = parse_date(ws.cell(row=row[0].row, column=date_col).value)
        if parsed is not None:
            years.append(parsed.year)
    reference_year = max(set(years), key=years.count) if years else None

    rows_to_drop = []
    for row in ws.iter_rows(min_row=2):
        row_num = row[0].row
        if all(c.value in (None, "") for c in row):
            rows_to_drop.append(row_num)
            continue
        if name_col and not ws.cell(row=row_num, column=name_col).value:
            rows_to_drop.append(row_num)
            log.dropped_count += 0  # counted via note, not the family-filter counter
            log.note(f"[dropped] {ws.title}!row {row_num}: no candidate name -- removed")
            continue

        date_cell = ws.cell(row=row_num, column=date_col)
        parsed = parse_date(date_cell.value)
        if parsed is not None:
            if date_cell.value != parsed:
                date_cell.value = parsed
                log.fixed_count += 1
            if date_cell.number_format != "DD.MM.YYYY":
                # Applies even when the value itself didn't need changing --
                # a cell that was already a real Excel date keeps whatever
                # format it happened to have (e.g. "d-mmm") otherwise, which
                # is exactly the unified-format bug this closes.
                date_cell.number_format = "DD.MM.YYYY"
                log.fixed_count += 1
            if reference_year is not None and parsed.year != reference_year:
                fixed_date = parsed.replace(year=reference_year)
                log.fixed(
                    f"{ws.title}!{date_cell.coordinate}: year corrected {parsed.year} -> "
                    f"{reference_year} (day/month kept)"
                )
                date_cell.value = fixed_date
                date_cell.number_format = "DD.MM.YYYY"
        elif isinstance(date_cell.value, str) and date_cell.value.strip():
            log.warn(f"{ws.title}!{date_cell.coordinate}: '{date_cell.value}' is not a recognizable date")

        if joining_col is None:
            continue
        jcell = ws.cell(row=row_num, column=joining_col)
        jval = jcell.value
        jparsed = parse_date(jval)
        if jparsed is not None:
            if jval != jparsed:
                jcell.value = jparsed
                log.fixed_count += 1
            if jcell.number_format != "DD.MM.YYYY":
                jcell.number_format = "DD.MM.YYYY"
                log.fixed_count += 1
            continue
        if not (isinstance(jval, str) and jval.strip()):
            continue
        cleaned = normalize_whitespace(jval)
        outcome = ws.cell(row=row_num, column=accepted_col).value if accepted_col else None

        if outcome in NON_HIRE_STATUSES:
            log.fixed(f"{ws.title}!{jcell.coordinate}: cleared '{cleaned}' (outcome is {outcome})")
            jcell.value = None
            continue

        month = parse_month_name(cleaned)
        row_date = ws.cell(row=row_num, column=date_col).value
        row_year = row_date.year if isinstance(row_date, datetime) else reference_year
        months_match = MONTHS_PATTERN.match(cleaned)

        if month is not None and row_year:
            new_value = f"{cleaned.strip().title()} {row_year}"
            log.fixed(f"{ws.title}!{jcell.coordinate}: '{cleaned}' -> '{new_value}' (year inferred)")
            jcell.value = new_value
        elif months_match and isinstance(row_date, datetime):
            n = int(months_match.group(1))
            derived = add_months(row_date, n)
            log.fixed(f"{ws.title}!{jcell.coordinate}: '{cleaned}' -> {derived.date().isoformat()} "
                      f"(interview date + {n} month(s), estimate)")
            jcell.value = derived
            jcell.number_format = "DD.MM.YYYY"
        else:
            jcell.value = cleaned
            log.warn(f"{ws.title}!{jcell.coordinate}: '{cleaned}' is not a recognizable date")

    for row_num in reversed(rows_to_drop):
        ws.delete_rows(row_num)


def _offering_sheet_names(wb):
    """Offering Sheet plus its A5(+other-grade) companion, when it exists --
    an out-of-scope candidate's offer status lives on the companion sheet,
    not the main one, so both need to feed the same name -> status map."""
    names = [n for n in ["Offering Sheet", "Offering Sheet - Other Grades"] if n in wb.sheetnames]
    return names


def _candidate_tracker_names(wb):
    """Candidate Tracker plus its companion, mirroring _offering_sheet_names --
    each gets its own Offered column filled from the combined offer-status map."""
    names = [n for n in [CANDIDATE_SHEET, "Candidate Tracker - Other"] if n in wb.sheetnames]
    return names


def populate_offered_from_offering_sheet(wb, log: Log):
    """Candidate Tracker's "Offered" column is otherwise never filled in by
    recruiters -- fill it from Offering Sheet's "Offer Status", matched by
    candidate name. Only candidates who've actually reached an offer show up
    in Offering Sheet at all, so most Candidate Tracker rows legitimately
    stay blank here; that's not a gap, it just means that candidate hasn't
    gotten an offer yet. Both the main sheets and their other-grades
    companions (when present) are combined into one name -> status map and
    both Candidate Tracker sheets get filled from it, since a relocated
    (out-of-scope-tier) candidate's offer can land on either side."""
    offering_names = _offering_sheet_names(wb)
    candidate_names = _candidate_tracker_names(wb)
    if not offering_names or not candidate_names:
        return  # nothing to cross-reference if both sheets got dropped

    status_by_name = {}
    duplicates = set()
    for os_name in offering_names:
        os_ws = wb[os_name]
        os_headers = [c.value for c in os_ws[1]]
        os_index = {h: i + 1 for i, h in enumerate(os_headers) if h}
        name_col, status_col = os_index.get("Candidate Full Name"), os_index.get("Offer Status")
        if name_col is None or status_col is None:
            log.warn(f"{os_name}: missing 'Candidate Full Name' or 'Offer Status' column -- "
                     "skipped for Candidate Tracker's Offered column")
            continue
        for row in os_ws.iter_rows(min_row=2):
            row_num = row[0].row
            name = os_ws.cell(row=row_num, column=name_col).value
            status = os_ws.cell(row=row_num, column=status_col).value
            if not name or not status:
                continue
            key = normalize_whitespace(name).lower() if isinstance(name, str) else name
            if key in status_by_name and status_by_name[key] != status:
                duplicates.add(name)
            status_by_name[key] = status

    if duplicates:
        log.warn(f"Offering Sheet: {len(duplicates)} candidate(s) appear more than once with "
                 f"different Offer Status values -- Candidate Tracker got the last one found: "
                 f"{sorted(duplicates)}")

    for ct_name in candidate_names:
        ct_ws = wb[ct_name]
        ct_headers = [c.value for c in ct_ws[1]]
        ct_index = {h: i + 1 for i, h in enumerate(ct_headers) if h}
        ct_name_col, offered_col = ct_index.get("Name"), ct_index.get("Offered")
        if ct_name_col is None or offered_col is None:
            log.warn(f"{ct_name}: missing 'Name' or 'Offered' column -- can't populate Offered")
            continue

        filled = 0
        for row in ct_ws.iter_rows(min_row=2):
            row_num = row[0].row
            name = ct_ws.cell(row=row_num, column=ct_name_col).value
            if not isinstance(name, str):
                continue
            status = status_by_name.get(name.strip().lower())
            if status is None:
                continue
            cell = ct_ws.cell(row=row_num, column=offered_col)
            if cell.value != status:
                cell.value = status
                filled += 1

        log.filled(f"{ct_name}: filled 'Offered' for {filled} candidate(s) from "
                   f"Offer Status ({len(status_by_name)} candidates matchable by name)",
                   filled)


# --------------------------------------------------------------------------
# Orchestration
# --------------------------------------------------------------------------

def clean_workbook(input_path: Path, output_path: Path) -> Log:
    wb = openpyxl.load_workbook(input_path, data_only=False)
    log = Log()

    log.note(f"Sheets in source: {wb.sheetnames}")

    keep = {sheet_key(name) for name in SHEETS_TO_KEEP}
    to_remove = [name for name in wb.sheetnames if sheet_key(name) not in keep]
    for name in to_remove:
        log.note(f"[deleted]  {name} (not in SHEETS_TO_KEEP)")
        del wb[name]
    missing = keep - {sheet_key(name) for name in wb.sheetnames}
    if missing:
        log.warn(f"SHEETS_TO_KEEP names not found in this workbook (typo?): {sorted(missing)}")

    other_grade_sheets = {}  # sheet_name -> (dest_name, snapshots, headers), built after the loop

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row < 1:
            continue

        key = sheet_key(sheet_name)
        if key != sheet_name:
            log.fixed(f"Sheet name '{sheet_name}' -> '{key}' (stray whitespace in tab name)")
            ws.title = key
            fix_chart_sheet_references(ws, sheet_name, key, log)

        unmerge_all(ws, log)
        clear_stale_hyperlinks(ws, log)
        # Trimming first, before headers/filtering are read off row 1: on a
        # file where the real table doesn't start at A1 (a title banner
        # above it, a blank leading column), row 1 isn't the header yet --
        # trim_to_main_table only needs blank/non-blank shape to find the
        # table, not clean text, so it's safe to run before any cleanup.
        trim_to_main_table(ws, log)
        headers = clean_headers(ws, log)

        for row in ws.iter_rows(min_row=2):
            for cell, header in zip(row, headers):
                if header in ("Role Applied", "Role", "Skills") and key in ROLE_ALIASES_BY_SHEET:
                    continue  # handled by filter_role_rows, not generic cleanup
                new_value = clean_cell_generic(cell, header, log)
                if new_value != cell.value:
                    cell.value = new_value

        clear_stray_punctuation_rows(ws, headers, log)
        if key == "Offering Sheet":
            drop_blank_offering_rows(ws, headers, log)
        if key == CANDIDATE_SHEET:
            drop_non_target_project_rows(ws, headers, log)
        filter_role_rows(ws, headers, log)

        if key == "Offering Sheet":
            fix_offering_sheet_skills(ws, headers, log)
        if key == CANDIDATE_SHEET:
            clean_candidate_tracker_dates(ws, headers, log)

        # Candidate Tracker's Date/Joining Date already got the fuller
        # treatment above (year-typo correction, non-hire clearing, etc.);
        # every other date-named column, on every sheet, gets this simpler
        # but still-unifying pass so no sheet is left with text dates.
        already_handled = {"Date", "Joining Date"} if key == CANDIDATE_SHEET else set()
        normalize_date_columns(ws, headers, log, skip=already_handled)

        # Pull out any role-family-but-wrong-tier rows filter_role_rows
        # deliberately left in place, now that this sheet's other per-row
        # cleanup (dates, Offering Sheet Skills) has already run over them
        # too. Has to happen BEFORE resize_tables_to_fit below -- it deletes
        # rows, which would leave a just-resized Table ref stale again.
        # Building the companion sheet itself happens after this loop, since
        # inserting a new sheet while iterating wb.sheetnames would be
        # asking for trouble.
        dest_name, snapshots = extract_other_grade_rows(ws, headers, log)
        if dest_name:
            other_grade_sheets[sheet_name] = (dest_name, snapshots, headers)

        if ws.tables:
            resize_tables_to_fit(ws, log)
        resize_autofilter(ws, log)

    for after_sheet, (dest_name, snapshots, headers) in other_grade_sheets.items():
        build_other_grades_sheet(wb, dest_name, headers, snapshots, after_sheet, log)

    build_sourced_sheet(wb, log)
    if SOURCED_FROM_SHEET in wb.sheetnames:
        strip_sheet_to_table_only(wb[SOURCED_FROM_SHEET], log)

    # Cross-sheet, so it has to run after every sheet above is fully
    # cleaned -- both the Name/Candidate Full Name columns it matches on
    # need to already be in their final, normalized form.
    populate_offered_from_offering_sheet(wb, log)

    wb.save(output_path)
    return log


def _resolve_paths():
    """Figure out input/output paths from CLI args or the hardcoded
    INPUT_PATH / OUTPUT_PATH config, with a clear message for every way
    this can be unconfigured or wrong -- raises SystemExit with the message
    already printed, never a bare traceback, for whichever is missing."""
    if len(sys.argv) >= 2:
        input_path = Path(sys.argv[1])
    else:
        if "PASTE_THE_FULL_PATH" in INPUT_PATH:
            print("No input file configured.\n")
            print("Open this script and edit the INPUT_PATH line near the top to point at")
            print("today's raw export -- look for '>>> EDIT THIS <<<' a few lines down from")
            print("the imports. Or pass a path directly:")
            print("\n    python extract_sd_analyst_german.py path\\to\\input.xlsx path\\to\\output.xlsx\n")
            raise SystemExit(1)
        input_path = Path(INPUT_PATH)

    if not input_path.exists():
        print(f"Input file not found: {input_path}")
        print("Check the INPUT_PATH line near the top of this script (or the path you passed in) "
              "-- it must be the FULL path, including the filename and .xlsx extension.")
        raise SystemExit(1)

    if len(sys.argv) >= 3:
        output_path = Path(sys.argv[2])
    else:
        if "PASTE_THE_FULL_PATH" in OUTPUT_PATH:
            print("No output path configured.\n")
            print("Open this script and edit the OUTPUT_PATH line near the top -- it must be a")
            print("full path ending in .xlsx, e.g.:")
            print(r'    OUTPUT_PATH = r"C:\Users\yourname\Documents\SD_Analyst_German_clean.xlsx"')
            raise SystemExit(1)
        output_path = Path(OUTPUT_PATH)

    if output_path.suffix.lower() != ".xlsx":
        print(f"OUTPUT_PATH doesn't end in .xlsx: {output_path}")
        print("Add the filename and extension, e.g. ...\\SD_Analyst_German_clean.xlsx")
        raise SystemExit(1)
    if not output_path.parent.exists():
        print(f"The folder for OUTPUT_PATH doesn't exist: {output_path.parent}")
        print("Create that folder first, or point OUTPUT_PATH at a folder that already exists.")
        raise SystemExit(1)
    if output_path.resolve() == input_path.resolve():
        print("OUTPUT_PATH is the same file as INPUT_PATH -- refusing to overwrite your raw export.")
        print("Point OUTPUT_PATH at a different filename.")
        raise SystemExit(1)

    return input_path, output_path


def main():
    input_path, output_path = _resolve_paths()

    log = clean_workbook(input_path, output_path)

    print(f"Output:  {output_path}")
    print(f"Cells normalized: {log.fixed_count}   Rows dropped: {log.dropped_count}   "
          f"Items needing review: {len(log.warnings)}")
    if log.warnings:
        print("\nNEEDS REVIEW:")
        for w in log.warnings:
            print(" -", w)


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if e.code not in (0, None) and len(sys.argv) < 2:
            input("\nPress Enter to close...")  # keep a double-clicked window open
        raise
    except Exception:
        import traceback
        traceback.print_exc()
        print("\nSomething went wrong -- the error above is the actual cause.")
        if len(sys.argv) < 2:
            input("Press Enter to close...")  # keep a double-clicked window open
        sys.exit(1)