"""
Liberty branch grid -> Liberty upload CSV
=========================================

Builds the rate-config upload file (the same 42 columns as "rates_export (55).csv") from the single
Liberty workbook circulated every month ("Sep26_Branch_Grid_v3.xlsx").  Rates come only from that workbook,
except the Private Car Pan India deal (see PAN_INDIA_* below), which is a fixed setting.

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something it needs is missing, unclear or odd - a
sheet, column, slab or header row that is not where it should be, a repeated row or column, an empty sheet, a cell
that is not a rate (text, #N/A, a negative number, 25 where 0.25 is expected), dates that look wrong, a file that
will not open or write - it stops, asks you a specific question (type the number of an option, or q to stop, or ?
for the details), remembers the answer and carries on.
When it asks which column to use you can pick several at once - type 3,4,5 or 3-5.  A missing Electric column,
for example, can take the three Petrol cc columns, so Electric gets the same rates and bands as Petrol.
Every answer is listed at the end of the run, and you confirm before the file is written.  It never asks you
for a rate.  Text rules in the sheets that it cannot apply (for example "UW Guidelines have now allowed sourcing of HCV3 upto
43.5T for the GEOs highlighted in green") are never guessed at and never stop the run: the rows of that sheet get
"Manual Review Required: [the note]" in the remarks column, to be taken up with the insurer (see STANDING_NOTES for the notes
already known to need no action).  With --no-prompt (or when there is no keyboard) it asks nothing and stops with the question as the
error message instead.  If something goes wrong that it did not foresee it says so in one line and saves the
technical details to a *_error_*.txt file instead of printing a traceback.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run liberty_grid_to_config.py`) and run it.
Upload the Liberty workbook (and, optionally, an earlier upload CSV to get a diff report).  It then asks
for from_date and to_date (DD/MM/YYYY), writes them into every row, and downloads LIBERTY_UPLOAD_<yyyy-mm>.csv.

Command line
------------
    python liberty_grid_to_config.py [--grid <workbook.xlsx>] [--from-date 01/09/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
(anything left out - the workbook, the dates, the earlier upload - is asked for)

new_rto_list is the name of the geo's group in the portal's RTO master: the sheet's prefix (RTO_PREFIX) + the geo as written in the grid, spaces as
"_" ("WEST BENGAL - 5 R" on a PC/TW sheet -> LIBERTY_PC_TW_APR26_WEST_BENGAL_-_5_R). A geo the master does not have (or spells with other capitals)
is flagged in the remarks column, never mapped to another group (see master\ and check_names).
"""
import argparse
import datetime as dt
import difflib
import math
import os
import re
import sys
import time
import traceback

import numpy as np
import pandas as pd

try:  # only present inside Google Colab
    from google.colab import files as colab_files  # type: ignore
    IN_COLAB = True
except Exception:
    colab_files = None
    IN_COLAB = False

# %% ---------------------------------------------------------------- SETTINGS
PCTW_SHEET = "PC TW_Comp and SAOD"          # TW comprehensive / SAOD (and the PC columns, which are not used)
PCTW_SLAB = "50k-1.5L"                      # volume slab taken from that sheet
CV_LOW_SHEET = "CV <7.5T Comp & SATP"
CV_HIGH_SHEET = "CV >7.5T Comp & SATP"
CV_SLAB = "< 1.5L"                          # volume slab taken from both CV sheets
PC_SATP_SHEET = "PC SATP"
TW_SATP_SHEET = "TW SATP"
# The RTO master holds one family of geo groups per kind of sheet, named <prefix><geo with spaces as "_"> (APR26 = when the groups were
# made, not the grid's month). Change a prefix here only when the master gets new Liberty groups under another one.
RTO_PREFIX = {
    PCTW_SHEET: "LIBERTY_PC_TW_APR26_", TW_SATP_SHEET: "LIBERTY_PC_TW_APR26_", PC_SATP_SHEET: "LIBERTY_PC_TW_APR26_",
    CV_LOW_SHEET: "LIBERTY_GCV_4W_<7.5T_APR26_", CV_HIGH_SHEET: "LIBERTY_GCV_4W>7.5T_APR26_",
}
# Private Car Comprehensive / SAOD are NOT taken from the grid: Pan India deal for the Arham broker
# ("active till further communication"). Change here when the deal changes.
PAN_INDIA_RTO = "ALLINDIA"
PAN_INDIA_PC_COMP = 27.0
PAN_INDIA_PC_SAOD = 25.0

INSURANCE_COMPANY = "LIBERTY GENERAL INSURANCE LTD"
USER_ID = 2966
TARIFF_MAX = 100.01
ROW_ID = 1                                   # the Liberty export carries id = 1 on every row
PO_CUT = 7.0                                 # po_* = pi_* - PO_CUT, never below 0

ALL_FUELS = ["Petrol", "Electric", "Diesel", "CNG", "LPG"]
TW_FUELS = ["Petrol", "Electric"]
EXCEL_EXTS = (".xlsx", ".xlsm", ".xls", ".xlsb")

OUTPUT_COLUMNS = [
    "id", "insurance_company", "insurer_vertical", "product", "sub_product", "policy_type", "fuel_type",
    "make_model_class", "new_vehicle_makes", "new_rto_list", "vehicle_age_min", "vehicle_age_max", "cc_min",
    "cc_max", "sc_min", "sc_max", "pi_od_rate", "pi_tp_rate", "pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5",
    "pi_net_rate", "pi_flat_amount", "pi_vli", "pi_type", "tariff_min", "tariff_max", "is_ncb", "is_cpa",
    "is_zd", "from_date", "to_date", "user_id", "veh_use", "add_tnc", "remarks", "po_type", "po_od_rate",
    "po_tp_rate", "po_net_rate", "po_flat_amount",
]
NUMERIC_COLUMNS = [
    "vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "pi_od_rate", "pi_tp_rate",
    "pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_net_rate", "pi_flat_amount", "pi_vli", "tariff_min",
    "tariff_max", "po_od_rate", "po_tp_rate", "po_net_rate", "po_flat_amount",
]
KEY_COLUMNS = [
    "new_vehicle_makes", "new_rto_list", "product", "sub_product", "policy_type", "fuel_type",
    "vehicle_age_min", "vehicle_age_max", "make_model_class", "is_ncb", "is_cpa", "cc_min", "cc_max", "add_tnc",
]


OUTPUT_FOLDER = "liberty"            # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="liberty", script="liberty")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
ZERO, SKIP = "zero", "skip"        # what a missing column resolves to: rate 0, or no rows at all


class EmptySheet(GridError):
    """A sheet that cannot be used at all (empty, no header, no geo rows): the caller asks for another sheet."""


class Preset:
    """A ready-made choice in a missing-column menu: several columns taken together."""

    def __init__(self, label, keys):
        self.label, self.keys = label, keys


def _text(v):
    return "" if v is None else str(v).replace(" ", " ").replace("​", "").strip()


def _col_letter(idx):
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx + 1)


def read_workbook(path):
    """Open with values only. NOT read-only mode: the grid has thousands of merged cells and only the normal
    mode drops the stale values Excel keeps underneath them."""
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def sheet_rows(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


def age_key(text):
    """'New' -> NEW, '>1 to 5 years' -> 1-5, '>5 - 10 Years' -> 5-10, '>10 Years' -> 10+"""
    t = _text(text).lower()
    if t.startswith("new"):
        return "NEW"
    nums = re.findall(r"\d+", t)
    if len(nums) >= 2:
        return f"{nums[0]}-{nums[1]}"
    if len(nums) == 1:
        return f"{nums[0]}+"
    return t


def same_text(v):
    return _text(v)


def slab_key(s):
    """A slab name without its spaces and capitals: '<1.5L', '< 1.5L' and '< 1.5 l' are the same slab."""
    return re.sub(r"\s+", "", str(s)).lower()


def label_key(key):
    """A column key (group, label) without spaces and capitals, to recognise '7.5-12T' as '7.5 - 12T'."""
    return tuple(None if p is None else re.sub(r"\s+", "", str(p)).lower() for p in key)


class Block:
    """One table of a sheet: geo (and slab) rows x header-labelled columns."""

    def __init__(self, sheet, rows, label_row, geo_col, end_col, has_slab, group_fn, ask):
        self.sheet, self.rows, self.ask, self.geo_col = sheet, rows, ask, geo_col
        self.label_row = label_row
        self.alias, self.slab_used, self.dups = {}, None, {}
        label, group = rows[label_row], (rows[label_row - 1] if label_row > 0 else [])
        # the slab column is found by its header ("Volume Slab" / "GWP Slab"), not by position: some months
        # add SPOC / Zonal Head columns between the geo name and the slab, or between the slab and the rates
        slab_col = None
        if has_slab:
            slab_col = next((j for j in range(geo_col + 1, end_col)
                             if j < len(label) and "slab" in _text(label[j]).lower()), None)
            if slab_col is None:
                slab_col = self._ask_slab_column(label, geo_col, end_col, label_row)
                has_slab = slab_col is not None
        self.has_slab = has_slab
        self.cols, current = {}, None
        for j in range(geo_col + 1, end_col):
            if j == slab_col:
                continue
            g = _text(group[j]) if j < len(group) else ""
            if g and group_fn:
                current = group_fn(g)
            d = _text(label[j]) if j < len(label) else ""
            d = re.sub(r"^\d{1,2}\.\s+", "", d)       # "01. PC < 1000 CC" -> "PC < 1000 CC" (not "2.5 - 3.5T")
            if not d or d.lower() == "x":
                continue
            key = (current if group_fn else None, d)
            if key in self.cols:                       # the same header twice: asked about only if that column is needed
                self.dups.setdefault(key, [self.cols[key]]).append(j)
                continue
            self.cols[key] = j
        self.used = set()
        self.data, self.geos = {}, []
        self.slab_label = {}                     # slab_key -> the text as first written ('<1.5L' and '< 1.5L' are one slab)
        repeated, geo = {}, None
        for r in range(label_row + 1, len(rows)):
            row = rows[r]
            g = _text(row[geo_col]) if geo_col < len(row) else ""
            if g:
                geo = g
            if has_slab:
                s = _text(row[slab_col]) if slab_col < len(row) else ""
                if not s or geo is None:
                    continue
                slab = slab_key(s)
                self.slab_label.setdefault(slab, s)
            else:
                if not g:
                    continue
                slab = None
            if (geo, slab) in self.data:
                repeated.setdefault((geo, slab), [self.data[(geo, slab)][0]]).append(r)
                continue
            self.data[(geo, slab)] = (r, row)
            if geo not in self.geos:
                self.geos.append(geo)
        if repeated:
            self._choose_repeated(repeated)
        if not self.geos:
            raise EmptySheet(f"{sheet}: no geo rows found under the header")
        self.slabs = sorted(self.slab_label.values())

    def _ask_slab_column(self, label, geo_col, end_col, label_row):
        """No header says 'slab': ask which column holds it, or whether the table has none."""
        heads = [(f"{_col_letter(j)}: {_text(label[j])}", j) for j in range(geo_col + 1, min(end_col, len(label)))
                 if _text(label[j])]
        problem = (f"{self.sheet}: no 'Slab' column found in the header row to the right of "
                   f"'{_text(label[geo_col])}' ({_col_letter(geo_col)}{label_row + 1})")
        return self.ask.choose(problem, heads + [("This table has no slab column: use every row", None)],
                               question=f"I can't find the slab column of '{self.sheet}'. Which column holds the slab?",
                               short=f"{self.sheet}: slab column")

    def _choose_repeated(self, repeated):
        """The same geo + slab on more than one row: use the first or the last."""
        (geo, slab), _ = next(iter(repeated.items()))
        slab = self.slab_label.get(slab, slab)
        sample = [f"{g} / {self.slab_label.get(s, s)}" if s else g for g, s in list(repeated)[:3]]
        pick = self.ask.choose(
            f"{self.sheet}: geo '{geo}' slab '{slab}' appears twice",
            [("Use the first row of each repeated geo", "first"), ("Use the last row of each repeated geo", "last")],
            question=f"'{self.sheet}' repeats {len(repeated)} geo/slab combinations (for example {sample}). Which row should I use?",
            short=f"{self.sheet}: repeated rows")
        if pick == "last":
            for k, rs in repeated.items():
                self.data[k] = (rs[-1], self.rows[rs[-1]])

    def geo_rows(self, slab):
        """[(geo, row_idx, row)] for the wanted slab (or every geo when the sheet has no slabs).
        If the sheet has no such slab it asks which one to use; geos that lack the slab are asked about too."""
        key = None
        if self.has_slab and slab is not None:
            key = slab_key(slab)                         # spaces and capitals do not matter: '<1.5L' == '< 1.5L'
            if key not in self.slab_label:
                wanted = slab
                chosen = self.ask.choose(
                    f"{self.sheet}: slab '{wanted}' not found. Slabs in the sheet: {self.slabs}",
                    [(f"Use the slab '{s}'", s) for s in self.slabs],
                    question=f"'{self.sheet}' has no slab '{wanted}'. Which slab should I use?",
                    short=f"{self.sheet}: slab '{wanted}'", memo=("slab", self.sheet, wanted),
                    accept=lambda s: slab_key(s) in self.slab_label)
                key = slab_key(chosen)
            slab = self.slab_label[key]
        else:
            slab = None
        self.slab_used = slab
        lacking = [g for g in self.geos if (g, key) not in self.data] if key is not None else []
        zero_for = set()
        if lacking:
            pick = self.ask.choose(
                f"{self.sheet}: {len(lacking)} geos have no '{slab}' row: {lacking[:5]}",
                [("Leave these geos out of the upload", "skip"), ("Write these geos with rate 0", "zero")],
                question=f"{len(lacking)} geos in '{self.sheet}' have no '{slab}' row (for example {lacking[:4]}). What should I do?",
                short=f"{self.sheet}: geos without slab '{slab}'", memo=("lacking", self.sheet, slab, tuple(lacking)))
            if pick == "zero":
                zero_for = set(lacking)
        out = []
        for g in self.geos:
            if (g, key) in self.data:
                out.append((g, *self.data[(g, key)]))
            elif g in zero_for:
                out.append((g, -1, None))               # no row: every rate of this geo is 0
        return out

    def precheck(self, keys, what):
        """If most of the columns expected here are missing the sheet is probably the wrong one (or the layout
        changed): ask once instead of once per column."""
        have = {label_key(k) for k in self.cols}
        missing = [k for k in keys if k not in self.cols and k not in self.alias and label_key(k) not in have]
        if len(missing) < 4 or len(missing) < 0.5 * len(keys):
            return
        names = [key_text(k) for k in missing]
        pick = self.ask.choose(
            f"{self.sheet}: {len(missing)} of the {len(keys)} columns expected for {what} were not found in the header rows: {names}",
            [("Stop - this is probably the wrong sheet or file", "stop"),
             ("Ask me about each missing column, one by one", "each"),
             ("The grid has none of them: write all those rows with rate 0", ZERO),
             ("The grid has none of them: leave all those rows out of the upload", SKIP)],
            question=f"{len(missing)} of the {len(keys)} columns I expect in '{self.sheet}' for {what} are missing "
                     f"(for example {names[:3]}). That usually means the wrong sheet or a changed layout, not "
                     f"{len(missing)} separate changes. What should I do?",
            short=f"{self.sheet}: {len(missing)} missing columns")
        if pick == "stop":
            raise GridError(f"stopped by you - '{self.sheet}' does not look like the expected sheet")
        if pick in (ZERO, SKIP):
            for k in missing:
                self.alias[k] = pick

    def _resolve(self, key, bands=None, preset=None):
        """Column index for a wanted (group, label) key. If that header is not in the sheet it asks what to do:
        use another column, write the rows with rate 0 (ZERO), or leave the rows out (SKIP).
        With `bands` ({column label: band}) it also lets you pick several columns at once (3,4,5); the rows are
        then written once per chosen column, each keeping that column's own band, and the answer is
        [(key, column index), ...].  `preset` is one ready-made multi-column choice added to the menu."""
        if key in self.alias:
            return self.alias[key]
        if key in self.cols:
            if key in self.dups:
                self.alias[key] = self.ask.choose(
                    f"{self.sheet}: column {key} appears twice in the header rows",
                    [(f"Use column {_col_letter(c)}", c) for c in self.dups[key]],
                    question=f"'{self.sheet}' has {len(self.dups[key])} columns headed '{key_text(key)}'. Which one holds the rates?",
                    short=f"{self.sheet}: column '{key_text(key)}'", memo=("dupcol", self.sheet, key))
            else:
                self.alias[key] = self.cols[key]
            self.used.add(key)
            return self.alias[key]
        same = [k for k in self.cols if label_key(k) == label_key(key)]
        if len(same) == 1:                           # the same header spelled with other spaces / capitals
            self.used.add(same[0])
            self.alias[key] = self.cols[same[0]]
            return self.alias[key]
        name = key_text(key)
        problem = f"{self.sheet}: column {key} not found in the header rows. Available: {sorted(self.cols, key=str)}"
        closest = sorted(self.cols, key=lambda k: -difflib.SequenceMatcher(None, key_text(k).lower(), name.lower()).ratio())[:4]
        options = [(f"Use the column '{key_text(k)}' ({_col_letter(self.cols[k])})", k) for k in closest]
        if preset and all(k in self.cols for k in preset.keys):
            options.append((f"{preset.label} ({', '.join(_col_letter(self.cols[k]) for k in preset.keys)})", preset))
        if self.cols:
            options.append(("Show me every column of this table, I will pick one", "list"))
        options += [("The grid has no such column: write these rows with rate 0", ZERO),
                    ("The grid has no such column: leave these rows out of the upload", SKIP)]
        multi = bands is not None

        def check(vals):
            if len(vals) == 1:
                return
            if any(not isinstance(v, tuple) for v in vals):
                raise ValueError("'Show me every column', rate 0, leave out and the ready-made choice can only be picked on their own.")
            unknown = [key_text(v) for v in vals if v[-1] not in bands]
            if unknown:
                raise ValueError(f"I don't know the band (cc range) of {unknown}, so they can't be combined - pick other columns.")

        question = f"'{self.sheet}' has no column '{name}'. What should I do?"
        if multi:
            question += " (You can pick several columns, e.g. 3,4,5: the rows are then written once per column, each keeping that column's own band.)"
        picks = self.ask.choose(problem, options, question=question, multi=multi, check=check, record=False)
        picks = picks if multi else [picks]
        label = self.ask.last_label
        if picks == ["list"]:
            every = sorted(self.cols, key=lambda k: self.cols[k])
            picks = self.ask.choose(problem, [(f"{_col_letter(self.cols[k])}: {key_text(k)}", k) for k in every],
                                    question=f"Which column of '{self.sheet}' holds '{name}'?"
                                             + (" (several are fine, e.g. 3,4,5)" if multi else ""),
                                    multi=multi, check=check, record=False)
            picks = picks if multi else [picks]
            label = None
        first = picks[0]
        if first in (ZERO, SKIP):
            self.alias[key] = first
        else:
            keys = list(first.keys) if isinstance(first, Preset) else picks
            self.used.update(keys)
            self.alias[key] = self.cols[keys[0]] if len(keys) == 1 else [(k, self.cols[k]) for k in keys]
            named = [f"'{key_text(k)}' ({_col_letter(self.cols[k])})" for k in keys]
            label = ("Use the column " + named[0] if len(keys) == 1 else
                     "Use the columns " + ", ".join(named) + " - one set of rows per column, each keeping its own band")
        self.ask.decide(f"{self.sheet}: column '{name}' -> {label}")
        return self.alias[key]

    def available(self, key):
        """False when the column is missing and you chose to leave its rows out."""
        return self._resolve(key) != SKIP

    def cell(self, row_idx, row, j, allow_na=False):
        """The rate (x100) in column index j of one row; 0 for a column you chose to write at rate 0, or a geo that
        has no row. Rates in these grids are fractions (0.25 = 25%); anything else is asked about."""
        if j == ZERO or row is None:
            return 0.0
        v = row[j] if j < len(row) else None
        kind, x = read_number(
            self.ask, f"{self.sheet}!{_col_letter(j)}{row_idx + 1}", v, "fraction",
            "a number or NA" if allow_na else "a number",
            zero_words=("NA", "BLOCK") if allow_na else (), blank_zero=allow_na)
        return round(x * 100, 4) if kind == "num" else 0.0

    def value(self, row_idx, row, key, allow_na=False):
        j = self._resolve(key)
        if j == SKIP or isinstance(j, list):
            raise GridError(f"{self.sheet}: column {key} was left out or spread over several columns - "
                            f"call available() / sources() first")
        return self.cell(row_idx, row, j, allow_na)

    def sources(self, key, bands, preset=None):
        """[(band, column index)] to write rows from: [(None, j)] when the column is there (or you chose one other
        column), one entry per chosen column - with that column's own band - when you chose several, [] if left out."""
        j = self._resolve(key, bands, preset)
        if j == SKIP:
            return []
        if isinstance(j, list):
            return [(bands[k[-1]], col) for k, col in j]
        return [(None, j)]


def _blocks(wb, sheet, label_text, has_slab, group_fn, ask):
    """The Blocks of one sheet: find the header row (first cell starts with label_text) and make one Block per
    'Geo Segment' column. Raises EmptySheet if the sheet cannot be used at all."""
    rows = sheet_rows(wb, sheet)
    if not any(_text(c) for r in rows for c in r):
        raise EmptySheet(f"{sheet}: the sheet is empty")

    def geo_header(v):      # 'Geo Segment', 'Geo_Segment', 'Geo_Segment_2025' all count
        return re.sub(r"[\s_]+", " ", _text(v)).lower()

    want = geo_header(label_text)
    label_row = next((i for i, r in enumerate(rows) if r and any(geo_header(c).startswith(want) for c in r)), None)      # the 'Geo Segment' header in any column
    if label_row is None:
        def header_row(a):
            n = row_number(a, len(rows))
            if not (rows[n - 1] and _text(rows[n - 1][0])):
                raise ValueError(f"Row {n} has nothing in column A - type the row that holds the header title.")
            return n
        label_row = ask.text(
            f"{sheet}: header row starting with '{label_text}' not found",
            question=f"I can't find the header row of '{sheet}' (the row whose first cell starts with '{label_text}'). "
                     f"Type its row number, as shown in Excel:",
            validate=header_row) - 1
        want = geo_header(rows[label_row][0])
        ask.decide(f"{sheet}: header row -> row {label_row + 1}")
    starts = [j for j, c in enumerate(rows[label_row]) if geo_header(c).startswith(want)]
    width = max(len(r) for r in rows)
    return [Block(sheet, rows, label_row, s, (starts[i + 1] if i + 1 < len(starts) else width), has_slab, group_fn, ask)
            for i, s in enumerate(starts)]


def sheet_by_columns(wb, label_text, has_slab, group_fn, expect, skip=(), wanted=""):
    """The ONE visible sheet whose columns are the `expect`ed (group, label) keys - at least 80% of them, and clearly more than any other sheet - or None.  Sheets that have the columns equally well
    (the two CV sheets: the tonnage is only in the name) are told apart by `wanted`, the name the settings expect: the one sheet whose name still says it ('CV <7.5T Comp & SATP v2').
    Nothing is asked: a sheet that cannot be read without a question is not a candidate."""
    scored = []
    for n in wb.sheetnames:
        if n in skip or getattr(wb[n], "sheet_state", "visible") != "visible":
            continue
        try:
            found = _blocks(wb, n, label_text, has_slab, group_fn, Asker(interactive=False))
        except GridError:
            continue
        have = {label_key(k) for b in found for k in b.cols}
        scored.append((sum(1 for k in expect if label_key(k) in have) / len(expect), n))
    scored.sort(reverse=True)
    if not scored or scored[0][0] < 0.8:
        return None
    best = scored[0][0]
    top = [n for sc, n in scored if sc >= best - 0.01]
    others = [sc for sc, n in scored if sc < best - 0.01]
    if others and others[0] > best - 0.3:                    # another sheet has the columns almost as well
        return None
    if len(top) == 1:
        return top[0]
    key = _name_key(wanted)
    named = [n for n in top if key and len(_name_key(n)) >= 3 and (key in _name_key(n) or _name_key(n) in key)]
    return named[0] if len(named) == 1 else None


def blocks_of(wb, sheet, label_text, has_slab, group_fn, ask, what="", expect=None):
    """The Blocks of the sheet called `sheet` (or, when no sheet has that name and `expect` lists the columns it should have, the one sheet that has them). If it is missing, or turns out to be
    unusable (empty, no geo rows), it asks which other sheet to use. Returns None when you chose to leave that part out."""
    skip = []
    while True:
        name = None
        if expect and sheet not in wb.sheetnames and not any(_name_key(n) == _name_key(sheet) for n in wb.sheetnames if n not in skip):
            name = sheet_by_columns(wb, label_text, has_slab, group_fn, expect, skip, sheet)
            if name is not None:
                ask.decide(f"{what or sheet}: the sheet '{name}' is used - its columns are those of '{sheet}', which is not a sheet of this workbook")
        if name is None:
            name = resolve_sheet(wb.sheetnames, sheet, ask, optional=True, what=what, skip=skip)
        if name is None:
            return None
        try:
            return _blocks(wb, name, label_text, has_slab, group_fn, ask)
        except EmptySheet as e:
            pick = ask.choose(str(e), [("Choose a different sheet", "other"), ("Leave this part out of the upload", None)],
                              question=f"The sheet '{name}' can't be used ({str(e).split(': ', 1)[-1]}). What should I do?",
                              short=f"sheet '{name}' unusable")
            if pick is None:
                return None
            skip.append(name)


# %% ---------------------------------------------------------------- SEGMENTS
# Age bands of the CV sheets: (grid age key, vehicle_age_min/max for comprehensive, for STP, add_tnc)
CV_AGES = [
    ("NEW", (0, 1.01), (0, 1.01), "New"),
    ("1-5", (1.01, 5.01), (1.01, 5.01), ""),
    ("5-10", (5.01, 10.01), (5.01, 10.01), ""),
    ("10+", (10.01, 15.01), None, ""),          # STP age max differs per sheet, see CV_SHEETS
]
CV_LOW_COLS = [  # (grid column label, make, product, make_model_class, cc range)
    ("Upto 2.5T", "GCV_4W_ALL", "GCV 4W", "NA", (0, 2500.01)),
    ("2.5 - 3.5T", "GCV_4W_ALL", "GCV 4W", "NA", (2500.01, 3500.01)),
    ("3.5 - 7.5T", "GCV_4W_ALL", "GCV 4W", "NA", (3500.01, 7500.01)),
    ("PCV 3W", "PCV_3W_ALL", "PCV 3W", "Passenger Carrying Rickshaw", (0, 99999)),
    ("GCV 3W", "GCV_3W_ALL", "GCV 3W", "Goods Carrying Rickshaw", (0, 99999)),
]
CV_HIGH_COLS = [
    ("7.5 - 12T", "GCV_4W_ALL", "GCV 4W", "NA", (7500.01, 12000.01)),
    ("12 - 20T", "GCV_4W_ALL", "GCV 4W", "NA", (12000.01, 20000.01)),
    ("20 - 40T", "GCV_4W_ALL", "GCV 4W", "NA", (20000.01, 43500.01)),    # HCV3 allowed up to 43.5T (grid note)
    ("Tractor", "MISCD_ALL", "MISCD", "MISCD-Tractor", (0, 99999)),
]
# (sheet, comprehensive columns, STP columns, STP age max for the ">10 years" band)
CV_SHEETS = [
    (CV_LOW_SHEET, CV_LOW_COLS, CV_LOW_COLS, 20.01),
    (CV_HIGH_SHEET, CV_HIGH_COLS, [c for c in CV_HIGH_COLS if c[0] != "Tractor"], 25.01),
]
TW_COMP = [  # (grid column in the PC/TW sheet, class, make, sub_product, pi_type)
    ("Bike 1+1", "BIKE", "BIKEALL", "1+1", "On Net"),
    ("Scooter 1+1", "SCOOTER", "SCOOTERALL", "1+1", "On Net"),
    ("Bike SAOD", "BIKE", "BIKEALL", "SAOD", "On OD"),
    ("Scooter SAOD", "SCOOTER", "SCOOTERALL", "SAOD", "On OD"),
]
PCTW_NOT_USED = ["PC Comprehensive Petrol", "PC Comprehensive Diesel", "PC SAOD NCB", "PC SAOD Non NCB"]
TW_STP = [  # (group, grid column, class, make, cc range)
    ("Bikes", "< 75 CC", "BIKE", "BIKEALL", (0, 75.01)),
    ("Bikes", ">75-150 CC", "BIKE", "BIKEALL", (75.01, 150.01)),
    ("Bikes", "> 150-350 CC", "BIKE", "BIKEALL", (150.01, 350.01)),
    ("Bikes", "> 350 CC", "BIKE", "BIKEALL", (350.01, 99999)),
    ("Scooter", "< 75 CC", "SCOOTER", "SCOOTERALL", (0, 75.01)),
    ("Scooter", ">75-150 CC", "SCOOTER", "SCOOTERALL", (75.01, 150.01)),
]
PC_CC = [("PC < 1000 CC", (0, 1000.01)), ("PC 1000-1500 CC", (1000.01, 1500.01)), ("PC > 1500 CC", (1500.01, 99999))]
PC_STP_FUELS = [("Petrol", "Petrol"), ("Diesel", "Diesel"), ("CNG", "CNG"), ("LPG", "CNG")]   # (output fuel, grid group)
PC_BANDS = dict(PC_CC)          # grid column label -> cc band: lets a missing Electric column copy several cc columns
EV_LIKE_PETROL = Preset("Electric same as Petrol: use the three Petrol columns, each keeping its cc band",
                        [("Petrol", label) for label, _ in PC_CC])


# %% ---------------------------------------------------------------- BUILD
_CTX = {"sheet": "", "prefix": ""}   # the sheet the rows being built come from (kept in the row as _sheet, dropped before writing) and its RTO group prefix

# Notes in the sheets that are already known not to need action: a disclaimer (the grid simply has no rows for declined
# models and GEOs), a title, or a remark that the grid itself is a ceiling. Every OTHER text above a table is a text rule
# this script does not apply: it is never guessed at - the rows of that sheet get "Manual Review Required: [the note]"
# in the remarks column instead. Add a phrase here once you have decided a note needs no action.
STANDING_STRICT = True      # a standing phrase covers its own words only: a longer note with a number or a word of exception in it is flagged (the shared unknown_notes, 18 Nov 2026)
STANDING_NOTES = [
    "Rates will not be applicable to declined models and GEOs as per UW Guidelines",
    "One grid for PC and TW (Comp & SAOD)",
    "SLABS MENTIONED HERE CANNOT BE EXCEEDED",
    "ADVISED TO OFFER LESSER GRID WHEREVER FEASIBLE",
]


def top_texts(block):
    """The long text cells of the sheet that are not geo names: the notes the insurer wrote on it - above the header row, but also beside and under the tables (the user, 18 Nov 2026:
    'at some places there is some make or other conditions which is not applied, also it is not mentioned anywhere': a note is a note wherever it sits)."""
    geos = {g for g in block.geos}
    out = []
    for row in block.rows:
        for v in row:
            t = _text(v)
            if isinstance(v, str) and len(t) >= 25 and t not in geos and t not in out:
                out.append(t)
    return out


def rto_name(geo):
    """The RTO master's name for a geo of the sheet being built: 'ASSAM - 1 GK' -> 'LIBERTY_PC_TW_APR26_ASSAM_-_1_GK'. Outside a sheet (the Pan India
    rows) the name is used as it is. Nothing is looked up or corrected here - a name the master does not have is flagged on its rows by check_names."""
    return rto_cluster(_CTX["prefix"] + re.sub(r"\s+", "_", str(geo).strip()), geo) if _CTX["prefix"] else geo     # the CSV carries the bare geo (apply_cluster_names)


def _row(geo, make, product, sub, mmc, fuel, age, cc, tnc, pi_type, rate, dates):
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=product, sub_product=sub,
        policy_type="Renew", fuel_type=fuel, make_model_class=mmc, new_vehicle_makes=make, new_rto_list=rto_name(geo),
        vehicle_age_min=age[0], vehicle_age_max=age[1], cc_min=cc[0], cc_max=cc[1], sc_min=0, sc_max=999,
        pi_od_rate=rate if pi_type == "On OD" else 0.0, pi_tp_rate=rate if pi_type == "On TP" else 0.0,
        pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0, pi_net_rate=rate if pi_type == "On Net" else 0.0,
        pi_flat_amount=0, pi_vli=0, pi_type=pi_type, tariff_min=0, tariff_max=TARIFF_MAX, is_ncb="NA", is_cpa="NA",
        is_zd="NA", from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc=tnc, remarks="",
        _sheet=_CTX["sheet"],
    )


def audit_unread(wb, used_blocks, warnings):
    """Everything in the workbook that no reader used (the user, 18 Nov 2026): a whole sheet no table was found on ('Misc D (Ex Tractor)' in the September grid), a hidden sheet, the rows of the
    volume slabs the deal does not use, the Private Car columns of the PC / TW sheet (the Pan India deal replaces them).  -> the review sheet 'Unread parts' and one warning per unread sheet."""
    read = {b.sheet for b, _ in used_blocks}
    for name in wb.sheetnames:
        rows = sheet_rows(wb, name)
        if getattr(wb[name], "sheet_state", "visible") != "visible":
            unread_sheet(name, rows, "left out on purpose", "a hidden sheet (an older version of the grid): never read")
        elif name not in read:
            unread_sheet(name, rows, "NOT READ", "no table of this script was found on this sheet: nothing from it is in the upload", warnings)
    for block, ignored in used_blocks:
        if ignored:
            cols = [j for key, j in block.cols.items() if key[-1] in ignored]
            n = sum(1 for _, (_, row) in block.data.items() for j in cols if j < len(row) and row[j] not in (None, ""))
            if n:
                note_unread(block.sheet, "columns " + ", ".join(_col_letter(j) for j in cols), "; ".join(ignored), n, "left out on purpose",
                            f"Private Car Comprehensive / SAOD is the Pan India deal ({PAN_INDIA_PC_COMP:g} / {PAN_INDIA_PC_SAOD:g} on {PAN_INDIA_RTO}, a setting), not the rates of the grid")
        if block.has_slab and block.slab_used is not None:
            used = slab_key(block.slab_used)
            other = {sk: [(g, r) for (g, k), (r, row) in block.data.items() if k == sk] for sk in {k for (_, k) in block.data} if sk != used}
            for sk, entries in sorted(other.items()):
                n = sum(1 for (g, k), (r, row) in block.data.items() if k == sk for v in row if v not in (None, ""))
                note_unread(block.sheet, f"rows of the volume slab '{block.slab_label.get(sk, sk)}' (the table that starts at column {_col_letter(block.geo_col)})", f"{len(entries)} geos", n, "left out on purpose",
                            f"the deal slab is '{block.slab_used}' ({'PCTW_SLAB' if block.sheet == PCTW_SHEET else 'CV_SLAB'} in the settings): only its rows are written")


def cv_tables(found, ask):
    """(comprehensive table, SATP table) of a CV sheet. The sheet should hold two tables side by side; if it holds
    one, or more than two, ask which is which (None = that table is not there)."""
    if len(found) == 2:
        return found[0], found[1]
    sheet = found[0].sheet
    names = [f"table {i + 1} (starts at column {_col_letter(b.geo_col)})" for i, b in enumerate(found)]
    problem = f"{sheet}: expected two tables side by side (comprehensive and SATP) but found {len(found)}"
    if len(found) == 1:
        pick = ask.choose(problem, [("It is the comprehensive table (there is no SATP table)", "comp"),
                                    ("It is the SATP table (there is no comprehensive table)", "satp")],
                          question=f"'{sheet}' holds only one table. Which one is it?", short=f"{sheet}: single table")
        return (found[0], None) if pick == "comp" else (None, found[0])
    comp = ask.choose(problem, [(n, b) for n, b in zip(names, found)] + [("There is no comprehensive table", None)],
                      question=f"'{sheet}' holds {len(found)} tables. Which one is the COMPREHENSIVE table?",
                      short=f"{sheet}: comprehensive table")
    rest = [b for b in found if b is not comp]
    satp = ask.choose(problem, [(names[found.index(b)], b) for b in rest] + [("There is no SATP table", None)],
                      question="And which one is the SATP table?", short=f"{sheet}: SATP table")
    return comp, satp


def build(grid_path, from_date, to_date, log=say, ask=None, wb=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the workbook is missing something; without one the run just stops."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if wb is None:
        log(f"Reading {os.path.basename(str(grid_path))} (a big workbook can take a minute)...")
        grid_path, wb = open_file(ask, grid_path, "the Liberty workbook", read_workbook, EXCEL_EXTS)
    log(f"Sheets in the workbook: {wb.sheetnames}")
    warnings, rows, used_blocks, review = [], [], [], ManualReview()

    def sheet_notes(block, configured):
        """Set the sheet the next rows come from (`configured` = its name in the settings, which picks the RTO group prefix; the block may be
        another sheet if the person pointed to one), and flag every text rule on that sheet that is not a standing note."""
        _CTX["sheet"], _CTX["prefix"] = block.sheet, RTO_PREFIX.get(configured, "")
        for text in unknown_notes(top_texts(block), STANDING_NOTES):
            review.flag(text, lambda df, sheet=block.sheet: np.array(df["_sheet"] == sheet, dtype=bool))

    # ---- TW comprehensive (1+1) and SAOD, PC/TW sheet
    found = blocks_of(wb, PCTW_SHEET, "Geo segment", True, None, ask, "the TW comprehensive and SAOD rows", expect=[(None, c[0]) for c in TW_COMP])
    if found:
        pctw = found[0]
        sheet_notes(pctw, PCTW_SHEET)
        used_blocks.append((pctw, PCTW_NOT_USED))
        pctw.precheck([(None, c[0]) for c in TW_COMP], "the TW comprehensive / SAOD rows")
        geo_rows = pctw.geo_rows(PCTW_SLAB)
        log(f"'{pctw.sheet}' slab '{pctw.slab_used}': {len(geo_rows)} geos")
        for col, mmc, make, sub, kind in TW_COMP:
            if not pctw.available((None, col)):
                continue
            for geo, r, row in geo_rows:
                rate = pctw.value(r, row, (None, col))
                for fuel in TW_FUELS:
                    rows.append(_row(geo, make, "TW", sub, mmc, fuel, (0, 99), (0, 99999), "", kind, rate, dates))

    # ---- TW STP
    found = blocks_of(wb, TW_SATP_SHEET, "Geo Segment", False, same_text, ask, "the TW STP rows", expect=[(g, c) for g, c, *_ in TW_STP])
    if found:
        tw = found[0]
        sheet_notes(tw, TW_SATP_SHEET)
        used_blocks.append((tw, []))
        tw.precheck([(g, c) for g, c, *_ in TW_STP], "the TW STP rows")
        geo_rows = tw.geo_rows(None)
        log(f"'{tw.sheet}': {len(geo_rows)} geos")
        for group, col, mmc, make, cc in TW_STP:
            if not tw.available((group, col)):
                continue
            for geo, r, row in geo_rows:
                rate = tw.value(r, row, (group, col), allow_na=True)
                for fuel in TW_FUELS:
                    rows.append(_row(geo, make, "TW", "STP", mmc, fuel, (0, 99), cc, "", "On TP", rate, dates))

    # ---- Private Car STP
    found = blocks_of(wb, PC_SATP_SHEET, "Geo_Segment", False, same_text, ask, "the Private Car STP rows",
                      expect=[(g, label) for _, g in PC_STP_FUELS[:3] for label, _ in PC_CC] + [("EV", "All KWH")])
    if found:
        pc = found[0]
        sheet_notes(pc, PC_SATP_SHEET)
        used_blocks.append((pc, []))
        pc.precheck([(g, label) for _, g in PC_STP_FUELS[:3] for label, _ in PC_CC] + [("EV", "All KWH")],
                    "the Private Car STP rows")
        geo_rows = pc.geo_rows(None)
        log(f"'{pc.sheet}': {len(geo_rows)} geos")
        for geo, r, row in geo_rows:
            for fuel, group in PC_STP_FUELS:
                for label, cc in PC_CC:
                    if pc.available((group, label)):
                        rows.append(_row(geo, "Private_Car_ALL", "Private Car", "STP", "Car", fuel, (0, 99), cc, "", "On TP",
                                         pc.value(r, row, (group, label), allow_na=True), dates))
            # Electric: the EV column; if the grid has none, whatever you chose (e.g. the Petrol cc columns, one row set each)
            for band, col in pc.sources(("EV", "All KWH"), PC_BANDS, EV_LIKE_PETROL):
                rows.append(_row(geo, "Private_Car_ALL", "Private Car", "STP", "Car", "Electric", (0, 99), band or (0, 99999), "", "On TP",
                                 pc.cell(r, row, col, allow_na=True), dates))

    # ---- Private Car Comprehensive / SAOD: Pan India deal from the settings (not in the grid)
    _CTX["sheet"] = _CTX["prefix"] = ""
    for sub, rate in [("1+1", PAN_INDIA_PC_COMP), ("SAOD", PAN_INDIA_PC_SAOD)]:
        for fuel in ALL_FUELS:
            rows.append(_row(PAN_INDIA_RTO, "Private_Car_ALL", "Private Car", sub, "Car", fuel, (0, 99), (0, 99999), "", "On OD", rate, dates))
    log(f"Private Car Comprehensive / SAOD: {PAN_INDIA_RTO} at {PAN_INDIA_PC_COMP:g} / {PAN_INDIA_PC_SAOD:g} (settings, not the grid)")

    # ---- CV sheets: comprehensive block + SATP block on the same sheet
    for sheet, comp_cols, stp_cols, stp_old_max in CV_SHEETS:
        found = blocks_of(wb, sheet, "Geo Segment", True, age_key, ask, f"all the rows of '{sheet}'", expect=[(a[0], c[0]) for a in CV_AGES for c in comp_cols])
        if not found:
            continue
        comp, satp = cv_tables(found, ask)
        sheet_notes(found[0], sheet)
        used_blocks +=[(t, []) for t in (comp, satp) if t is not None]
        comp_rows = satp_rows = []
        if comp is not None:
            comp.precheck([(a[0], c[0]) for a in CV_AGES for c in comp_cols], f"the comprehensive rows of '{comp.sheet}'")
            comp_rows = comp.geo_rows(CV_SLAB)
            log(f"'{comp.sheet}' slab '{comp.slab_used}': {len(comp_rows)} geos (comprehensive)")
        if satp is not None:
            satp.precheck([(a[0], c[0]) for a in CV_AGES for c in stp_cols], f"the STP rows of '{satp.sheet}'")
            satp_rows = satp.geo_rows(CV_SLAB)
            log(f"'{satp.sheet}' slab '{satp.slab_used}': {len(satp_rows)} geos (SATP)")
        for age_k, comp_age, stp_age, tnc in CV_AGES:
            for label, make, product, mmc, cc in comp_cols:
                if comp is None or not comp.available((age_k, label)):
                    continue
                for geo, r, row in comp_rows:
                    rate = comp.value(r, row, (age_k, label))
                    for fuel in ALL_FUELS:
                        rows.append(_row(geo, make, product, "1+1", mmc, fuel, comp_age, cc, tnc, "On Net", rate, dates))
            for label, make, product, mmc, cc in stp_cols:
                if satp is None or not satp.available((age_k, label)):
                    continue
                for geo, r, row in satp_rows:
                    rate = satp.value(r, row, (age_k, label), allow_na=True)
                    for fuel in ALL_FUELS:
                        rows.append(_row(geo, make, product, "STP", mmc, fuel, stp_age or (10.01, stp_old_max), cc, tnc, "On TP", rate, dates))

    audit_unread(wb, used_blocks, warnings)
    # ---- guards against columns the script does not know about
    for block, ignored in used_blocks:
        for key, j in block.cols.items():
            if key in block.used or key[-1] in ignored:
                continue
            has_rate = any(isinstance(row[j], (int, float)) and not isinstance(row[j], bool) and row[j] not in (0, 0.0)
                           for _, (_, row) in block.data.items() if j < len(row))
            if has_rate:
                warnings.append(f"'{block.sheet}' column {key} is not mapped - its rates are NOT in the output")

    if not rows:
        raise GridError("nothing to write - every part of the workbook was left out")
    df = pd.DataFrame(rows)
    df["id"] = ROW_ID
    df["po_type"] = df["pi_type"]
    for pi, po in [("pi_od_rate", "po_od_rate"), ("pi_tp_rate", "po_tp_rate"), ("pi_net_rate", "po_net_rate")]:
        df[po] = np.where(df[pi] > 0, (df[pi] - PO_CUT).clip(lower=0), 0.0)
    df["po_flat_amount"] = 0
    check_names(df, review, load_masters(ask), log)                      # a geo / make group the portal's master lacks is flagged, not guessed
    review.report(df, log)                                               # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


# %% ---------------------------------------------------------------- OUTPUT AND CHECKS
def fmt(x):
    x = round(float(x), 4)
    return str(int(x)) if x == int(x) else repr(x)


def to_csv_frame(df):
    out = df.copy()
    for c in NUMERIC_COLUMNS:
        out[c] = out[c].map(fmt)
    return out


def diff_against_reference(df, ref_path, log=say):
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")

    def cluster_key(name):
        # earlier uploads used e.g. LIBERTY_PC_TW_APR26_WEST_BENGAL_-_5_R; compare on the bare geo name
        n = re.sub(r"^LIBERTY_.*?_[A-Za-z]{3}\d{2}_", "", str(name))
        return n.replace("_", " ").strip().upper()

    def key(d):
        d = d.copy()
        d["new_rto_list"] = d["new_rto_list"].map(cluster_key)
        for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max"):
            d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
        return d[KEY_COLUMNS].astype(str).agg("|".join, axis=1)

    mine["_k"], ref["_k"] = key(mine), key(ref)
    if ref["_k"].duplicated().any():
        log(f"  note: reference has {int(ref['_k'].duplicated().sum())} duplicate keys")
    merged = mine.merge(ref.drop_duplicates("_k"), on="_k", how="outer", suffixes=("", "_ref"), indicator=True)
    only_new = merged[merged["_merge"] == "left_only"]
    only_ref = merged[merged["_merge"] == "right_only"]
    both = merged[merged["_merge"] == "both"]
    changed = pd.Series(False, index=both.index)
    detail = {}
    # new_rto_list is part of the key; dates are compared ignoring "-" vs "/"; id is not compared
    for c in [c for c in OUTPUT_COLUMNS if c not in ("id", "new_rto_list", "remarks") and c in ref.columns]:
        if c in NUMERIC_COLUMNS + ["user_id"]:
            d = (pd.to_numeric(both[c], errors="coerce") - pd.to_numeric(both[c + "_ref"], errors="coerce")).abs() > 1e-6
        elif c in ("from_date", "to_date"):
            d = both[c].astype(str).str.replace("-", "/") != both[c + "_ref"].astype(str).str.replace("-", "/")
        else:
            d = both[c].astype(str) != both[c + "_ref"].astype(str)
        if d.any():
            detail[c] = int(d.sum())
        changed |= d
    log(f"  vs {os.path.basename(ref_path)}: {len(only_new)} new rows, {len(only_ref)} removed rows, "
        f"{int(changed.sum())} rows with changed values (of {len(both)} matching keys)")
    for c, n in detail.items():
        ex = both[both[c].astype(str) != both[c + "_ref"].astype(str)][["_k", c, c + "_ref"]].head(3).values.tolist()
        log(f"    column {c}: {n} differ, e.g. {ex}")
    return len(only_new), len(only_ref), int(changed.sum())


def report(df, warnings, log=say, ask=None):
    """Print what is about to be written; rows that repeat a key keep the lowest payin (resolve_duplicates). Returns the frame to write."""
    ask = ask or Asker()
    df = resolve_duplicates(df, KEY_COLUMNS, ask)
    log(f"\nRows to write: {len(df):,}")
    counts = df.groupby(["product", "sub_product"]).size()
    for (p, s), n in counts.items():
        log(f"  {p:<12} {s:<5} {n:>6,}")
    log(f"Duplicate keys: {int(df.duplicated(KEY_COLUMNS).sum())}")
    floored = {c: int(((df[c.replace('po_', 'pi_')] > 0) & (df[c] == 0)).sum())
               for c in ("po_od_rate", "po_tp_rate", "po_net_rate")}
    log(f"PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {floored}")
    for w in warnings:
        log(f"WARNING: {w}")
    return df


def main(grid_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None):
    ask = ask or Asker()
    df, warnings = build(grid_path, from_date, to_date, log, ask)
    df = report(df, warnings, log, ask)
    diff = compare_safely(ask, diff_against_reference, df, ref_path, log)
    ask.summary(log)
    if ask.interactive:
        notes = []
        if warnings:
            notes.append("some grid columns are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"LIBERTY_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
    log(f"\nWrote {out_path}")
    return out_path


# %% ---------------------------------------------------------------- ENTRY POINTS
def collect_uploads(ask):
    """Colab: upload the files; asks again if nothing usable came up. Returns (workbook, earlier upload or None)."""
    while True:
        uploaded = colab_upload(ask)
        books, csvs, ignored = [], [], []
        for name, data in (uploaded or {}).items():
            try:
                with open(name, "wb") as fh:
                    fh.write(data)
            except OSError as e:
                raise GridError(f"cannot save the uploaded file {name}: {e}")
            low = name.lower()
            (csvs if low.endswith(".csv") else books if low.endswith(EXCEL_EXTS) else ignored).append(name)
        if ignored:
            say(f"Ignored (neither a workbook nor a CSV): {ignored}")
        if books:
            break
        if not ask.confirm("No workbook (.xlsx) came with that upload. Upload again?", True):
            raise GridError("no workbook was uploaded")
    grid = books[0] if len(books) == 1 else ask.choose(
        "more than one workbook was uploaded", [(n, n) for n in books],
        question="You uploaded more than one workbook. Which one is the Liberty grid?", short="workbook")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the Liberty workbook (.xlsx) and, optionally, an earlier upload (.csv) to compare with")
    try:
        grid, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("liberty_grid_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="Liberty branch grid -> Liberty upload CSV")
    ap.add_argument("--grid", help="Liberty workbook (.xlsx) - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xlsx>",
                                  "Path of the Liberty workbook (.xlsx) - you can drag the file into this window:",
                                  exts=EXCEL_EXTS)
        if not os.path.isfile(grid):
            raise GridError(f"workbook not found: {grid}")
        ref = a.ref
        if ref is None and ask.interactive:
            try:
                ref = ask_file(ask, "", "Earlier upload CSV to compare with (path), or press Enter to skip:",
                               exts=(".csv",), blank_ok=True) or None
            except NeedsAnswer:                   # no keyboard: the comparison is optional, just skip it
                ref = None
        if ref and not os.path.isfile(ref):
            say(f"Note: the earlier upload {ref} was not found - skipping the comparison.")
            ref = None
        if a.from_date and a.to_date:
            from_date, to_date = parse_ddmmyyyy(a.from_date), parse_ddmmyyyy(a.to_date)
            if to_date < from_date:
                raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
            if not check_dates(from_date, to_date, ask):
                raise GridError("stopped by you - check the dates")
        elif ask.interactive:
            from_date, to_date = ask_date_range(ask=ask)
        else:
            sys.exit("STOPPED - pass --from-date and --to-date (DD/MM/YYYY); they cannot be asked for here.")
        main(grid, from_date, to_date, a.out, ref, ask=ask)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("liberty_grid_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
