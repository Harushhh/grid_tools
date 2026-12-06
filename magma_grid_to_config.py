"""
Magma grids -> Magma upload CSV
===============================

Builds the rate-config upload file (the same 42 columns as "MAGMA REUPLOAD.csv") from the two
Magma grids circulated every month:

  * Comprehensive grid  (.xlsx)  sheet "< =3 lac"   -> motor rows  (1+1, 1+5, 1+3, SAOD)
  * SATP grid           (.xlsb)  sheet "<=2 Lacs"   -> STP (TP-only) rows

Interactive
-----------
The script checks the grids while it reads them.  Whenever something it needs is missing, unclear or odd - a
sheet or column with a different name, a header row it cannot find, a cluster listed twice or cut off by a blank
row, an empty sheet, a file it cannot open or tell apart, a cell that is not a rate (text, #N/A, a negative
number, 0.635 where 63.5 is expected), dates that look wrong, a file that cannot be written - it stops, asks you
a specific question (type the number of an option, or q to stop, or ? for the details), remembers the answer
and carries on.  When it asks which column to use you can pick several at once - type 3,4,5 or 3-5.
A missing "PCV 3W Electric" column, for example, can take the New and Old columns, so Electric gets their rates
with their age bands.  Every answer is listed at the end of the run, and you confirm before the file is
written.  It never asks you for a rate.  Guideline text in the grids' 'Generic Guidelines' / 'Note' sheets that it
cannot apply and that is not already known to need no action (see STANDING_NOTES) is never guessed at and never
stops the run: the rows of that grid get "Manual Review Required: [the text]" in the remarks column, to be taken up
with Magma.  With --no-prompt (or when there is no keyboard) it asks nothing and
stops with the question as the error message instead.  If something goes wrong that it did not foresee it says
so in one line and saves the technical details to a *_error_*.txt file instead of printing a traceback.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run magma_grid_to_config.py`) and run it.
It asks you to upload the two grids (and, optionally, last month's upload CSV to get a diff report),
works out which file is which, then asks for from_date and to_date (DD/MM/YYYY) - those two values are written
into the from_date and to_date columns of every row - and finally downloads MAGMA_UPLOAD_<yyyy-mm>.csv.

Command line
------------
    python magma_grid_to_config.py [--grid <comprehensive.xlsx>] [--satp <satp.xlsb>] [--from-date 01/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
(anything left out - the two grids, the dates, the earlier upload - is asked for)

new_rto_list is the name of the cluster's group in the portal's RTO master: RTO_PREFIX + the cluster as written under
"UW Cluster/Outgo on" in the Magma grid, spaces as "_" (AP -> MAGMA_APR26_AP, DL NCR -> MAGMA_APR26_DL_NCR). A cluster the master
does not have is flagged in the remarks column, never mapped to another group (see master\ and check_names).

Everything else that changes month to month (sheet names, names of the make groups, the
margin rules) is in the SETTINGS block below.
"""
import argparse
import datetime as dt
import difflib
import math
import os
import re
import subprocess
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
MOTOR_SHEET = "< =3 lac"            # sheet of the comprehensive grid
SATP_SHEET = "<=2 Lacs"             # sheet of the SATP grid
MAKE_ALL_GCV = "GCV_4W_ALL"
MAKE_3718 = "Magma_3718_APR26"      # GCV 20-40T makes allowed up to 43.5T GVW (grid guideline #10)
MAKE_EX_3718 = "Magma_EX_3718_APR26"
INSURANCE_COMPANY = "MAGMA HDI GENERAL INSURANCE CO LTD"
# The RTO master names every Magma cluster group MAGMA_APR26_<cluster> (APR26 = when the groups were made, not the grid's month).
# Change the prefix here only when the master gets new Magma groups under another one.
RTO_PREFIX = "MAGMA_APR26_"
# from_date / to_date are NOT set here: the script asks for them every run (DD/MM/YYYY).
USER_ID = 2966
TARIFF_MAX = 100.01
IRDA_OD_RATE = 15.0                 # grid cell "IRDA" -> On OD at this rate
TW_CPA_CUT = 2.0                    # 2W with CPA: rate - 2 (also IRDA 15 -> 13)
PO_CUT = 7.0                        # po_* = pi_* - PO_CUT, never below 0
WRITE_XLSX = False                  # also write a Config(MAGMA)-layout .xlsx next to the CSV

BASE_TNC = "CPA Premium will not be considered for outgo if less than Rs 450"
ALL_FUELS = ["Petrol", "Electric", "Diesel", "CNG", "LPG"]    # output order of the fuel blocks
NON_ELECTRIC = ["Petrol", "Diesel", "CNG", "LPG"]
PC_DIESEL = ["Diesel"]
PC_NON_DIESEL = ["Petrol", "Electric", "CNG", "LPG"]          # guideline #8: non-diesel = petrol rate
TW_FUELS = ["Petrol", "Electric"]
BIKE_CC = [(0, 75.01), (75.01, 150.01), (150.01, 350.01), (350.01, 99999)]

# Column order of the upload CSV (taken from MAGMA REUPLOAD.csv)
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
# Column order of the Config(MAGMA) tab (optional xlsx output); "" is the blank column after po_flat_amount
CONFIG_LAYOUT = [
    "id", "new_vehicle_makes", "new_rto_list", "insurer_vertical", "insurance_company", "product", "sub_product",
    "policy_type", "fuel_type", "vehicle_age_min", "vehicle_age_max", "make_model_class", "pi_od_rate",
    "pi_tp_rate", "pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_net_rate", "pi_flat_amount", "pi_vli",
    "pi_type", "tariff_min", "tariff_max", "is_ncb", "is_cpa", "cc_min", "cc_max", "is_zd", "from_date",
    "to_date", "user_id", "sc_min", "sc_max", "veh_use", "add_tnc", "remarks", "po_type", "po_od_rate",
    "po_tp_rate", "po_net_rate", "po_flat_amount", "", "retention_od_consideration",
    "retention_tp_consideration", "retention_net_consideration", "retention_flat_amount",
]


OUTPUT_FOLDER = "magma"            # the folder of this insurer under output\ (default_output)
EXCEL_EXTS = (".xlsx", ".xlsm", ".xls", ".xlsb")      # the grid formats the file pickers accept; defined above the grid_core install call, as in the other converters


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="magma", script="magma")


# %% ---------------------------------------------------------------- READING THE GRIDS
ZERO, SKIP = "zero", "skip"        # what a missing column resolves to: rate 0, or no rows at all


class EmptySheet(GridError):
    """A sheet that cannot be used at all (empty, no 'UW Cluster' header or clusters): the caller asks for another sheet."""


def _pip_install(package):
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", package])


def _xlsb_open():
    try:
        from pyxlsb import open_workbook
    except ImportError:
        _pip_install("pyxlsb")
        from pyxlsb import open_workbook
    return open_workbook


def list_sheets(path):
    """Sheet names of an .xlsx or .xlsb file (any error is left to the caller, which asks what to do)."""
    if os.path.splitext(path)[1].lower() == ".xlsb":
        with _xlsb_open()(path) as wb:
            return list(wb.sheets)
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    return names


def read_rows(path, sheet):
    """Return the sheet as a list of rows (lists of raw cell values). Supports .xlsx and .xlsb."""
    if os.path.splitext(path)[1].lower() == ".xlsb":
        with _xlsb_open()(path) as wb:
            if sheet not in wb.sheets:
                raise GridError(f"{os.path.basename(path)}: sheet '{sheet}' not found. Sheets: {wb.sheets}")
            with wb.get_sheet(sheet) as sh:
                return [[c.v for c in row] for row in sh.rows()]
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if sheet not in wb.sheetnames:
        raise GridError(f"{os.path.basename(path)}: sheet '{sheet}' not found. Sheets: {wb.sheetnames}")
    return [list(r) for r in wb[sheet].iter_rows(values_only=True)]


SLAB_RX = re.compile(r"(<\s*=|=\s*<|<|>\s*=|=\s*>|>|up\s*to|upto|below|under|above|over)\s*(\d+(?:\.\d+)?)", re.I)


def slab_of(name):
    """The premium slab (in lakhs) a sheet name says: '< =3 lac' -> (0, 3.0); '>3 to <=5' -> (3.0, 5.0); '> 8 lac' -> (8.0, None); None when the name says no slab.
    A sheet called '<=3 Lacs v2' or 'Upto 3 lakh' is the same slab as '< =3 lac'."""
    lo, hi = None, None
    for op, num in SLAB_RX.findall(str(name)):
        o, v = re.sub(r"\s+", "", op).lower(), float(num)
        if o.startswith(("<", "=<", "upto", "below", "under")):
            hi = v if hi is None else min(hi, v)
        else:
            lo = v if lo is None else max(lo, v)
    return None if (lo is None and hi is None) else (lo or 0.0, hi)


def slab_sheet(names, wanted, skip=()):
    """The ONE sheet whose name says the slab of `wanted` when no sheet carries the usual name (spelling, spaces, capitals and extra words ignored); None otherwise"""
    if wanted in names or any(_name_key(n) == _name_key(wanted) for n in names):
        return None
    want = slab_of(wanted)
    hits = [n for n in names if n not in skip and want is not None and slab_of(n) == want]
    return hits[0] if len(hits) == 1 else None


def load_table(path, wanted, use_biz_label, ask, what):
    """(path, Table) for the sheet called `wanted`. Asks which file to use if it will not open, which sheet if
    it is missing, and what to do if the sheet turns out to be unusable. (path, None) if you chose to leave it out."""
    skip = []
    while True:
        path, names = open_file(ask, path, what, list_sheets, EXCEL_EXTS)
        sheet = slab_sheet(names, wanted, skip)
        if sheet is not None:
            ask.decide(f"{what}: the sheet '{sheet}' is the premium slab of '{wanted}' (the name is spelled differently)")
        else:
            sheet = resolve_sheet(names, wanted, ask, optional=True, what=what, skip=skip)
        if sheet is None:
            return path, None
        path, rows = open_file(ask, path, what, lambda p, s=sheet: read_rows(p, s), EXCEL_EXTS)
        try:
            return path, Table(rows, sheet, use_biz_label, ask)
        except EmptySheet as e:
            pick = ask.choose(str(e), [("Choose a different sheet", "other"), ("Leave this part out of the upload", None)],
                              question=f"The sheet '{sheet}' can't be used ({str(e).split(': ', 1)[-1]}). What should I do?",
                              short=f"sheet '{sheet}' unusable")
            if pick is None:
                return path, None
            skip.append(sheet)


def guess_role(path):
    """'grid' (comprehensive), 'satp' or None - from the sheets inside the file, then from its name."""
    try:
        keys = {_name_key(n) for n in list_sheets(path)}
    except Exception:
        keys = set()
    slabs = {slab_of(n) for n in list_sheets(path)} if keys else set()
    has_motor = _name_key(MOTOR_SHEET) in keys or slab_of(MOTOR_SHEET) in slabs
    has_satp = _name_key(SATP_SHEET) in keys or slab_of(SATP_SHEET) in slabs
    named_satp = "satp" in os.path.basename(path).lower()
    if has_motor and not named_satp:
        return "grid"
    if has_satp or named_satp:
        return "satp"
    return "grid" if has_motor else None


def assign_files(paths, ask):
    """(comprehensive grid, SATP grid) out of the two files given; asks when it cannot tell which is which."""
    if len(paths) != 2:
        raise GridError(f"Need exactly two grid files (the comprehensive grid and the SATP grid) but got "
                        f"{len(paths)}: {[os.path.basename(p) for p in paths]}")
    roles = [guess_role(p) for p in paths]
    if sorted(map(str, roles)) == ["grid", "satp"]:
        return paths[roles.index("grid")], paths[roles.index("satp")]
    for known, other in (("grid", "satp"), ("satp", "grid")):
        if roles.count(known) == 1 and roles.count(other) == 0:
            mine = paths[roles.index(known)]
            rest = paths[1 - roles.index(known)]
            return (mine, rest) if known == "grid" else (rest, mine)
    grid = ask.choose("cannot tell which file is the comprehensive grid and which is the SATP grid",
                      [(os.path.basename(p), p) for p in paths],
                      question="I can't tell the two files apart. Which one is the COMPREHENSIVE grid? "
                               "(the other one is the SATP grid)",
                      short="comprehensive grid")
    return grid, paths[1 - paths.index(grid)]


def _text(v):
    return "" if v is None else str(v).replace(" ", " ").replace("​", "").strip()


def _col_letter(idx):
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx + 1)


def label_key(key):
    """A column label (or a (row 2, row 3) pair of them) without spaces and capitals, so '<75cc' matches '< 75 cc'."""
    strip = lambda p: re.sub(r"\s+", "", str(p)).lower()
    return tuple(strip(p) for p in key) if isinstance(key, tuple) else strip(key)


def find_uw_header(rows):
    """(row, column) of the first cell that starts with 'UW Cluster' (spaces and capitals ignored) wherever it sits, else (None, 0)"""
    for i, r in enumerate(rows):
        for j, c in enumerate(r or []):
            if isinstance(c, str) and re.sub(r"\s+", "", c).upper().startswith("UWCLUSTER"):
                return i, j
    return None, 0


class Table:
    """A grid sheet: header labels -> column index, plus the cluster rows underneath.  The sheet is read from the column of its 'UW Cluster' cell on (columns or rows added left of / above the table change nothing)."""

    def __init__(self, rows, sheet, use_biz_label, ask=None):
        self.rows, self.sheet, self.ask, self.col0 = rows, sheet, ask or Asker(), 0
        self.alias = {}
        if len(rows) < 4 or not any(_text(c) for r in rows for c in r):
            raise EmptySheet(f"{sheet}: the sheet is empty or too short to hold a grid")
        uw, c0 = find_uw_header(rows)
        if uw is not None and c0 and uw >= 2:
            self.rows = rows = [list(r)[c0:] if r else r for r in rows]
            self.col0 = c0
        if uw is None or uw < 2:
            def header_row(a):
                n = row_number(a, len(rows), first=3)
                if not (rows[n - 1] and _text(rows[n - 1][0])):
                    raise ValueError(f"Row {n} has nothing in column A - type the row that holds the 'UW Cluster' title.")
                return n
            uw = self.ask.text(
                f"{sheet}: could not find the 'UW Cluster' header row",
                question=f"I can't find the 'UW Cluster' header row in '{sheet}'. Type its row number, as shown in Excel:",
                validate=header_row) - 1
            self.ask.decide(f"{sheet}: 'UW Cluster' header row -> row {uw + 1}")
        biz, budget = rows[uw - 2], rows[uw - 1]
        self.labels = {}
        for j in range(1, max(len(biz), len(budget))):
            b = _text(biz[j]) if j < len(biz) else ""
            d = _text(budget[j]) if j < len(budget) else ""
            if not (b or d):
                continue
            key = (b, d) if use_biz_label else d
            self.labels.setdefault(key, []).append(j)
        self.clusters = []
        i = uw + 1
        while i < len(rows) and rows[i] and _text(rows[i][0]):
            self.clusters.append((_text(rows[i][0]), i))
            i += 1
        if not self.clusters:
            raise EmptySheet(f"{sheet}: no cluster rows found under the 'UW Cluster' header")
        self._rows_after_gap(i)
        self._rows_without_rates()
        names = [c for c, _ in self.clusters]
        dups = sorted({n for n in names if names.count(n) > 1})
        if dups:
            keep = self.ask.choose(
                f"{sheet}: duplicate cluster names",
                [("Use the first row of each repeated cluster", "first"), ("Use the last row of each repeated cluster", "last")],
                question=f"'{sheet}' lists these clusters more than once: {dups}. Which row should I use?",
                short=f"{sheet}: repeated clusters {dups}")
            chosen = {}
            for n, i in self.clusters:
                if keep == "last" or n not in chosen:
                    chosen[n] = i
            self.clusters = sorted(chosen.items(), key=lambda kv: kv[1])
        self.used = set()

    def _label_cols(self):
        return sorted({c for cs in self.labels.values() for c in cs})

    def _continues(self, first_blank):
        """The rows after a blank row that go on with the cluster list: the names (column A) continue in alphabetical order after the last cluster, as the list above them does; the first
        row that does not (a note, a lower name) ends it.  [] unless the list so far is alphabetical (nothing else is read as a continuation)."""
        before = [n for n, _ in self.clusters]
        if len(before) < 2 or [n.upper() for n in before] != sorted(n.upper() for n in before):
            return []
        out, prev = [], before[-1].upper()
        for i in range(first_blank, len(self.rows)):
            n = _text(self.rows[i][0]) if self.rows[i] else ""
            if not n:
                continue
            if len(n) > 20 or n.upper() < prev or n in before:
                break
            out.append((n, i))
            prev = n.upper()
        return out

    def _rows_after_gap(self, first_blank):
        """The cluster list ends at the first row with nothing in column A. If more rows with rates follow a gap,
        they may be clusters that were cut off: ask (unless the list simply goes on in alphabetical order)."""
        more = self._continues(first_blank)
        if more:
            self.clusters += more
            self.ask.decide(f"{self.sheet}: {len(more)} cluster rows follow a blank row inside the cluster list (it goes on in alphabetical order): read as clusters")
            first_blank = more[-1][1] + 1
        cols = self._label_cols()
        later = [(_text(r[0]), i) for i, r in enumerate(self.rows[first_blank:], first_blank)
                 if r and _text(r[0]) and any(_is_number(self.raw(i, c)) for c in cols)]
        if not later:
            return
        names = [n for n, _ in later]
        pick = self.ask.choose(
            f"{self.sheet}: {len(later)} more rows with rates follow a blank row below the cluster list: {names[:5]}",
            [("Include them as clusters", "include"), ("Ignore them (notes, or another table)", "ignore")],
            question=f"After a blank row under the cluster list of '{self.sheet}' there are {len(later)} more rows with "
                     f"rates (for example {names[:4]}). Are they clusters too?",
            short=f"{self.sheet}: rows after the blank row")
        if pick == "include":
            self.clusters += later

    def _rows_without_rates(self):
        """Cluster rows whose rate cells are all empty are probably notes, not clusters: ask."""
        cols = self._label_cols()
        empty = [(n, i) for n, i in self.clusters if not any(_text(self.raw(i, c)) for c in cols)]
        if not empty:
            return
        names = [n for n, _ in empty]
        pick = self.ask.choose(
            f"{self.sheet}: {len(empty)} cluster rows have no rates at all: {names[:5]}",
            [("Ignore these rows (they are notes, not clusters)", "ignore"), ("Keep them as clusters", "keep")],
            question=f"{len(empty)} rows in the cluster list of '{self.sheet}' have a name but no rates at all "
                     f"(for example {[n[:40] for n in names[:3]]}). Are they clusters?",
            short=f"{self.sheet}: rows without rates")
        if pick == "ignore":
            gone = {i for _, i in empty}
            self.clusters = [(n, i) for n, i in self.clusters if i not in gone]
            if not self.clusters:
                raise EmptySheet(f"{self.sheet}: no cluster rows with rates found under the 'UW Cluster' header")

    def precheck(self, keys, what):
        """If most of the columns expected here are missing the sheet is probably the wrong one (or the layout
        changed): ask once instead of once per column."""
        have = {label_key(k) for k in self.labels}
        missing = [k for k in keys if k not in self.labels and k not in self.alias and label_key(k) not in have]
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

    def col(self, key, mirror=None):
        """Column index for a wanted header label. If it is not there (or appears twice) it asks what to do;
        returns ZERO (write the rows with rate 0) or SKIP (leave the rows out) when you chose that.
        With `mirror` ({column label: segment}) it also lets you pick several columns at once (3,4,5); the answer is
        then [(label, column index), ...] and the rows are written once per chosen column with that column's
        own segment bands (see expand_mirrored)."""
        if key in self.alias:
            return self.alias[key]
        cols, actual = self.labels.get(key), key
        if not cols:                                  # the same header spelled with other spaces / capitals
            same = [k for k in self.labels if label_key(k) == label_key(key)]
            if len(same) == 1:
                actual = same[0]
                cols = self.labels[actual]
        if cols and len(cols) > 1:
            j = self.ask.choose(
                f"{self.sheet}: column {key} appears {len(cols)} times in the header rows",
                [(f"Use column {self._letter(c)}", c) for c in cols],
                question=f"'{self.sheet}' has {len(cols)} columns headed '{key_text(key)}'. Which one holds the rates?",
                short=f"{self.sheet}: column '{key_text(key)}'", memo=("dupcol", self.sheet, key))
            cols = [j]
        if cols:
            self.used.add(actual)
            self.alias[key] = cols[0]
            return cols[0]
        name = key_text(key)
        problem = f"{self.sheet}: column {key} not found in the header rows. Available: {sorted(self.labels, key=str)}"
        single = [k for k, c in self.labels.items() if len(c) == 1]
        closest = sorted(single, key=lambda k: -difflib.SequenceMatcher(None, key_text(k).lower(), name.lower()).ratio())[:4]
        options = [(f"Use the column '{key_text(k)}' ({self._letter(self.labels[k][0])})", k) for k in closest]
        if single:
            options.append(("Show me every column of this table, I will pick one", "list"))
        options += [("The grid has no such column: write these rows with rate 0", ZERO),
                    ("The grid has no such column: leave these rows out of the upload", SKIP)]
        multi = mirror is not None

        def check(vals):
            if len(vals) == 1:
                return
            if any(v in (ZERO, SKIP, "list") for v in vals):
                raise ValueError("'Show me every column', rate 0 and leave out can only be picked on their own.")
            unknown = [key_text(v) for v in vals if v not in mirror]
            if unknown:
                raise ValueError(f"I don't know the age / cc bands of {unknown}, so they can't be combined - pick other columns.")

        question = f"'{self.sheet}' has no column '{name}'. What should I do?"
        if multi:
            question += (" (You can pick several columns, e.g. 3,4,5: the rows are then written once per column, "
                         "each keeping that column's own age / cc bands.)")
        picks = self.ask.choose(problem, options, question=question, multi=multi, check=check, record=False)
        picks = picks if multi else [picks]
        label = self.ask.last_label
        if picks == ["list"]:
            every = sorted(single, key=lambda k: self.labels[k][0])
            picks = self.ask.choose(problem, [(f"{self._letter(self.labels[k][0])}: {key_text(k)}", k) for k in every],
                                    question=f"Which column of '{self.sheet}' holds '{name}'?"
                                             + (" (several are fine, e.g. 3,4,5)" if multi else ""),
                                    multi=multi, check=check, record=False)
            picks = picks if multi else [picks]
            label = None
        if picks[0] in (ZERO, SKIP):
            self.alias[key] = picks[0]
        else:
            self.used.update(picks)
            self.alias[key] = self.labels[picks[0]][0] if len(picks) == 1 else [(k, self.labels[k][0]) for k in picks]
            named = [f"'{key_text(k)}' ({self._letter(self.labels[k][0])})" for k in picks]
            label = ("Use the column " + named[0] if len(picks) == 1 else
                     "Use the columns " + ", ".join(named) + " - one set of rows per column, each keeping its own bands")
        self.ask.decide(f"{self.sheet}: column '{name}' -> {label}")
        return self.alias[key]

    def raw(self, row_idx, col_idx):
        r = self.rows[row_idx]
        return r[col_idx] if col_idx < len(r) else None

    def _letter(self, col_idx):
        return _col_letter(col_idx + self.col0)

    def addr(self, row_idx, col_idx):
        return f"{self.sheet}!{self._letter(col_idx)}{row_idx + 1}"

    def unused_labels(self):
        return [k for k in self.labels if k not in self.used]


def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def motor_value(table, row_idx, col_idx):
    """Number -> float (percent: 63.5 means 63.5%), 'IRDA' -> None. Anything else is asked about (or stops the run)."""
    if col_idx == ZERO:
        return 0.0
    kind, x = read_number(table.ask, table.addr(row_idx, col_idx), table.raw(row_idx, col_idx), "percent",
                          "a number or IRDA", specials=("IRDA",))
    return None if kind == "special" else x


def satp_value(table, row_idx, col_idx):
    """Number -> float, 'Block' / empty -> 0. Anything else is asked about (or stops the run)."""
    if col_idx == ZERO:
        return 0.0
    return read_number(table.ask, table.addr(row_idx, col_idx), table.raw(row_idx, col_idx), "percent",
                       "a number or Block", zero_words=("BLOCK",), blank_zero=True)[1]


# %% ---------------------------------------------------------------- SEGMENT TABLES
def motor_segments():
    """One entry per grid column (and fuel/age/cc split). label = (row-2 text, row-3 text) of the grid."""
    S = []

    def add(label, make, product, sub, pol, mmc, fuels, age, cc, kind="net", ncb="NA", cpa="NA", tnc=BASE_TNC, tw=False):
        S.append(dict(label=label, make=make, product=product, sub=sub, pol=pol, mmc=mmc, fuels=fuels, age=age,
                      cc=cc, kind=kind, ncb=ncb, cpa=cpa, tnc=tnc, tw=tw))

    # GCV 4W (GVW in kg in cc_min/cc_max)
    for label, age, cc in [
        (("GCV <=2.5 T", "GCV <=2.5 T"), (0, 99), (0, 2500.01)),
        (("GCV 2.5 T - 2.8T", "GCV 2.5 T - 2.8T"), (0, 99), (2500.01, 2800.01)),
        (("GCV 2.8 T - 3.5T", "GCV 2.8 T - 3.5T"), (0, 99), (2800.01, 3500.01)),
        (("GCV 3.5T - 7.5T", "GCV 3.5T - 7.5T"), (0, 99), (3500.01, 7500.01)),
        (("GCV 7.5T - 12T", "GCV 7.5T - 12T"), (0, 99), (7500.01, 12000.01)),
        (("GCV 12T - 20T", "GCV 12T-20T Age<5"), (0, 4.01), (12000.01, 20000.01)),
        (("GCV 12T - 20T", "GCV 12T-20T Age>=5"), (4.01, 99), (12000.01, 20000.01)),
        (("GCV 20T - 40T", "GCV 20T-40T Age<5"), (0, 4.01), (20000.01, 40000.01)),
        (("GCV 20T - 40T", "GCV 20T-40T Age>=5"), (4.01, 99), (20000.01, 40000.01)),
    ]:
        add(label, MAKE_ALL_GCV, "GCV 4W", "1+1", "Renew", "NA", ALL_FUELS, age, cc)
    add(("GCV > 40T", "GCV > 40T"), MAKE_EX_3718, "GCV 4W", "1+1", "Renew", "NA", ALL_FUELS, (0, 99), (40000.01, 99999))
    add(("GCV 20T - 40T", "GCV 20T-40T Age<5"), MAKE_3718, "GCV 4W", "1+1", "Renew", "NA", ALL_FUELS, (0, 4.01), (40000.01, 99999))
    add(("GCV 20T - 40T", "GCV 20T-40T Age>=5"), MAKE_3718, "GCV 4W", "1+1", "Renew", "NA", ALL_FUELS, (4.01, 99), (40000.01, 99999))
    # GCV 3W, PCV 3W, PCV 4W
    add(("GCV 3W", "GCV 3W"), "GCV_3W_ALL", "GCV 3W", "1+1", "Renew", "Goods Carrying Rickshaw", ALL_FUELS, (0, 99), (0, 99999))
    pcv3 = "Passenger Carrying Rickshaw"
    add(("PCV-3W", "PCV 3W Electric"), "PCV_3W_ALL", "PCV 3W", "1+1", "Renew", pcv3, ["Electric"], (0, 99), (0, 99999))
    add(("PCV-3W", "PCV 3W New"), "PCV_3W_ALL", "PCV 3W", "1+1", "Renew", pcv3, NON_ELECTRIC, (0, 1), (0, 99999), tnc="New," + BASE_TNC)
    add(("PCV-3W", "PCV 3W Old"), "PCV_3W_ALL", "PCV 3W", "1+1", "Renew", pcv3, NON_ELECTRIC, (1, 99), (0, 99999), tnc="Old," + BASE_TNC)
    add(("PCV-Bus", "PCV-Bus_Other"), "BUS_ALL", "PCV 4W", "1+1", "Renew", "Other Bus", ALL_FUELS, (0, 99), (0, 99999))
    add(("PCV-Bus", "PCV-Bus_School"), "BUS_ALL", "PCV 4W", "1+1", "Renew", "School Bus", ALL_FUELS, (0, 99), (0, 99999))
    add(("PCV-Taxi", "PCV-Taxi"), "TAXI_ALL", "PCV 4W", "1+1", "Renew", "Taxi", ALL_FUELS, (0, 99), (0, 99999))
    # Misc-D: tractors, harvesters, construction equipment, garbage vans
    add(("Tractor", "Tractor New"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Tractor", ALL_FUELS, (0, 1), (0, 99999), tnc="New," + BASE_TNC)
    add(("Tractor", "Tractor Old"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Tractor", ALL_FUELS, (1, 99), (0, 99999), tnc="Old," + BASE_TNC)
    add(("CE", "Harvester New"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Others", ALL_FUELS, (0, 1), (0, 99999), tnc="New,Harvester," + BASE_TNC)
    add(("CE", "Harvester Old"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Others", ALL_FUELS, (1, 99), (0, 99999), tnc="Old,Harvester," + BASE_TNC)
    add(("CE", "CE-Construction Eq"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999), tnc="CE-Construction Eq," + BASE_TNC)
    add(("CE", "Misc-D Others"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999),
        tnc="EX:CE-Construction Eq,Garbage Van,Harvester," + BASE_TNC)
    add(("CE", "MISD Garbage"), "MISCD_ALL", "MISCD", "1+1", "Renew", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999), tnc="Garbage Van," + BASE_TNC)
    # Two wheelers: SAOD is always On OD, 1+1 and 1+5 are net; CPA = Yes takes TW_CPA_CUT off
    bike_labels = ["<75cc", "75-150cc", "150-350cc", ">350cc"]
    for sub, pol, biz, kind in [("1+1", "Renew", "2W(1+1)", "net"), ("1+5", "New", "2W(1+5)", "net"), ("SAOD", "Renew", "2W", "od")]:
        for cpa in ["No", "Yes"]:
            for name, cc in zip(bike_labels, BIKE_CC):
                add((biz, name), "BIKEALL", "TW", sub, pol, "BIKE", TW_FUELS, (0, 99), cc, kind=kind, cpa=cpa, tnc="", tw=True)
            add((biz, "Scooter"), "SCOOTERALL", "TW", sub, pol, "SCOOTER", TW_FUELS, (0, 99), (0, 99999), kind=kind, cpa=cpa, tnc="", tw=True)
    # Private car: always On OD; NCB Yes/No; non-diesel fuels use the petrol column
    for biz, sub, pol, items in [
        ("Pvt Car(1+1)", "1+1", "Renew", [("Diesel & NCB", PC_DIESEL, "Yes"), ("Diesel & Zero NCB", PC_DIESEL, "No"),
                                          ("Petrol & NCB", PC_NON_DIESEL, "Yes"), ("Petrol & Zero NCB", PC_NON_DIESEL, "No")]),
        ("Pvt Car(1+3)", "1+3", "New", [("Diesel", PC_DIESEL, "NA"), ("Petrol", PC_NON_DIESEL, "NA")]),
        ("Pvt Car", "SAOD", "Renew", [("Petrol & NCB", PC_NON_DIESEL, "Yes"), ("Petrol & Zero NCB", PC_NON_DIESEL, "No"),
                                      ("Diesel & NCB", PC_DIESEL, "Yes"), ("Diesel & Zero NCB", PC_DIESEL, "No")]),
    ]:
        for budget, fuels, ncb in items:
            add((biz, budget), "Private_Car_ALL", "Private Car", sub, pol, "Car", fuels, (0, 99), (0, 99999), kind="od", ncb=ncb)
    return S


# SATP columns that carry no STP row in the upload (all Block / 0 this month) - the script warns if that changes
SATP_NOT_UPLOADED = ["TP_Taxi", "TP-PCV-Bus_Other", "TP-PCV-Bus_School"]


def satp_segments():
    S = []

    def add(label, make, product, mmc, fuels, age, cc, tnc=BASE_TNC):
        S.append(dict(label=label, make=make, product=product, mmc=mmc, fuels=fuels, age=age, cc=cc, tnc=tnc))

    for label, age, cc in [
        ("TP GCV <=2.5 T", (0, 99), (0, 2500.01)),
        ("TP GCV 2.5 T - 2.8T", (0, 99), (2500.01, 2800.01)),
        ("TP GCV 2.8 T - 3.5T", (0, 99), (2800.01, 3500.01)),
        ("TP GCV 3.5T - 7.5T", (0, 99), (3500.01, 7500.01)),
        ("TP GCV 7.5T - 12T", (0, 99), (7500.01, 12000.01)),
        ("TP GCV 12T-20T Age<5", (0, 4.01), (12000.01, 20000.01)),
        ("TP GCV 12T-20T Age>=5", (4.01, 99), (12000.01, 20000.01)),
        ("TP GCV 20T-40T Age<5", (0, 4.01), (20000.01, 40000.01)),
        ("TP GCV 20T-40T Age>=5", (4.01, 99), (20000.01, 40000.01)),
    ]:
        add(label, MAKE_ALL_GCV, "GCV 4W", "NA", ALL_FUELS, age, cc)
    add("TP GCV > 40T", MAKE_EX_3718, "GCV 4W", "NA", ALL_FUELS, (0, 99), (40000.01, 99999))
    add("TP GCV 20T-40T Age<5", MAKE_3718, "GCV 4W", "NA", ALL_FUELS, (0, 4.01), (40000.01, 99999))
    add("TP GCV 20T-40T Age>=5", MAKE_3718, "GCV 4W", "NA", ALL_FUELS, (4.01, 99), (40000.01, 99999))
    add("TP GCV 3W", "GCV_3W_ALL", "GCV 3W", "Goods Carrying Rickshaw", ALL_FUELS, (0, 99), (0, 99999))
    pcv3 = "Passenger Carrying Rickshaw"
    add("TP-PCV-3W Electric", "PCV_3W_ALL", "PCV 3W", pcv3, ["Electric"], (0, 99), (0, 99999))
    add("TP-PCV-3W New", "PCV_3W_ALL", "PCV 3W", pcv3, NON_ELECTRIC, (0, 1), (0, 99999), tnc="New," + BASE_TNC)
    add("TP-PCV-3W Old", "PCV_3W_ALL", "PCV 3W", pcv3, NON_ELECTRIC, (1, 99), (0, 99999), tnc="Old," + BASE_TNC)
    add("TP-Tractor New", "MISCD_ALL", "MISCD", "MISCD-Tractor", ALL_FUELS, (0, 1), (0, 99999), tnc="New," + BASE_TNC)
    add("TP-Tractor Old", "MISCD_ALL", "MISCD", "MISCD-Tractor", ALL_FUELS, (1, 99), (0, 99999), tnc="Old," + BASE_TNC)
    add("TP-CE Harvester New", "MISCD_ALL", "MISCD", "MISCD-Others", ALL_FUELS, (0, 1), (0, 99999), tnc="New,Harvester," + BASE_TNC)
    add("TP-CE Harvester Old", "MISCD_ALL", "MISCD", "MISCD-Others", ALL_FUELS, (1, 99), (0, 99999), tnc="Old,Harvester," + BASE_TNC)
    add("TP-CE-Construction Eq", "MISCD_ALL", "MISCD", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999), tnc="CE-Construction Eq," + BASE_TNC)
    add("TP-CE Misc-D Others", "MISCD_ALL", "MISCD", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999),
        tnc="EX:CE-Construction Eq,Garbage Van,Harvester," + BASE_TNC)
    add("TP-CE MISD Garbage", "MISCD_ALL", "MISCD", "MISCD-Others", ALL_FUELS, (0, 99), (0, 99999), tnc="Garbage Van," + BASE_TNC)
    for label, cc in [("TP-2W(<=75cc)", BIKE_CC[0]), ("TP-2W(75-150cc)", BIKE_CC[1]),
                      ("TP-2W(150-350cc)", BIKE_CC[2]), ("TP-2W(>350cc)", BIKE_CC[3])]:
        add(label, "BIKEALL", "TW", "BIKE", TW_FUELS, (0, 99), cc, tnc="")
    add("TP-2W(Scooter)", "SCOOTERALL", "TW", "SCOOTER", TW_FUELS, (0, 99), (0, 99999), tnc="")
    for cc, diesel, petrol in [((0, 1000.01), "TP_PVT-CAR(<1000cc Diesel)", "TP_PVT-CAR(<1000cc Petrol)"),
                               ((1000.01, 1500.01), "TP_PVT-CAR(1000-1500cc Diesel)", "TP_PVT-CAR(1000-1500cc Petrol)"),
                               ((1500.01, 99999), "TP_PVT-CAR(>1500cc Diesel)", "TP_PVT-CAR(>1500cc Petrol)")]:
        add(diesel, "Private_Car_ALL", "Private Car", "Car", PC_DIESEL, (0, 99), cc)
        add(petrol, "Private_Car_ALL", "Private Car", "Car", PC_NON_DIESEL, (0, 99), cc)
    return S


def unique_segments(segs):
    """{grid column label: segment} for the labels that belong to exactly one segment - the columns whose
    age / cc bands can be copied when a missing column is replaced by several chosen columns."""
    count = {}
    for s in segs:
        count[s["label"]] = count.get(s["label"], 0) + 1
    return {s["label"]: s for s in segs if count[s["label"]] == 1}


def expand_mirrored(segs, by_label):
    """Where a missing column was replaced by several chosen ones (seg['_col'] is a list), write the segment once
    per chosen column: that column's rates, with that column's own age / cc bands and terms (e.g. Electric taking
    the New and Old PCV 3W columns). Everything else about the segment (product, fuel, make...) stays as it was."""
    out = []
    for seg in segs:
        if isinstance(seg["_col"], list):
            for label, j in seg["_col"]:
                src = by_label[label]
                out.append(dict(seg, _col=j, age=src["age"], cc=src["cc"], tnc=src["tnc"]))
        else:
            out.append(seg)
    return out


# %% ---------------------------------------------------------------- BUILD
# Guidelines written in the grids' 'Generic Guidelines' / 'Note' / 'Notes' sheets that are already known not to need action
# from this script: rules already inside the grid's cells, rules the portal handles in its make / RTO groups, and rules about
# volume, outgo or booking that are not grid rates. Every OTHER long text in those sheets is a new text rule this script
# does not apply: it is never guessed at - the rows of that grid get "Manual Review Required: [the text]" in the remarks
# column instead. Add a phrase here once you have decided a guideline needs no action.
STANDING_STRICT = True      # a standing phrase covers its own words only (the shared unknown_notes, 18 Nov 2026)
STANDING_WHY = {                                                                    # why a standing note needs no action: shown in the review sheet 'Notes read'
    "CPA Premium will not be considered for outgo if less than Rs 450;Except for TW": "a rule on how the outgo (the commission paid on a policy) is worked out from its CPA premium, not a rate of the grid; the TW exception belongs to the same rule",
    "The following make and model combinations will be considered under GCV 20 to 40T with a highest GVW of up to 43500T":
        "applied by name: the make group Magma_3718_APR26 (GCV 20-40 T, written for GVW above 40,000 kg with no upper limit, as in your October re-upload); the 43,500 kg limit is not written as a limit",
    "The following make and model combinations will be considered under GCV 20 to 40 T: Ashok Leyland 3718 and 3723, TATA 3718 and 3723, Bharat Benz 3723, Eicher 6037, Mahindra Blazo and Truxo":
        "the make / model list that defines the portal's group Magma_3718_APR26: the script writes the group by name and does not check what the group holds",
}
STANDING_NOTES = [
    "For Volume consideration refer Additional Changes sheet",
    "CPA Premium will not be considered for outgo if less than Rs 450;Except for TW",
    "The following make and model combinations will be considered under GCV 20 to 40T with a highest GVW of up to 43500T",
    "The following make and model combinations will be considered under GCV 20 to 40 T: Ashok Leyland 3718 and 3723, TATA 3718 and 3723, Bharat Benz 3723, Eicher 6037, Mahindra Blazo and Truxo",
    "Last Year Premium (Adv Prem) and Non-Motor Pemium will be not be considered for volume calculation",
    "Mentioned grid is on overall motor buisness volume of 1st year earned premium",
    "CPA Premium will not be considered for outgo if less than Rs 450",
    "For 2W, outgo will reduce by 2%, if CPA taken",                                    # applied: TW_CPA_CUT
    "For Garbage Van & Construction equipments booking has to be done under the specific category",
    "School Bus commission is applicable only when the vehicle is registered in the name of the School",
    "Route Buses and Tourist Buses will be out scope from all types Biz sourcing",
    "For Pvt Car any Non Diesel will have same rate as per Petrol",                     # applied: non-diesel fuels use the Petrol column
    "The below RTOs are blocked for all Products on account of high TP claim",           # the portal's RTO groups
    "The following make and model combinations will be considered under GCV 20 to 40",   # the portal's make groups
    "Below Vehicle Body Type from CE and TP-CE to be considered as below",
    "The below Body Types Belong to CE",
    "List of body Types belongs to CE",
    "Each slab will be reduced by 1%",                                                  # already inside the grid's cells
    "Top 4 Slab will be same & last slab will be -1",                                   # already inside the grid's cells
]


LEFT_OUT_SHEETS = [          # (pattern on a sheet name, why this script leaves the sheet out) - sheets nobody reads are listed in 'Unread parts', never skipped in silence
    (re.compile(r"^\s*rto\s*vs\s*cluster", re.I), "the RTO -> cluster table: new_rto_list carries the cluster name only (the user maps the RTOs of a cluster in the portal, 30 Oct 2026)"),
    (re.compile(r"^\s*nm\s*$", re.I), "the non-motor lines of business (engineering, fire, marine, health ...): this upload is motor only"),
]


def audit_unread_sheets(files, warnings):
    """Every sheet of the two workbooks that this script does not read (the user, 18 Nov 2026: conditions 'not applied and not mentioned anywhere'): the premium slabs the deal does not use
    ('> 8 lac', '>3 to <=5' ...), the RTO table, the non-motor sheet - in 'Unread parts' with the reason; a sheet that is none of these is NOT READ and a warning says so.
    files = [(path, the sheet that was read)]; the guideline / note sheets are read as notes (guideline_texts)."""
    for path, used in files:
        if not path or not used:
            continue
        try:
            names = list_sheets(path)
        except Exception:
            continue
        for name in names:
            if name == used or "guideline" in note_key(name) or note_key(name) in ("note", "notes"):
                continue
            try:
                rows = read_rows(path, name)
            except Exception:
                continue
            label = f"{os.path.basename(str(path))}: {name}"
            why = next((w for rx, w in LEFT_OUT_SHEETS if rx.search(name)), None)
            if why is None and slab_of(name) is not None and slab_of(used) is not None:
                why = f"another premium-volume slab of the same grid: the deal slab is '{used}' (the setting {'MOTOR_SHEET' if used == MOTOR_SHEET else 'SATP_SHEET'}), only its sheet is written"
            if why:
                unread_sheet(label, rows, "left out on purpose", why)
            else:
                unread_sheet(label, rows, "NOT READ", "no table of this script was found on this sheet: nothing from it is in the upload", warnings)


def rule_sentences(rows, min_len=25):
    """The rules written in a guideline sheet: a row that is just one text cell (a serial number beside it is fine), or the
    cells under a 'Remarks' heading. Table rows - make | model, RTO lists, body types - and their headings are not rules."""
    out, remark_cols = [], set()
    for row in rows:
        cells = [(j, v) for j, v in enumerate(row) if v is not None and str(v).strip() != ""]
        texts = [(j, v) for j, v in cells if isinstance(v, str)]
        remark_cols |= {j for j, v in texts if note_key(v) in ("remarks", "remark")}
        if len(texts) == 1 and len(cells) - 1 <= 1 and len(texts[0][1].strip()) >= min_len:
            out.append(texts[0][1])
        else:
            out += [v for j, v in texts if j in remark_cols and len(v.strip()) >= min_len]
    return out


def guideline_texts(path):
    """The rules written in the sheets that hold the insurer's guidelines ('Generic Guidelines', 'Note', 'Notes').
    This only looks for text a person should read, so a sheet that cannot be read is skipped rather than stopping the run."""
    out = []
    try:
        for name in list_sheets(path):
            if "guideline" in note_key(name) or note_key(name) in ("note", "notes"):
                out += rule_sentences(read_rows(path, name))
    except Exception:
        pass
    return out


def rto_name(cluster):
    """The RTO master's name for a grid cluster: 'DL NCR' -> 'MAGMA_APR26_DL_NCR'. Nothing is looked up or corrected here - a name the master does not
    have is flagged on its rows by check_names, so the person can make the group by hand."""
    return rto_cluster(RTO_PREFIX + re.sub(r"\s+", "_", str(cluster).strip()), cluster)      # the CSV carries the bare cluster (apply_cluster_names)


def _row(seg, cluster, fuel, sub, pol, pi_type, od, tp, net, dates):
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=seg["product"],
        sub_product=sub, policy_type=pol, fuel_type=fuel, make_model_class=seg["mmc"], new_vehicle_makes=seg["make"],
        new_rto_list=rto_name(cluster), vehicle_age_min=seg["age"][0], vehicle_age_max=seg["age"][1],
        cc_min=seg["cc"][0], cc_max=seg["cc"][1], sc_min=0, sc_max=999, pi_od_rate=od, pi_tp_rate=tp,
        pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0, pi_net_rate=net, pi_flat_amount=0, pi_vli=0, pi_type=pi_type,
        tariff_min=0, tariff_max=TARIFF_MAX, is_ncb=seg.get("ncb", "NA"), is_cpa=seg.get("cpa", "NA"), is_zd="NA",
        from_date=dates[0], to_date=dates[1], user_id=USER_ID,
        veh_use="", add_tnc=seg["tnc"], remarks="",
    )


def build(grid_path, satp_path, from_date, to_date, log=say, ask=None):
    """Read both grids and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever a grid is missing something; without one the run just stops."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    warnings = []
    log(f"Reading {os.path.basename(str(grid_path))} and {os.path.basename(str(satp_path))} (a big workbook can take a minute)...")
    grid_path, motor = load_table(grid_path, MOTOR_SHEET, True, ask, "the comprehensive grid")
    satp_path, satp = load_table(satp_path, SATP_SHEET, False, ask, "the SATP grid")
    if motor is None and satp is None:
        raise GridError("nothing to write - both sheets were left out")
    review = ManualReview()
    for path, table, is_satp in ((grid_path, motor, False), (satp_path, satp, True)):
        if table is not None:                                            # new guideline text: flagged on the rows that grid produced
            for text in unknown_notes(guideline_texts(path), STANDING_NOTES):
                review.flag(text, lambda df, s=is_satp: np.array((df["sub_product"] == "STP") == s, dtype=bool))
    audit_unread_sheets([(grid_path, motor.sheet if motor else None), (satp_path, satp.sheet if satp else None)], warnings)
    m_names = [c for c, _ in motor.clusters] if motor else []
    s_names = [c for c, _ in satp.clusters] if satp else []
    log(f"Comprehensive grid '{motor.sheet if motor else None}': {len(m_names)} clusters | "
        f"SATP grid '{satp.sheet if satp else None}': {len(s_names)} clusters")
    # Clusters added or removed by Magma are fine: each grid's own cluster list is used for its own rows.
    if motor and satp and set(m_names) != set(s_names):
        log(f"Note: the grids do not list the same clusters. Only in comprehensive: "
            f"{sorted(set(m_names) - set(s_names))}; only in SATP: {sorted(set(s_names) - set(m_names))}")

    rows = []
    # ---- motor: fuel-outer, then segment, then cluster (same layout as the earlier uploads)
    if motor:
        m_segs = motor_segments()
        mirror = unique_segments(m_segs)
        motor.precheck(list(dict.fromkeys(seg["label"] for seg in m_segs)), "the motor rows")
        for seg in m_segs:
            seg["_col"] = motor.col(seg["label"], mirror)
        m_segs = expand_mirrored(m_segs, mirror)
        for fuel in ALL_FUELS:
            for seg in m_segs:
                if fuel not in seg["fuels"] or seg["_col"] == SKIP:
                    continue
                cut = TW_CPA_CUT if (seg["tw"] and seg["cpa"] == "Yes") else 0.0
                for cluster, r in motor.clusters:
                    v = motor_value(motor, r, seg["_col"])
                    if v is None:                                 # IRDA
                        pi_type, rate = "On OD", IRDA_OD_RATE - cut
                    else:
                        pi_type = "On Net" if seg["kind"] == "net" else "On OD"
                        rate = 0.0 if seg["_col"] == ZERO else v - cut
                    if rate < 0:
                        addr = motor.addr(r, seg["_col"])
                        act = cell_issue(ask, "cpa-negative", addr, rate, f"negative rate {rate:g} at {addr}",
                                         f"{addr} gives {rate:g} after the CPA reduction of {cut:g}. What should I use?",
                                         [("Use 0 (no rate)", "zero"), ("Keep the negative rate", "keep")],
                                         "negative rates after the CPA reduction")
                        if act == "zero":
                            rate = 0.0
                    rows.append(_row(seg, cluster, fuel, seg["sub"], seg["pol"], pi_type,
                                     rate if pi_type == "On OD" else 0.0, 0.0, rate if pi_type == "On Net" else 0.0, dates))
    # ---- STP from the SATP grid
    if satp:
        s_segs = satp_segments()
        mirror = unique_segments(s_segs)
        satp.precheck(list(dict.fromkeys(seg["label"] for seg in s_segs)), "the STP rows")
        for seg in s_segs:
            seg["_col"] = satp.col(seg["label"], mirror)
        s_segs = expand_mirrored(s_segs, mirror)
        for fuel in ALL_FUELS:
            for seg in s_segs:
                if fuel not in seg["fuels"] or seg["_col"] == SKIP:
                    continue
                for cluster, r in satp.clusters:
                    rows.append(_row(seg, cluster, fuel, "STP", "Renew", "On TP", 0.0, satp_value(satp, r, seg["_col"]), 0.0, dates))
    # ---- guards against columns the script does not know about
    if motor:
        for key in motor.unused_labels():
            if any(_is_number(motor.raw(r, c)) for _, r in motor.clusters for c in motor.labels[key]):
                warnings.append(f"comprehensive grid column {key} is not mapped - its rates are NOT in the output")
    if satp:
        for key in satp.unused_labels():
            cols = satp.labels[key]
            nonzero = any(_is_number(satp.raw(r, c)) and satp.raw(r, c) != 0 for _, r in satp.clusters for c in cols)
            if key in SATP_NOT_UPLOADED:
                if nonzero:
                    warnings.append(f"SATP column '{key}' now has rates but the upload has no STP rows for it - add a segment")
            elif key and nonzero:
                warnings.append(f"SATP column '{key}' is not mapped - its rates are NOT in the output")

    if not rows:
        raise GridError("nothing to write - every column was left out")
    df = pd.DataFrame(rows)
    df["id"] = np.arange(1, len(df) + 1)
    df["po_type"] = df["pi_type"]
    for pi, po in [("pi_od_rate", "po_od_rate"), ("pi_tp_rate", "po_tp_rate"), ("pi_net_rate", "po_net_rate")]:
        df[po] = np.where(df[pi] > 0, (df[pi] - PO_CUT).clip(lower=0), 0.0)
    df["po_flat_amount"] = 0
    check_names(df, review, load_masters(ask), log)                      # a cluster / make group the portal's master lacks is flagged, not guessed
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


def write_config_xlsx(df, path):
    """Optional: the same rows in the 47-column Config(MAGMA) layout (real date cells)."""
    out = pd.DataFrame(index=df.index)
    for c in CONFIG_LAYOUT:
        out[c] = df[c] if c in df.columns else ""
    for c in ("from_date", "to_date"):
        out[c] = pd.to_datetime(df[c], format="%d/%m/%Y")
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="DD-MM-YYYY") as xw:
        out.to_excel(xw, sheet_name="Config(MAGMA)", index=False)


def diff_against_reference(df, ref_path, log=say):
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")

    def cluster_key(name):
        # reference files from earlier months used e.g. MAGMA_APR26_DL_NCR; compare on the bare cluster name
        return re.sub(r"^[A-Za-z]+_[A-Za-z]{3}\d{2}_", "", str(name)).replace("_", " ")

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
    # new_rto_list is already part of the match key (compared on the bare cluster name), so skip it here
    for c in [c for c in OUTPUT_COLUMNS if c not in ("id", "new_rto_list", "remarks") and c in ref.columns]:
        if c in NUMERIC_COLUMNS + ["user_id"]:
            d = (pd.to_numeric(both[c], errors="coerce") - pd.to_numeric(both[c + "_ref"], errors="coerce")).abs() > 1e-6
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
    n_before = len(df)
    df = resolve_duplicates(df, KEY_COLUMNS, ask)
    if len(df) != n_before:
        df["id"] = np.arange(1, len(df) + 1)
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


def main(grid_path, satp_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None):
    ask = ask or Asker()
    df, warnings = build(grid_path, satp_path, from_date, to_date, log, ask)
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
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"MAGMA_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
    log(f"\nWrote {out_path}")
    if WRITE_XLSX:
        xlsx_path = os.path.splitext(out_path)[0] + "_Config(MAGMA).xlsx"
        try:
            write_config_xlsx(df, xlsx_path)
            log(f"Wrote {xlsx_path}")
        except OSError as e:
            log(f"Could not write {xlsx_path} ({e}) - the CSV is written.")
    return out_path


# %% ---------------------------------------------------------------- ENTRY POINTS
def collect_uploads(ask):
    """Colab: upload the files, asking for more if the two grids are not there yet.
    Returns (comprehensive grid, SATP grid, earlier upload or None)."""
    books, csvs = [], []
    while True:
        uploaded = colab_upload(ask)
        ignored = []
        for name, data in (uploaded or {}).items():
            try:
                with open(name, "wb") as fh:
                    fh.write(data)
            except OSError as e:
                raise GridError(f"cannot save the uploaded file {name}: {e}")
            low = name.lower()
            if low.endswith(".csv"):
                csvs.append(name)
            elif low.endswith(EXCEL_EXTS):
                books.append(name)
            else:
                ignored.append(name)
        books = list(dict.fromkeys(books))
        if ignored:
            say(f"Ignored (neither a workbook nor a CSV): {ignored}")
        if len(books) >= 2:
            break
        if not ask.confirm(f"I have {len(books)} grid file(s) but need two (the comprehensive grid and the SATP grid). Upload more?", True):
            raise GridError("the two grid files were not uploaded")
    if len(books) > 2:
        grid = ask.choose("more than two workbooks were uploaded", [(n, n) for n in books],
                          question="You uploaded more than two workbooks. Which one is the COMPREHENSIVE grid?", short="comprehensive grid")
        rest = [n for n in books if n != grid]
        satp = rest[0] if len(rest) == 1 else ask.choose(
            "more than two workbooks were uploaded", [(n, n) for n in rest],
            question="And which one is the SATP grid?", short="SATP grid")
    else:
        grid, satp = assign_files(books, ask)
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is last month's upload to compare with?", short="earlier upload")
    return grid, satp, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the comprehensive grid (.xlsx), the SATP grid (.xlsb/.xlsx) and, optionally, last month's upload (.csv)")
    try:
        grid, satp, ref = collect_uploads(ask)
        say(f"\nFiles received: comprehensive = {grid}, SATP = {satp}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, satp, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("magma_grid_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="Magma grids -> Magma upload CSV")
    ap.add_argument("--grid", help="comprehensive grid (.xlsx) - asked for if left out")
    ap.add_argument("--satp", help="SATP grid (.xlsb or .xlsx) - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="previous upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no comprehensive grid given - pass --grid <file.xlsx>",
                                  "Path of the COMPREHENSIVE grid (.xlsx) - you can drag the file into this window:", exts=EXCEL_EXTS)
        satp = a.satp or ask_file(ask, "no SATP grid given - pass --satp <file.xlsb>",
                                  "Path of the SATP grid (.xlsb or .xlsx):", exts=EXCEL_EXTS)
        for p in (grid, satp):
            if not os.path.isfile(p):
                raise GridError(f"file not found: {p}")
        ref = a.ref
        if ref is None and ask.interactive:
            try:
                ref = ask_file(ask, "", "Last month's upload CSV to compare with (path), or press Enter to skip:",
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
        main(grid, satp, from_date, to_date, a.out, ref, ask=ask)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("magma_grid_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
