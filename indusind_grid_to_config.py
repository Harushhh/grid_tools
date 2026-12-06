"""
IndusInd General Insurance (Reliance General) commercial-vehicle grid -> IndusInd upload CSV
=============================================================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (NN).csv") from the workbook the insurer circulates for brokers
("Reliance_-_TC_Grid_for_Brokers_Premier-_Nov26.xlsx"; the insurer's name in the upload is INDUSIND GENERAL INSURANCE COMPANY LIMITED -
"Reliance General" and "IndusInd General" are one insurer).  Rates come only from that workbook.  The full description (grid structure, how a header
becomes rows, rules, edge cases, validations) is INDUSIND_GRID.md; the short memory of the insurer is .claude/skills/indusind-grid/SKILL.md.

What the workbook holds and how it becomes rows (checked against the user's own export of the November 2026 grid: 11,270 of its 11,304 rows are equal)
--------------------------------------------------------------------------------------------------------------------------------------------------
* ONE rate table per product family, found by what its header SAYS and never by a cell address: a header row with a region column ('RTO Region', often
  twice: a parent region and the cluster) and, above the payout columns, a header band of up to three merged rows - the make label ('TATA / Maruti /
  Mahindra ( Only Jeeto & Supro )'), the product segment ('GCV < 2.0 K', 'PCV TAXI <6 Str ( NND)', 'MISD CPM (Only JCB, L&T and Caterpillar)') and the
  leaf ('COMP', 'STP', 'Comp - Others ( Petrol + CNG + Battery )', 'Diesel - Comp & STP', 'Comp (Fresh)').  `read_chain` carries merged cells into every
  column they cover; `classify_chain` reads the words of the chain (every word is USED UP by a pattern; a word nobody understands refuses the column) and gives
  the product, the make group, the fuels, the age, the weight (cc) or seating (sc) band, the nil-dep flag, the T&C and the policy types.
* One row per region x column x fuel: Comp = 1+1 / On Net, STP = On TP, a cell = the payin as a fraction (0.65 = 65), po = pi - 7 (never below 0), a zero or
  blank cell is a ZERO card.  The cluster name is the region exactly as the grid writes it (the user's standing rule: new_rto_list carries the bare cluster).
* The sheets of the other products (Private Car, TW Scooter, Short Term Taxi) are NOT converted in this build (the user, 20 Nov 2026): they are listed in the
  review workbook's sheet 'Not written' with what they hold, and so is every column that is deliberately left out (a deal-based column).
* The text sheets (Guidelines, Contest) and any text above / under the table are NOTES: each block is flagged  Manual Review Required: [text]  on the rows it may
  affect (the product it names; a table keyed by region names keeps to those regions), never guessed, never asked about.

Conditional readings (only when the wording is in the grid - the user, 20 Nov 2026: no hard-coding, a reusable header-driven brain)
-----------------------------------------------------------------------------------------------------------------------------------
* a model-level qualifier in a make label ('Only Jeeto & Supro', 'Mahindra Below 2T other than Jeeto & Supro') cannot be written with make groups: the rows of
  that column are written for the makes and flagged;
* a make label gives the make group ('TATA / Maruti / Mahindra' = TATA,Maruti,Mahindra; 'Others Tata / Maruti / Mahindra' = GCV_4W_ALL_EX_TATA_MARUTI_MAHINDRA;
  no label = GCV_4W_ALL), a taxi make list gives the master's own group, 'Other makes' = the complement of the make list of the block before it;
* a column with no T&C that would pay every vehicle of its class (Car Carrier = MISCD-Others with no T&C) is flagged where its payout is NOT zero;
* an unknown word, an unreadable cell, a missing table or a table found twice STOPS the run (or refuses that column) with a message that says what was
  expected and what was found - never a guess.

Dates (the user, 20 Nov 2026): the workbook's own title is never read; from_date and to_date are given on EVERY run.

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something about the GRID it needs is missing, unclear or odd - a payout cell that is not a number,
two sheets that both hold the table, dates that look wrong - it stops, asks you a specific question (type the number of an option, or q to stop, or ? for the
details), remembers the answer and carries on.  Every answer is listed at the end of the run, and you confirm before the file is written.  It never asks you for a
rate.  With --no-prompt (or when there is no keyboard) it asks nothing and stops with the question as the error message instead.  If something goes wrong that it did
not foresee it says so in one line and saves the technical details to a *_error_*.txt file.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run indusind_grid_to_config.py`) and run it.  Upload the workbook (and, optionally, an earlier upload CSV to get a
diff report); it asks for from_date and to_date (DD/MM/YYYY), writes them into every row, and downloads INDUSIND_UPLOAD_<yyyy-mm>.csv.  The master workbooks (RTO /
make-model) must be in a `master` folder next to the script.

Command line
------------
    python indusind_grid_to_config.py [--grid <workbook.xlsx>] [--from-date 01/11/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
(anything left out - the workbook, the dates, the earlier upload - is asked for)
"""
import argparse
import datetime as dt
import difflib
import getpass
import hashlib
import io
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
INSURANCE_COMPANY = "INDUSIND GENERAL INSURANCE COMPANY LIMITED"      # Reliance General and IndusInd General are one insurer (the user, 20 Nov 2026)
USER_ID = 2966
ROW_ID = 1                                       # the portal's export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 6                                # a cell x 100 carries float noise (0.47500000000000003 -> 47.50000000000001): cleaned here, the CSV rounds to 4
POLICY_TYPE = "Renew"
PI_TYPES = {"1+1": "On Net", "STP": "On TP"}     # the pi / po type of a policy type (the user's export)
CC_RANGE, SC_RANGE, AGE_RANGE = (0, 99999), (0, 999), (0, 99)
CC_OPEN_END = 99999
TARIFF = (0, 100.01)                             # no discount band in this grid: every row is 0-100.01
MAX_NOTE_CHARS = 500
ANCHOR_SCAN = 30                                 # the region header is looked for in the first rows
DATA_PROBE = 12                                  # ... and the first data row within this many rows below it
MIN_DATA_ROWS = 5                                # a table with fewer rows is not a rate table

# The portal's RTO groups are looked up ONLY to flag a region that has none (the user's decision, 20 Nov 2026: 'write all Indore rows and flag them as no RTO group');
# the name WRITTEN is the bare region as the grid spells it (the standing cluster rule).  RTO_GROUP_PREFIX is also the group name of GRID_RTO_NAMES=group.
RTO_GROUP_PREFIX = "RELIANCE_SEPT26_"
RTO_GROUP_ALIASES = {"trivandrum": "Thiruvananthapuram"}      # a region the master spells another way (checked by name only)
RTO_GROUP_MIN_SHARE = 0.2                        # when fewer regions than this have a group under the prefix the prefix is stale: the check is skipped with a warning

FUELS_ALL = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]
FUELS_NON_DIESEL = ["Petrol", "CNG", "LPG", "Electric"]
FUEL_WORDS = {"petrol": ["Petrol"], "diesel": ["Diesel"], "cng": ["CNG", "LPG"], "lpg": ["LPG"], "battery": ["Electric"], "electric": ["Electric"], "ev": ["Electric"]}
# 'CNG' in a header = CNG + LPG: the user's export carries LPG rows next to CNG although the grid says 'Petrol + CNG + Battery' (decided 20 Nov 2026, as in the Go Digit script)

ZERO_WORDS = ("NA", "N/A", "-", "--", "NIL", "DECLINE", "DECLINED", "BLOCK", "BLOCKED", "NOT APPLICABLE", "NO BIZ")     # a rate cell that says no rate = a ZERO card
NEW_TNC, OLD_TNC = "New", "Old"

# the product families: the master's 'all' group of each, and the prefix of its 'all except these makes' group (the master's own spelling)
FAMILY_ALL = {"bus": "BUS_ALL", "pcv3w": "PCV_3W_ALL", "taxi": "TAXI_ALL", "gcv3w": "GCV_3W_ALL", "gcv4w": "GCV_4W_ALL", "miscd": "MISCD_ALL"}
# a make word of a header -> (key, the master's make group of that make)
MAKE_WORDS = {"tata": ("tata", "TATA"), "tata motors": ("tata", "TATA"), "maruti": ("maruti", "Maruti"), "maruti suzuki": ("maruti", "Maruti"), "msil": ("maruti", "Maruti"),
              "mahindra": ("mahindra", "Mahindra"), "m&m": ("mahindra", "Mahindra"), "mahindra & mahindra": ("mahindra", "Mahindra"), "toyota": ("toyota", "Toyota"),
              "kia": ("kia", "KIA"), "mg": ("mg", "MG"), "mg motor": ("mg", "MG"), "ashok leyland": ("ashok", "Ashok"), "ashok": ("ashok", "Ashok"), "al": ("ashok", "Ashok"),
              "eicher": ("eicher", "EICHER"), "force": ("force", "Force"), "isuzu": ("isuzu", "Isuzu"), "hyundai": ("hyundai", "Hyundai"), "honda": ("honda", "Honda")}
# a make set the master names by its own group (the user, 20 Nov 2026: 'use the exact names from make_model_master'): (family, sorted make keys, complement) -> the group.
# A set that is not here is written as the single-make groups (a list) or as <family group>_EX_<makes> (a complement) and checked against the master like every name.
# The 'other makes' group is the one of the user's final November upload (26 Nov 2026; it replaces TAXIALL_EX_MAHI_KIA_TOYOTA_MARUTI_MG of 20 Nov): TAXI_ALL without the five makes, written without
# the trailing space that upload carries; a master older than the group's creation flags it until it is refreshed.
MAKE_SETS = {("taxi", ("kia", "mahindra", "maruti", "mg", "toyota"), False): "TAXIALL_MAHI_KIA_TOYOTA_MARUTI_MG",
             ("taxi", ("kia", "mahindra", "maruti", "mg", "toyota"), True): "Taxi_all_Ex_Maruti_Toyota_Mahindra_Kia_MG"}
# the T&C words of a body-type column: (words of the segment, the T&C of its rows, the T&C after New / Old, the make_model_class); a segment whose body words are not here is not written
BODY_TYPES = [
    ("car_carrier", r"car\s*carrier", None, "", "", "MISCD-Others"),
    ("flat_bed", r"flat\s*bed", None, "Flat Bed", "Flat Bed", "MISCD-Others"),
    ("cpm", r"mis[cd]*\s*cpm", frozenset({"jcb", "l&t", "caterpillar"}), "JCB, L&T,Caterpillar", "JCB, L&T,Caterpillar", "MISCD-Others"),
    ("tractor", r"tractor", None, "", "Agriculture Tractor", "MISCD-Tractor"),
]

# the user's old make names -> the master's, for the comparison with an earlier upload only (the upload itself writes the master's names)
REF_MAKE_ALIASES = {"maruti,toyota,mahindra,kia,mg": "taxiall_mahi_kia_toyota_maruti_mg"}

# a note that is a label or a title of the grid and needs no action (the standing notes of this script; the web app adds the person's own)
STANDING_STRICT = True                           # a standing phrase covers its own words only (the shared unknown_notes, 18 Nov 2026)
STANDING_NOTES = [
    re.compile(r"^\s*PO\s+Grid\s+for\b", re.I),                  # the (hidden) title 'PO Grid for Jun'26 FY 26-27': the dates are typed on every run, never read from it
    "PO at ODD as per UW",
]
STANDING_WHY = {STANDING_NOTES[0]: "the title of the workbook: from_date and to_date are given on every run, the title is never read (the user, 20 Nov 2026)",
                "PO at ODD as per UW": "the header over the zone / region columns: nothing to apply"}

EXCEL_EXTS = (".xlsx", ".xlsm")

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
    "new_vehicle_makes", "new_rto_list", "product", "sub_product", "policy_type", "fuel_type", "vehicle_age_min",
    "vehicle_age_max", "make_model_class", "is_ncb", "is_cpa", "is_zd", "cc_min", "cc_max", "sc_min", "sc_max", "add_tnc",
    "tariff_min", "tariff_max",
]

OUTPUT_FOLDER = "indusind"           # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="indusind", script="indusind")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
def _text(v):
    return "" if v is None else str(v).replace("\xa0", " ").replace("​", "").strip()


def col_letter(c):
    """1-based column number -> letters (1 = A)"""
    from openpyxl.utils import get_column_letter
    return get_column_letter(c)


def read_workbook(path):
    """Open with values only. NOT read-only mode: the header cells are merged and only the normal mode keeps the merged ranges."""
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def sheet_rows(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


def label_key(s):
    """A label without spaces, punctuation and capitals: 'RTO Region' and 'rto  region ' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def norm(v):
    """a cell as one line of text: line breaks and runs of spaces become one space"""
    return re.sub(r"\s+", " ", _text(v)).strip()


def low(v):
    return norm(v).lower()


def num(v):
    """the number a cell holds (a payout fraction), None for text, blanks, booleans and errors"""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return float(v) if math.isfinite(v) else None


def hidden_sheets(wb):
    return {n for n in wb.sheetnames if wb[n].sheet_state != "visible"}


def hidden_columns(ws):
    """the numbers of the columns hidden in Excel (one entry of the sheet's column dimensions may span several columns)"""
    from openpyxl.utils import column_index_from_string
    out = set()
    for key, dim in ws.column_dimensions.items():
        if dim.hidden:
            lo = dim.min or column_index_from_string(key)
            out.update(range(lo, (dim.max or lo) + 1))
    return out


class Refuse(Exception):
    """a header (or a part of one) the reader cannot place: the column is not written, the reason is listed in the review workbook and warned about - never a guess"""


class Sheet:
    """A worksheet with its merged ranges carried into every cell they cover (the value of the top-left cell), so a merged header is read in every column it spans."""

    def __init__(self, ws):
        self.ws, self.name = ws, ws.title
        self.merged = {}
        for mr in ws.merged_cells.ranges:
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    self.merged[(r, c)] = (mr.min_row, mr.min_col)
        self.max_row, self.max_col = ws.max_row, ws.max_column

    def raw(self, r, c):
        return self.ws.cell(r, c).value

    def val(self, r, c):
        return self.ws.cell(*self.merged.get((r, c), (r, c))).value

    def rows(self):
        return [list(r) for r in self.ws.iter_rows(values_only=True)]


# ---- finding the rate table by what its header SAYS
REGION_HEADS = ["rto region", "region", "rto cluster", "cluster"]
REGION_WORDS = ("region", "cluster")
REGION_HEAD_MAX_WORDS = 8                        # a header cell of at most this many words that holds 'region' / 'cluster' says a region, whatever else it says ('RTO Region FY 26-27 (New)')


def region_header(v):
    """True when a cell says a region: the words of REGION_HEADS (head_match), or a SHORT cell that holds the word 'region' / 'cluster' among a few others (a year, 'FY 26-27', '(new)'
    - October 2026 headed its clusters 'RTO Region FY 26-27', which the exact match only just allowed); a code column ('Region_Code') is not one"""
    if not isinstance(v, str) or not v.strip():
        return False
    w = _hwords(v)
    if any(x in ("code", "codes") for x in w):                               # a code column is never the column that names the regions
        return False
    if any(head_match(v, s) for s in REGION_HEADS):
        return True
    return len(w) <= REGION_HEAD_MAX_WORDS and any(x in REGION_WORDS for x in w) and not any(x in ("no", "count") for x in w)


def head_text(sh, r, c):
    """the header text of a cell (merged cells carried into every cell they cover): '' when nothing readable is in it - a stray backtick, dash or bracket is noise, not a header"""
    t = norm(sh.val(r, c))
    return t if re.search(r"[A-Za-z0-9]", t) else ""


def find_anchor(sh):
    """(header row, [the columns that say a region]) of the first row, within the first ANCHOR_SCAN rows, that says a region header and has the header band of a table to its right
    (at least three columns with text in the rows around it); None when no row does.  The region header is usually there twice (a parent region and the cluster)."""
    for r in range(1, min(sh.max_row, ANCHOR_SCAN) + 1):
        regs = [c for c in range(1, sh.max_col + 1) if region_header(sh.val(r, c))]
        if not regs:
            continue
        right = [c for c in range(max(regs) + 1, sh.max_col + 1) if any(norm(sh.val(rr, c)) for rr in range(max(1, r - 3), min(sh.max_row, r + 1) + 1))]
        if len(right) >= 3:
            return r, regs
    return None


class RateTable:
    """One rate table of a sheet: the header band above the first data row (merged cells carried into every column they cover), the region column(s), the data rows.
    The chain of a column = the distinct texts of its header cells from the top of the band to the leaf; empty rows, a merged cell repeated over several rows and one more
    header row change nothing.  Nothing is found by a cell address."""

    def __init__(self, sh, anchor, regs):
        self.sh, self.anchor, self.regs = sh, anchor, regs
        self.c0 = max(regs) + 1                                              # the first column that can hold a payout
        self.first = next((r for r in range(anchor + 1, min(sh.max_row, anchor + DATA_PROBE) + 1) if self.is_data(r)), None)
        self.ok = self.first is not None
        self.rcol = self.parent = None
        self.banner = []
        if not self.ok:
            return
        top, r, gap = anchor, anchor - 1, 0                                 # the header band reaches up while the rows above have text over the payout columns; a blank row (up to two)
        while r >= 1 and gap <= 2:                                          # inside the band does not end it when the text above it still reads like a header (a product, a make, Comp / STP)
            texts = [x for x in (head_text(sh, r, c) for c in range(self.c0, sh.max_col + 1)) if x]
            if texts:
                if gap == 0 or any(header_like(x) for x in texts):
                    top, gap = r, 0
                else:
                    break
            else:
                gap += 1
            r -= 1
        self.top = top
        self.chain = {}
        for c in range(self.c0, sh.max_col + 1):
            ch = []
            for r in range(top, self.first):
                t = head_text(sh, r, c)
                if t and (not ch or ch[-1] != t):
                    ch.append(t)
            self.chain[c] = ch
        heads = [ch[0] for ch in self.chain.values() if len(ch) >= 2]
        for text in set(heads):                                              # a banner over the whole table (one text on every column) is a note, not a header level
            if not header_like(text) and heads.count(text) >= max(3, int(0.9 * sum(1 for ch in self.chain.values() if ch))):
                self.banner.append(text)
                for c, ch in self.chain.items():
                    if len(ch) >= 2 and ch[0] == text:
                        self.chain[c] = ch[1:]
        self.data, self.text_rows = [], []
        for r in range(self.first, sh.max_row + 1):
            if self.is_data(r):
                self.data.append(r)
            elif any(norm(sh.raw(r, c)) for c in range(1, sh.max_col + 1)):
                self.text_rows.append(r)

    def region_text(self, r):
        for c in self.regs:
            t = norm(self.sh.raw(r, c))
            if t and num(self.sh.raw(r, c)) is None:
                return t
        return ""

    def numeric_count(self, r):
        return sum(1 for c in range(self.c0, self.sh.max_col + 1) if num(self.sh.raw(r, c)) is not None)

    def is_data(self, r):
        return bool(self.region_text(r)) and self.numeric_count(r) >= 3

    def pick_region(self, log, ask):
        """The column that names the clusters.  When two columns say 'RTO Region' (a parent region and the cluster) the one with MORE distinct names is the cluster (every row of it is
        a different name; the parent repeats); two columns with the same number of distinct names that differ stop the run - which one is meant is not in the document."""
        sh = self.sh
        vals = {c: [norm(sh.raw(r, c)) for r in self.data] for c in self.regs}
        distinct = {c: len({v for v in vs if v}) for c, vs in vals.items()}
        best = max(distinct.values())
        tops = [c for c in self.regs if distinct[c] == best]
        if len(tops) > 1 and any(vals[c] != vals[tops[0]] for c in tops):
            raise GridError(f"expected ONE column that names the regions of '{sh.name}', found {len(tops)} columns that say 'RTO Region' ({', '.join(col_letter(c) for c in tops)}) and hold "
                            f"different names with the same number of distinct values - which one names the clusters is not in the document")
        self.rcol = tops[0]
        others = [c for c in self.regs if c != self.rcol]
        self.parent = others[0] if others else None
        if others:
            ask.decide(f"'{sh.name}': {len(self.regs)} columns say 'RTO Region' ({', '.join(col_letter(c) for c in self.regs)}): {col_letter(self.rcol)} names the clusters "
                       f"({distinct[self.rcol]} distinct names, one per row); {col_letter(others[0])} holds {distinct[others[0]]} (the parent region) and is not used")
        else:
            cand = self.parent_column(distinct[self.rcol])
            if cand:
                self.parent = cand
                ask.decide(f"'{sh.name}': {col_letter(self.rcol)} names the clusters ({distinct[self.rcol]} distinct names, one per row); {col_letter(cand)} "
                           f"('{head_text(sh, self.anchor, cand)}') holds {len({norm(sh.raw(r, cand)) for r in self.data})} (the parent region) and is not used")

    def parent_column(self, n_cluster):
        """the parent region's column when its header does not say 'region' at all ('RTO Fy 26 -27'): the nearest column left of the cluster column whose header (anywhere in the band) says
        RTO / region / cluster, that holds text on every data row and fewer distinct names than the cluster column; None when there is none"""
        sh = self.sh
        for c in range(self.rcol - 1, 0, -1):
            if not any(set(_hwords(head_text(sh, r, c))) & {"rto", "region", "cluster"} for r in range(self.top, self.first)):
                continue
            vals = [norm(sh.raw(r, c)) for r in self.data]
            if all(vals) and all(num(sh.raw(r, c)) is None for r in self.data) and 1 < len(set(vals)) < n_cluster:
                return c
        return None

    def name_of(self, r):
        return norm(self.sh.raw(r, self.rcol))

    def parent_of(self, r):
        return norm(self.sh.raw(r, self.parent)) if self.parent else ""

    def zone_of(self, r):
        z = [c for c in range(1, min(self.regs) ) if norm(self.sh.raw(r, c))]
        return norm(self.sh.raw(r, z[0])) if z else ""

    def columns(self):
        """every column right of the region columns that has a header or a number: dict(c, letter, chain, numbers, texts)"""
        out = []
        for c in range(self.c0, self.sh.max_col + 1):
            nums = [r for r in self.data if num(self.sh.raw(r, c)) is not None]
            texts = [r for r in self.data if num(self.sh.raw(r, c)) is None and norm(self.sh.raw(r, c))]
            if not self.chain[c] and not nums and not texts:
                continue
            out.append(dict(c=c, letter=col_letter(c), chain=self.chain[c], numbers=len(nums), texts=len(texts)))
        return out

    def path(self, col):
        return " / ".join(col["chain"]) if col["chain"] else "(no header)"


# ---- reading the words of a header chain (every word is USED UP by a pattern; a word nobody understands refuses the column)
KIND_INFO = {"school_bus": ("PCV 4W", "School Bus", "bus"), "other_bus": ("PCV 4W", "Other Bus", "bus"), "pcv3w": ("PCV 3W", "Passenger Carrying Rickshaw", "pcv3w"),
             "taxi": ("PCV 4W", "Taxi", "taxi"), "gcv3w": ("GCV 3W", "Goods Carrying Rickshaw", "gcv3w"), "gcv4w": ("GCV 4W", "NA", "gcv4w")}
# (kind, the regex that FINDS the product words, the regex that takes them out of the text): 'PCV 7+1' is a taxi too, and its seats stay for seats_of
SEG_PATTERNS = [("gcv3w", r"gcv\s*3\s*w", r"gcv\s*3\s*w"), ("pcv3w", r"pcv\s*3\s*w", r"pcv\s*3\s*w"), ("school_bus", r"school\s*bus", r"school\s*bus"),
                ("other_bus", r"other\s*bus", r"other\s*bus"), ("taxi", r"taxi|pcv\s*\d+\s*\+\s*\d+", r"taxi"),
                ("gcv4w", r"\b(?:gcv|lcv|mcv|hcv)\b(?!\s*3\s*w)", r"\b(?:gcv|lcv|mcv|hcv)\b"), ("pickup", r"employee\s*pick\s*up", r"employee\s*pick\s*up")] \
    + [(k, rx, rx) for k, rx, *_ in BODY_TYPES] \
    + [("private_car", r"\bpc\b|\bpvt\.?\s*car\b|private\s*car", r"\bpc\b|\bpvt\.?\s*car\b|private\s*car"),
       ("two_wheeler", r"\btw\b|two[\s-]*wheel|scooter|\bbikes?\b", r"\btw\b|two[\s-]*wheel|scooter|\bbikes?\b")]
BODY_KIND = {k: (words, tnc, aged, klass) for k, _rx, words, tnc, aged, klass in BODY_TYPES}
# a product of another sheet that shows up as columns of this one (October 2026: 'PC STP Non-Diesel' x 3 cc bands inside the commercial-vehicle sheet): understood, NOT converted in this build
# (the user, 20 Nov 2026: Private Car / TW are 'Not written') - listed in the sheet 'Not written', never refused as an unknown word and never written
NOT_CONVERTED = {"private_car": "Private Car", "two_wheeler": "Two Wheeler"}
# a STYLE of a taxi (October 2026: the column 'PCV TAXI KAALI PEELI / Kaali Peeli'): (name, the words, the T&C of its rows, the products it can belong to).  The upload has no vehicle-type field,
# so the style is written as a T&C (the user, 23 Nov 2026: 'T&C Kaali Peeli') and the rows are flagged: the ordinary cards of the product also cover these vehicles
STYLES = [("Kaali Peeli", r"ka+l+i+\s*p[ei]+l+i+", "Kaali Peeli", ("taxi",))]
IGNORABLE = {"pcv", "gcv", "str", "strs", "seater", "seats", "k", "t"}                    # words of a title that carry no rule (the units of a band, the product letters)
KIND_EXTRA = {"tractor": {"agricultural", "agriculture", "trailer", "trailers", "without"}}   # more words a product title may carry: 'Agricultural Tractor W/o Trailer'
QUALIFIER_RX = re.compile(r"\b(?:only|other\s+than|except|excluding|below|above|upto|up\s+to)\b", re.I)


def kinds_in(text):
    t = low(text)
    return [k for k, rx, _rm in SEG_PATTERNS if re.search(rx, t)]


LEAF_RX = re.compile(r"\b(?:comp\w*|stp|fresh|all|diesel|petrol|cng|years?|yrs?)\b")


def header_like(text):
    """True when a header text reads like a header of this grid: it names a product, a Comp / STP / fuel word or a make"""
    t = low(text)
    return bool(kinds_in(t) or LEAF_RX.search(t) or any(re.search(r"\b" + re.escape(w) + r"\b", t) for w in MAKE_WORDS) or re.match(r"\s*others?\b", t))


def split_makes(text):
    """([make keys in the order written], [the parts that are no make]) of a list like 'Maruti, Toyota & Mahindra'"""
    keys, rest = [], []
    for p in (x.strip() for x in re.split(r"\s+&\s*|\s*&\s+|\s*[,/+]\s*|\s+and\s+", low(text))):          # 'Kia& MG' splits too; 'm&m' and 'l&t' (no spaces around the &) do not
        if not p:
            continue
        if p in MAKE_WORDS:
            if MAKE_WORDS[p][0] not in keys:
                keys.append(MAKE_WORDS[p][0])
        else:
            rest.append(p)
    return keys, rest


MAKE_NAME = {k: name for k, name in MAKE_WORDS.values()}


def make_group(family, makes, complement):
    """The make group a make list gives: no list = the family's 'all' group; a list the master names by its own group (MAKE_SETS); else the single-make groups (a list) or
    '<family group>_EX_<makes>' (all except them), which `check_names` looks up in the master like every name."""
    if not makes:
        return FAMILY_ALL[family]
    key = (family, tuple(sorted(makes)), bool(complement))
    if key in MAKE_SETS:
        if complement:                                                       # 'all but these makes': say how it is made, for 'Make groups to create' when the loaded master lacks it
            MAKE_DEFINITIONS[MAKE_SETS[key]] = (FAMILY_ALL[family], [MAKE_NAME[m] for m in makes])
        return MAKE_SETS[key]
    names = [MAKE_NAME[m] for m in makes]
    if not complement:
        return ",".join(names)
    name = f"{FAMILY_ALL[family]}_EX_" + "_".join(n.upper() for n in names)
    MAKE_DEFINITIONS[name] = (FAMILY_ALL[family], names)
    return name


def fuels_of(text):
    """the fuels a header text names ('Petrol + CNG + Battery', 'Diesel', 'All Fuel Type', 'Non diesel'), in the grid's order; None when it holds anything else"""
    q = low(text)
    if re.fullmatch(r"all\s+fuels?(?:\s+types?)?", q):
        return list(FUELS_ALL)
    if re.fullmatch(r"non[\s-]*diesel", q):
        return list(FUELS_NON_DIESEL)
    out = []
    for p in (x.strip() for x in re.split(r"\s*(?:\+|,|/|&|\band\b)\s*", q)):
        if not p:
            continue
        if p not in FUEL_WORDS:
            return None
        out += [f for f in FUEL_WORDS[p] if f not in out]
    return sorted(out, key=FUELS_ALL.index) if out else None


def band_of(w):
    """((cc_min, cc_max) in kg, w without the band) of a GCV title's weight words ('< 2.0 K', '2 - 2.5 K', '2.5K - 3.5K', 'Above 3.5K', '7.5 T - 12 T'; K or T = a thousand kg); None when there is none"""
    n, unit = r"(\d+(?:\.\d+)?)", r"(?:k|tn|tons?|tonnes?|t)\b"
    m = re.search(rf"{n}\s*(?:{unit})?\s*[-–]\s*{n}\s*{unit}", w)
    if m:
        return (round(float(m.group(1)) * 1000 + 0.01, 2), round(float(m.group(2)) * 1000 + 0.01, 2)), w[:m.start()] + " " + w[m.end():]
    m = re.search(rf"(?:<=?|below|under|upto|up\s+to)\s*{n}\s*{unit}", w)
    if m:
        return (0, round(float(m.group(1)) * 1000 + 0.01, 2)), w[:m.start()] + " " + w[m.end():]
    m = re.search(rf"(?:>=?|above|over|more\s+than)\s*{n}\s*{unit}", w)
    if m:
        return (round(float(m.group(1)) * 1000 + 0.01, 2), CC_OPEN_END), w[:m.start()] + " " + w[m.end():]
    return None


def seats_of(w):
    """((sc_min, sc_max), w without the words) of a title's seating words: '<6 Str' (0, 6.01), '7+1' (6.01, 8.01), '> 8 STR' (8, 999); None when there are none"""
    m = re.search(r"(\d+)\s*\+\s*(\d+)", w)
    if m:
        n = int(m.group(1))
        return (round(n - 1 + 0.01, 2), round(n + int(m.group(2)) + 0.01, 2)), w[:m.start()] + " " + w[m.end():]
    m = re.search(r"<=?\s*(\d+)\s*(?:str\w*|seat\w*)?", w)
    if m:
        return (0, round(int(m.group(1)) + 0.01, 2)), w[:m.start()] + " " + w[m.end():]
    m = re.search(r">\s*(\d+)\s*(?:str\w*|seat\w*)?", w)
    if m:
        return (int(m.group(1)), SC_RANGE[1]), w[:m.start()] + " " + w[m.end():]
    return None


def eat_paren(p, seg):
    """True when the bracketed text `p` of a segment title is understood (and has been applied to `seg`)"""
    q = zd_plain(low(p))                                                     # every spelling of zero dep as 'nil dep' (the user, 2 Dec 2026)
    if ZD_BOTH_RX.fullmatch(q):
        set_zd(seg, "BOTH")                                                  # 'with and without nil dep': one row each
        return True
    m = re.fullmatch(r"(?:only\s+)?(?:(nnd|nd)|(without\s+|with\s+|non[\s\-]*)?nil\s*dep(?:reciation)?)", q)
    if m:                                                                    # NND / 'without nil dep' = no nil dep (is_zd NO), ND / 'nil dep' = nil dep (YES)
        set_zd(seg, "NO" if (m.group(1) == "nnd" or (m.group(2) or "").startswith(("without", "non"))) else "YES")
        return True
    if re.fullmatch(r"(?:only\s+)?deals?\s*(?:based|basis)", q):             # a negotiated deal, not a rate card ('Only Deal Based', 'Only deal basis')
        seg["deal"], seg["deal_words"] = True, norm(p)
        return True
    if re.fullmatch(r"other\s+makes?", q):
        seg["other_makes"] = True
        return True
    if re.fullmatch(r"others?", q):                                          # '(Others)' beside '(Diesel Only)': the fuels other than diesel - the Comp / STP header lists them
        seg["fuel_other"] = True
        return True
    if re.fullmatch(r"(?:only\s+)?diesel(?:\s+only)?", q):
        seg["fuels"] = ["Diesel"]
        return True
    f = fuels_of(q)
    if f:
        seg["fuels"] = f
        return True
    if seg["kind"] == "tractor" and re.fullmatch(r"agricultur\w*\s+without\s+trailers?", q):
        return True
    m = re.fullmatch(r"only\s+(.+)", q)
    if m and seg["kind"] in BODY_KIND and BODY_KIND[seg["kind"]][0] is not None:
        seg["body_words"] = frozenset(x.strip() for x in re.split(r"\s*,\s*|\s+and\s+", m.group(1)) if x.strip())
        return True
    keys, rest = split_makes(q)
    if keys and not rest:
        seg["makes"] = keys
        return True
    return False


def set_zd(seg, value):
    """nil dep of a segment: NO / YES / BOTH ('with and without': one row each); two texts of one header that say different things are a conflict (a refusal), never a pick"""
    if seg["zd"] not in (None, value):
        raise Refuse(f"'{seg['text']}' says both 'nil dep' and 'without nil dep'")
    seg["zd"] = value


def eat_zd(w):
    """(the words without the nil-dep wording, NO / YES / BOTH / None) of a segment title outside brackets: 'Without Nil Dep', 'Nil Dep', NND, ND, and every other spelling of zero dep (the user, 2 Dec 2026:
    ZD, Zero Dep, Zero Depth, Nil Depth ...; 'with and without' = both)"""
    w = zd_plain(w)
    m = ZD_BOTH_RX.search(w)
    if m:
        return w[:m.start()] + " " + w[m.end():], "BOTH"
    for rx, value in ((r"\b(?:without|non)[\s\-]*nil\s*dep(?:reciation)?\b", "NO"), (r"\bnnd\b", "NO"), (r"\b(?:with\s+)?nil\s*dep(?:reciation)?\b", "YES"), (r"\bnd\b", "YES")):
        m = re.search(rx, w)
        if m:
            return w[:m.start()] + " " + w[m.end():], value
    return w, None


def parse_clause(text, final=True):
    """One product clause of a segment title -> dict(kind, product, klass, family, cc, sc, zd, fuels, fuel_other, makes, other_makes, qualifiers, deal, style, tnc, tnc_aged, text); Refuse when a
    word is not understood.  `final=False` leaves the check of the body words to the caller: a header that names its product twice (a group title and a sub-title) is merged first."""
    t = norm(text)                                                           # a stray bracket ('Agricultural Tractor W/o Trailer)') is punctuation: only words are read
    parens = [norm(p) for p in re.findall(r"\(([^)]*)\)", t)]
    base = low(re.sub(r"\([^)]*\)", " ", t))
    kinds = kinds_in(base)
    if len(kinds) != 1:
        raise Refuse(f"the product of '{t}' is " + ("not one this script knows" if not kinds else f"ambiguous ({', '.join(kinds)})"))
    kind = kinds[0]
    if kind in NOT_CONVERTED:
        raise Refuse(f"'{t}' is a {NOT_CONVERTED[kind]} column: not converted in this build")
    seg = dict(kind=kind, fuels=None, fuel_other=False, makes=[], other_makes=False, qualifiers=[], deal=False, zd=None, cc=CC_RANGE, sc=SC_RANGE, tnc="", tnc_aged="", text=t, body_words=None, style=None, deal_words="")
    w = next(re.sub(rm, " ", base, count=1) for k, _rx, rm in SEG_PATTERNS if k == kind)
    for name, rx, style_tnc, ok_kinds in STYLES:                             # 'Kaali Peeli' in the words of a taxi title
        m = re.search(rx, w)
        if m:
            if kind not in ok_kinds:
                raise Refuse(f"'{name}' in '{t}': this script knows that style for {', '.join(ok_kinds)} only")
            seg["style"] = (name, style_tnc)
            w = w[:m.start()] + " " + w[m.end():]
    if kind == "pickup":
        pass
    elif kind in KIND_INFO:
        seg["product"], seg["klass"], seg["family"] = KIND_INFO[kind]
    else:
        words, tnc, aged, klass = BODY_KIND[kind]
        seg.update(product="MISCD", klass=klass, family="miscd", tnc=tnc, tnc_aged=aged)
    m = re.search(r"\ball\s+fuels?(?:\s+types?)?\b", w)
    if m:
        seg["fuels"] = list(FUELS_ALL)
        w = w[:m.start()] + " " + w[m.end():]
    if kind == "gcv4w":
        got = band_of(w)
        if not got:
            raise Refuse(f"no weight band in '{t}'")
        seg["cc"], w = got
    elif kind in ("taxi", "other_bus"):
        got = seats_of(w)
        if got:
            seg["sc"], w = got
    w, zd = eat_zd(w)                                                        # 'Without Nil Dep' / 'Nil Dep' outside brackets
    if zd:
        set_zd(seg, zd)
    m = re.search(r"\b(?:only\s+)?deals?\s*(?:based|basis)\b", w)
    if m:
        seg["deal"], seg["deal_words"] = True, norm(m.group(0))
        w = w[:m.start()] + " " + w[m.end():]
    for p in parens:
        if not eat_paren(p, seg):
            if QUALIFIER_RX.search(p):
                seg["qualifiers"].append(p)
            else:
                raise Refuse(f"the bracketed text '({p})' of '{t}' is not understood")
    left = [x for x in re.findall(r"[a-z]{2,}", w) if x not in IGNORABLE and x not in KIND_EXTRA.get(kind, ())]
    digits = re.findall(r"\d+(?:\.\d+)?", w)
    if left or digits:
        raise Refuse(f"words or numbers of '{t}' that nothing understands: {', '.join(left + digits)}")
    if final:
        finish_clause(seg)
    return seg


def finish_clause(seg):
    """the checks of a product clause that need ALL the texts of its header (merged first): the body words of a body-type column (MISD CPM: JCB, L&T and Caterpillar) - a deal column has no rows,
    so its body words do not matter"""
    kind = seg["kind"]
    if kind in BODY_KIND and BODY_KIND[kind][0] is not None and seg["body_words"] != BODY_KIND[kind][0] and not seg["deal"]:
        raise Refuse(f"the body words of '{seg['text']}' are {sorted(seg['body_words'] or [])}, not {sorted(BODY_KIND[kind][0])}: no T&C is known for them")


def merge_segs(parts):
    """ONE product clause from the texts of a header that name the same product twice (October 2026: a group title 'PCV TAXI <6 Seater' above a sub-title 'PCV TAXI < 6Str Without Nil Dep
    (Others)').  Texts that agree - or one of which says nothing about a property - are merged; texts that disagree (another product, another seat band, nil dep and without nil dep ...)
    REFUSE the column: which one applies is not in the document."""
    out = dict(parts[0])
    out["qualifiers"], out["makes"] = list(parts[0]["qualifiers"]), list(parts[0]["makes"])
    for p in parts[1:]:
        if p["kind"] != out["kind"]:
            raise Refuse(f"two product texts of one header name different products: '{out['text']}' and '{p['text']}'")
        for key, unset in (("cc", CC_RANGE), ("sc", SC_RANGE)):
            if tuple(p[key]) != tuple(unset):
                if tuple(out[key]) not in (tuple(unset), tuple(p[key])):
                    raise Refuse(f"'{out['text']}' and '{p['text']}' give different {'weight' if key == 'cc' else 'seat'} bands")
                out[key] = p[key]
        if p["zd"] is not None:
            set_zd(out, p["zd"]) if out["zd"] is not None else out.update(zd=p["zd"])
        for key in ("fuels", "style"):
            if p[key] is not None:
                if out[key] not in (None, p[key]):
                    raise Refuse(f"'{out['text']}' and '{p['text']}' give different {'fuels' if key == 'fuels' else 'styles'}")
                out[key] = p[key]
        if p["makes"]:
            if out["makes"] and out["makes"] != p["makes"]:
                raise Refuse(f"'{out['text']}' and '{p['text']}' give different make lists")
            out["makes"] = list(p["makes"])
        out["other_makes"] = out["other_makes"] or p["other_makes"]
        out["fuel_other"] = out["fuel_other"] or p["fuel_other"]
        out["deal"], out["deal_words"] = out["deal"] or p["deal"], out["deal_words"] or p["deal_words"]
        out["qualifiers"] += [q for q in p["qualifiers"] if q not in out["qualifiers"]]
        if p["body_words"] is not None:
            out["body_words"] = frozenset(out["body_words"] or ()) | frozenset(p["body_words"])
        if len(p["text"]) > len(out["text"]):                                # the most specific text names the segment in messages and flags
            out["text"] = p["text"]
    return out


LEAF_WORDS = {"comp": "1+1", "comprehensive": "1+1", "stp": "STP"}
AGE_COND_RX = r"(<=?|>=?|below|above|under|over|upto|up\s+to|less\s+than|more\s+than)\s*(\d+(?:\.\d+)?)\s*(?:years?|yrs?)\b"


def parse_leaf(text):
    """The leaf of a header chain ('COMP', 'STP', 'All', 'Comp/STP', 'Diesel - Comp & STP', 'Comp - Others ( Petrol + CNG + Battery )', 'Comp (Fresh)') -> dict(subs, fuels, age); Refuse otherwise"""
    t = norm(text)
    w = low(re.sub(r"[()]", " ", t))                                         # the brackets carry no structure in a leaf: the words are used up one by one
    age = None
    if re.search(r"non[\s-]*fresh", w):
        age, w = "nonfresh", re.sub(r"non[\s-]*fresh", " ", w)
    elif re.search(r"\b(?:fresh|new)\b", w):                                 # 'Comp (Fresh)' and 'Comp (New)' are the same: age 0-1 (the user, 23 Nov 2026)
        age, w = "fresh", re.sub(r"\b(?:fresh|new)\b", " ", w)
    lo = hi = None                                                           # an age condition of the leaf: '< 5 Years' (up to 5.01), '> 5 Years' (from 5.01) - the user's standard convention of 23 Nov 2026
    for m in list(re.finditer(AGE_COND_RX, w)):
        op, n = re.sub(r"\s+", " ", m.group(1)), float(m.group(2))
        if op in (">", "above", "over", "more than", ">="):
            if lo is not None:
                raise Refuse(f"two lower age limits in the column header '{t}'")
            lo = n if op == ">=" else round(n + 0.01, 2)
        else:
            if hi is not None:
                raise Refuse(f"two upper age limits in the column header '{t}'")
            hi = round(n + 0.01, 2)
    w = re.sub(AGE_COND_RX, " ", w)
    if age == "fresh" and (lo is not None or hi is not None):
        raise Refuse(f"a fresh / new column with an age limit in the column header '{t}': which one applies is not in the document")
    subs, fuels, left = [], [], []
    for word in re.findall(r"[a-z]+", w):
        if word in LEAF_WORDS:
            if LEAF_WORDS[word] not in subs:
                subs.append(LEAF_WORDS[word])
        elif word == "all":
            subs = ["1+1", "STP"]
        elif word in ("others", "other"):
            continue
        elif word in FUEL_WORDS:
            fuels += [f for f in FUEL_WORDS[word] if f not in fuels]
        else:
            left.append(word)
    if left:
        raise Refuse(f"words of the column header '{t}' that nothing understands: {', '.join(left)}")
    if not subs:
        raise Refuse(f"no Comp / STP / All wording in the column header '{t}'")
    return dict(subs=sorted(subs, key=("1+1", "STP").index), fuels=sorted(fuels, key=FUELS_ALL.index) or None, age=age, age_lo=lo, age_hi=hi)


def parse_make_label(text):
    """A make label above a segment ('TATA / Maruti / Mahindra ( Only Jeeto & Supro )', 'Others Tata / Maruti / Mahindra ( ... )') -> dict(makes, complement, qualifiers, text)"""
    t = norm(text)
    qualifiers = []
    for p in (norm(x) for x in re.findall(r"\(([^)]*)\)", t)):
        if QUALIFIER_RX.search(p):
            qualifiers.append(p)
        else:
            raise Refuse(f"the bracketed text '({p})' of the make label '{t}' is not understood")
    w = low(re.sub(r"\([^)]*\)", " ", t))
    complement = bool(re.match(r"\s*(?:all\s+)?others?\b", w))
    if complement:
        w = re.sub(r"^\s*(?:all\s+)?others?\b", " ", w)
    keys, rest = split_makes(w)
    if rest or not keys:
        raise Refuse(f"the make label '{t}' holds words that are no make: {', '.join(rest) or '(none)'}")
    return dict(makes=keys, complement=complement, qualifiers=qualifiers, text=t)


def style_only(text):
    """the style (a STYLES entry) a header text is made of entirely ('Kaali Peeli'), or None"""
    t = low(text)
    for style in STYLES:
        if re.fullmatch(r"\W*" + style[1] + r"\W*", t):
            return style
    return None


SCOPE_PART = re.compile(r"all\s+(?:makes?|models?|vehicles?|ages?)")


def scope_only(text):
    """True for a header text that only says 'no restriction' ('All Make/All Ages', 'All Makes'): it applies nothing, and it must not sit beside a make list"""
    parts = [p.strip() for p in re.split(r"\s*(?:/|,|&|\+|\band\b)\s*", low(text)) if p.strip()]
    return bool(parts) and all(SCOPE_PART.fullmatch(p) for p in parts)


def split_clauses(text):
    """the product clauses of a segment title: 'PCV Other bus > 8 STR & PCV 7+1 ( Other makes )' holds two"""
    return [c for c in re.split(r"\s*&\s*(?=(?:pcv|gcv|lcv|misc?d?)\b)", norm(text), flags=re.I) if c.strip()]


def classify_chain(chain, ctx):
    """The specs a column's header chain gives: [dict(product, klass, family, makes, fuels, subs, zd, age, cc, sc, tnc, qualifiers, label, deal, skip, style, guard)] - or Refuse.
    A chain text is a SEGMENT (it names a product), a LEAF (Comp / STP / All / fuels / fresh / an age limit), a MAKE LABEL (makes, 'Others'), a STYLE ('Kaali Peeli') or a SCOPE ('All Make/All
    Ages'); anything else refuses the column.  A header that names its product twice (a group title above a sub-title) is merged when the texts agree and refused when they do not.
    A column of another product (Private Car) is understood and NOT written: its spec carries `skip` (the reason) - nothing is guessed about its words."""
    segs, leaves, labels, styles, scopes, unknown = [], [], [], [], [], []
    for t in chain:
        if kinds_in(t):
            segs.append(t)
        elif style_only(t):
            styles.append(style_only(t))
        elif scope_only(t):
            scopes.append(t)
        elif LEAF_RX.search(low(t)):
            leaves.append(t)
        elif any(re.search(r"\b" + re.escape(w) + r"\b", low(t)) for w in MAKE_WORDS) or re.match(r"\s*others?\b", low(t)):
            labels.append(t)
        else:
            unknown.append(t)
    seg_kinds = sorted({k for t in segs for k in kinds_in(t)})
    if seg_kinds and all(k in NOT_CONVERTED for k in seg_kinds):             # a Private Car / two-wheeler column inside this sheet: its other words are not for this reader
        return [dict(deal=False, skip=f"another product ({NOT_CONVERTED[seg_kinds[0]]}): this build converts the commercial-vehicle products only (the user, 20 Nov 2026); its mapping rules "
                                     f"are not given", other=NOT_CONVERTED[seg_kinds[0]], label=" / ".join(chain), chain=chain, subs=[], seg=None)]
    if unknown:
        raise Refuse(f"no rule reads the header text '{'; '.join(unknown)}'")
    if not segs:
        raise Refuse("no product wording in the header")
    if not leaves:
        raise Refuse(f"no Comp / STP / All wording under '{segs[0]}'")
    leaf = parse_leaf(" ".join(leaves))
    label = parse_make_label(" ".join(labels)) if labels else None
    if len(segs) == 1:
        parsed = [parse_clause(c) for c in split_clauses(segs[0])]
    else:                                                                    # one product named at two levels: merged when the texts agree
        parts = []
        for s in segs:
            cl = split_clauses(s)
            if len(cl) != 1:
                raise Refuse(f"several product texts in one header ({'; '.join(segs)}) and one of them holds more than one product: which belongs to which is not in the document")
            parts.append(parse_clause(cl[0], final=False))
        merged = merge_segs(parts)
        finish_clause(merged)
        parsed = [merged]
    specs = []
    for seg in parsed:
        for style in styles:                                                 # a style text under / over the product ('Kaali Peeli')
            if seg["kind"] not in style[3]:
                raise Refuse(f"'{style[0]}' in the header of '{seg['text']}': this script knows that style for {', '.join(style[3])} only")
            if seg["style"] not in (None, (style[0], style[2])):
                raise Refuse(f"'{seg['text']}' and the header text '{style[0]}' name different styles")
            seg["style"] = (style[0], style[2])
        if seg["deal"]:                                                      # a negotiated deal, not a rate card: whatever the product ('Employee Pick up', 'Car Carrier (Only deal basis)')
            specs.append(dict(deal=True, skip=None, label=seg["text"], chain=chain, subs=leaf["subs"], seg=seg))
            continue
        if seg["kind"] == "pickup":
            raise Refuse(f"'{seg['text']}' is a product this script has no mapping for")
        makes, complement, qualifiers, label_text = list(seg["makes"]), False, list(seg["qualifiers"]), ""
        if label:
            if makes:
                raise Refuse(f"'{seg['text']}' names makes and a make label '{label['text']}' sits above it: which one applies is not in the document")
            makes, complement, qualifiers, label_text = list(label["makes"]), label["complement"], qualifiers + label["qualifiers"], label["text"]
        if scopes and (makes or seg["other_makes"]):
            raise Refuse(f"'{'; '.join(scopes)}' (all makes) and a make list ({', '.join(makes) or 'other makes'}) in one header: which one applies is not in the document")
        key = (seg["family"], seg["sc"])
        if seg["other_makes"]:
            if key not in ctx["makes"]:
                raise Refuse(f"'{seg['text']}' says 'Other makes' but no make list comes before it for the same product")
            makes, complement = list(ctx["makes"][key]), True
        elif makes and not complement:
            ctx["makes"][key] = list(makes)
        if seg["fuel_other"]:                                                # '(Others)' = the fuels other than diesel: the Comp / STP header must list them
            if not leaf["fuels"]:
                raise Refuse(f"'(Others)' in '{seg['text']}' needs the fuels in the Comp / STP header ('Other -(Battery,CNG, Petrol)'): which fuels are meant is not in the document")
            if "Diesel" in leaf["fuels"]:
                raise Refuse(f"'(Others)' in '{seg['text']}' means the fuels other than diesel, but the header lists diesel")
        fuels = leaf["fuels"] or seg["fuels"] or list(FUELS_ALL)
        if leaf["fuels"] and seg["fuels"] and not set(leaf["fuels"]) <= set(seg["fuels"]):
            raise Refuse(f"the fuels of '{' / '.join(chain)}' ({', '.join(leaf['fuels'])}) are not among the fuels of its segment ({', '.join(seg['fuels'])})")
        if leaf["age"] == "fresh":
            age, tnc = (0, 1), ",".join(x for x in (NEW_TNC, seg["tnc_aged"]) if x)
        else:                                                                # the standard age-slab convention (the user, 23 Nov 2026): non fresh = from 1; '< N years' = up to N + 0.01, '> N years' = from N + 0.01
            lo = 1 if leaf["age"] == "nonfresh" else AGE_RANGE[0]
            hi = AGE_RANGE[1]
            lo, hi = (leaf["age_lo"] if leaf["age_lo"] is not None else lo), (leaf["age_hi"] if leaf["age_hi"] is not None else hi)
            if lo >= hi:
                raise Refuse(f"the age band of the column header '{' / '.join(chain)}' is empty ({lo} to {hi})")
            age = (lo, hi)
            tnc = ",".join(x for x in (OLD_TNC, seg["tnc_aged"]) if x) if leaf["age"] == "nonfresh" else seg["tnc"]
        if seg["style"]:                                                     # the style goes into the T&C first ('Kaali Peeli')
            tnc = ",".join(x for x in (seg["style"][1], tnc) if x)
        specs.append(dict(deal=False, skip=None, product=seg["product"], klass=seg["klass"], family=seg["family"], makes=make_group(seg["family"], makes, complement), fuels=fuels,
                          subs=leaf["subs"], zd=seg["zd"] or "NA", age=age, cc=seg["cc"], sc=seg["sc"], tnc=tnc, qualifiers=qualifiers, label=label_text or seg["text"],
                          segment=seg["text"], chain=chain, style=(seg["style"][0] if seg["style"] else None), guard=(seg["klass"] == "MISCD-Others" and tnc == "")))
    return specs


def classify_columns(table):
    """Every column of the table read in order: ([(column, [specs])], [(column, why it was refused)], [columns without a number])"""
    ctx = {"makes": {}}
    good, refused, empty = [], [], []
    for col in table.columns():
        if col["numbers"] == 0:
            empty.append(col)
            continue
        try:
            good.append((col, classify_chain(col["chain"], ctx)))
        except Refuse as e:
            refused.append((col, str(e)))
    return good, refused, empty


# ---- the notes (text blocks of the sheets that hold no table, and the text above / under the rate table)
PAYOUT_WORDS = re.compile(r"payout|\bpo\b|\btc\b|\bvli\b|slab|volume|contest|commission|incentive|enabler|recover|%|\bgrid\b|\bdeal|brokerage|\bgwp\b", re.I)
SCOPE_WORDS = [("school bus", r"school\s*bus|\bsb\b"), ("taxi", r"\btaxi\b|kaali|pili"), ("gcv", r"\bgcv\b|\blcv\b|\bmcv\b|\bhcv\b|goods|pick\s*up"), ("pcv", r"\bpcv\b|passenger"),
               ("miscd", r"\bmisc\w*|tractor|\bjcb\b|flat\s*bed|car\s*carrier|\bcpm\b"), ("not written", r"\btw\b|scooter|two[\s-]*wheel|bike|private\s*car|\bpvt\b|\bhba\b")]


def fmt_cell(v):
    """a cell of a text block as text: a fraction under 1 is shown as a percent (0.015 = 1.5%)"""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 < x < 1:
            return f"{round(x * 100, 4):g}%"
        return f"{x:g}"
    return norm(v)


def text_blocks(sh):
    """[dict(row, text, keys, lines)]: the sheet's rows grouped in blocks of consecutive non-empty rows (a blank row ends a block); a block's text is its rows, cells joined by ' ' and rows
    by '; '; `keys` = the first cell of every row that is a table row (a text followed by a number): the keys of a table such as 'Location | TC %': Mumbai, Delhi, Kolkata"""
    blocks, cur, keys, start = [], [], [], None
    for r in range(1, sh.max_row + 1):
        raws = [v for v in (sh.raw(r, c) for c in range(1, sh.max_col + 1)) if v is not None and norm(v)]
        if raws:
            if start is None:
                start = r
            cur.append(" ".join(fmt_cell(v) for v in raws))
            if num(raws[0]) is None and any(num(v) is not None for v in raws[1:]):
                keys.append(norm(raws[0]))
        elif cur:
            blocks.append(dict(row=start, text="; ".join(cur), keys=keys, lines=cur))
            cur, keys, start = [], [], None
    if cur:
        blocks.append(dict(row=start, text="; ".join(cur), keys=keys, lines=cur))
    return blocks


def split_block(lines, limit=MAX_NOTE_CHARS - 80):
    """a block's rows as texts of at most `limit` characters: the rows are packed in order; every text after the first starts with the block's first row (its title), so a part still says
    what it is about (and its words still scope it)"""
    parts, cur = [], ""
    for ln in lines:
        if cur and len(cur) + len(ln) + 2 > limit:
            parts.append(cur)
            cur = f"{lines[0]} (continued)"
        cur = f"{cur}; {ln}" if cur else ln
    if cur:
        parts.append(cur)
    return parts


def keyed_regions(keys, region_names):
    """the regions a block is keyed by: when it is a table (two rows or more) whose EVERY key is the name of a region of the grid (a table 'Location | TC %': Mumbai, Delhi, Kolkata) -> those
    regions; when one key is no region of the grid it cannot be placed, and the note keeps to the products it names (never fewer rows than it may affect)"""
    low_keys = {k.lower() for k in keys}
    return low_keys if len(keys) >= 2 and low_keys <= region_names else None


# %% ---------------------------------------------------------------- BUILD
LAST_NOT_WRITTEN = []        # what was read but left out of the upload (a column, a sheet): the sheet 'Not written' of the review workbook
LAST_CHANGES = []            # the rows that differ from the earlier upload: the sheet 'Changed vs earlier upload'


def rto_name(region):
    """new_rto_list of a region: the portal's group name RTO_GROUP_PREFIX + the region (group mode only); the CSV carries the region as the grid writes it (apply_cluster_names)"""
    return rto_cluster(RTO_GROUP_PREFIX + re.sub(r"[^A-Za-z0-9]+", "_", region).strip("_"), region)


def _row(rto, spec, sub, fuel, region, col, pi, dates):
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=spec["product"], sub_product=sub, policy_type=POLICY_TYPE, fuel_type=fuel,
        make_model_class=spec["klass"], new_vehicle_makes=spec["makes"], new_rto_list=rto, vehicle_age_min=spec["age"][0], vehicle_age_max=spec["age"][1],
        cc_min=spec["cc"][0], cc_max=spec["cc"][1], sc_min=spec["sc"][0], sc_max=spec["sc"][1], pi_od_rate=0.0, pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0, pi_flat_amount=0, pi_vli=0,
        tariff_min=TARIFF[0], tariff_max=TARIFF[1], is_ncb="NA", is_cpa="NA", is_zd=("NA" if sub == "STP" else spec["zd"]), from_date=dates[0], to_date=dates[1], user_id=USER_ID,
        veh_use="", add_tnc=spec["tnc"], remarks="", po_od_rate=0.0, po_flat_amount=0, _pi=pi, _region=region, _col=col, _klass=spec["klass"], _product=spec["product"],
        _guard=bool(spec["guard"]) and pi > 0)


def _short(text):
    text = re.sub(r"\s+", " ", str(text)).strip()
    return text if len(text) <= MAX_NOTE_CHARS else text[:MAX_NOTE_CHARS].rstrip() + "..."


def note_rows(text, region_names=None):
    """The rows a note may affect, as a function of the frame: the products it names (a note that names none, or that names a product nobody wrote, never fewer: every row), and
    only the regions it is keyed by (`keyed_regions`)."""
    t = low(text)
    named = [k for k, rx in SCOPE_WORDS if re.search(rx, t)]
    written = [k for k in named if k != "not written"]

    def mask(d):
        m = np.ones(len(d), dtype=bool) if not written else np.zeros(len(d), dtype=bool)
        for k in written:
            if k == "school bus":
                m |= (d["_klass"] == "School Bus").to_numpy()
            elif k == "taxi":
                m |= (d["_klass"] == "Taxi").to_numpy()
            elif k == "gcv":
                m |= d["_product"].isin(["GCV 4W", "GCV 3W"]).to_numpy()
            elif k == "pcv":
                m |= d["_product"].isin(["PCV 4W", "PCV 3W"]).to_numpy()
            elif k == "miscd":
                m |= (d["_product"] == "MISCD").to_numpy()
        if region_names:
            m &= d["_region"].str.lower().isin(region_names).to_numpy()
        return m
    return mask, named, written


def build(grid_path, from_date, to_date, log=say, ask=None, wb=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).  from_date / to_date are datetime.date values (given on every run:
    the workbook's own title is never read); they are written as DD/MM/YYYY into every row.  `ask` (an Asker) is consulted whenever the grid itself is unclear."""
    global LAST_NOT_WRITTEN, LAST_CHANGES
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    review = ManualReview()                                                  # a new run: the lists of the review workbook start empty
    LAST_NOT_WRITTEN, LAST_CHANGES = [], []
    MAKE_DEFINITIONS.clear()
    REGION_HINTS.clear()
    if wb is None:
        log(f"Reading {os.path.basename(str(grid_path))}...")
        grid_path, wb = open_file(ask, grid_path, "the IndusInd / Reliance workbook", read_workbook, EXCEL_EXTS)
    log(f"Sheets in the workbook: {wb.sheetnames}")
    warnings, hidden = [], hidden_sheets(wb)

    # ---- every visible sheet is a rate table (found by its header) or a sheet of text; a hidden sheet is an old version and is never read
    tables, plain = [], []
    for name in wb.sheetnames:
        if name in hidden:
            continue
        sh = Sheet(wb[name])
        hit = find_anchor(sh)
        t = RateTable(sh, *hit) if hit else None
        if t is not None and t.ok and len(t.data) >= MIN_DATA_ROWS:
            t.good, t.refused, t.empty = classify_columns(t)
            tables.append(t)
        else:
            plain.append(sh)
    mine = [t for t in tables if any(not s["skip"] for _c, specs in t.good for s in specs)]      # a sheet whose every column is another product (Private Car, TW Scooter) is a table of another product
    if not mine:
        found = ", ".join(f"'{t.sh.name}' (header on row {t.anchor}, {len(t.data)} rows" + (f"; no column read, e.g. column {t.refused[0][0]['letter']}: {t.refused[0][1][:140]}" if t.refused else "") + ")"
                          for t in tables) or "no sheet with a region header"
        raise GridError("expected a visible sheet whose header row says 'RTO Region' above payout columns that name a product (School Bus, PCV 3W, PCV Taxi, GCV ..., Car Carrier, "
                        f"Flat Bed, MISD CPM, Tractor) with Comp / STP columns; found: {found}. Visible sheets: {[n for n in wb.sheetnames if n not in hidden]}")
    shape = {id(t): {(s["product"], s["klass"], s["makes"], tuple(s["cc"]), tuple(s["sc"])) for _c, specs in t.good for s in specs if not (s["deal"] or s["skip"])} for t in mine}
    for i, a in enumerate(mine):
        clash = next((b for b in mine[i + 1:] if shape[id(a)] & shape[id(b)]), None)
        if clash is not None:                                                # two sheets that say the same thing: which one is this month's is not in the document
            pick = ask.choose(f"more than one sheet holds the same table: '{a.sh.name}' and '{clash.sh.name}'",
                              [(f"Use the sheet '{a.sh.name}'", a.sh.name), (f"Use the sheet '{clash.sh.name}'", clash.sh.name)],
                              question=f"The sheets '{a.sh.name}' and '{clash.sh.name}' both hold the commercial-vehicle table. Which one is this month's?", short="sheet of the table",
                              memo=("table", a.sh.name, clash.sh.name))
            mine = [t for t in mine if t.sh.name == pick]
            break
    others = [t for t in tables if t not in mine]
    for t in mine:
        t.pick_region(log, ask)

    # ---- the rows: one per region x payout column x policy type x fuel
    rows, flags, guards, blanks, cells_total, note_blocks = [], {}, {}, 0, 0, []
    for t in mine:
        sh = t.sh
        log(f"Rate table: sheet '{sh.name}', header band rows {t.top}-{t.first - 1}, regions in column {col_letter(t.rcol)} ({len(t.data)} rows), payout columns {col_letter(t.c0)}-{col_letter(sh.max_col)}: "
            f"{len(t.good)} read, {len(t.refused)} refused, {len(t.empty)} without a number")
        for text in t.banner:                                                # one text over every column of the table: a note, not a header level
            note_blocks.append((f"{sh.name}: over the table", text, None))
        for col, why in t.refused:
            warnings.append(f"'{sh.name}' column {col['letter']} ('{t.path(col)[:80]}', {col['numbers']} numbers) is NOT in the upload: {why}")
            note_unread(sh.name, f"column {col['letter']}", t.path(col)[:120], col["numbers"], "NOT READ", why)
        for col in t.empty:
            if col["chain"] or col["texts"]:
                warnings.append(f"'{sh.name}' column {col['letter']} ('{t.path(col)[:80]}') has a header or text but no number: not read")
                note_unread(sh.name, f"column {col['letter']}", t.path(col)[:120], col["texts"], "NOT READ", "a header or text with no number under it: nothing to write")
        live = []                                                            # the columns that give rows
        other_products = {}
        for col, specs in t.good:
            for s in specs:
                if s["deal"] or s["skip"]:                                   # a deal, or a column of another product (Private Car): read, understood, NOT written - listed in 'Not written'
                    nz = sum(1 for r in t.data if (num(sh.raw(r, col["c"])) or 0) > 0)
                    why = s["skip"] or f"deal based ('{s['seg']['deal_words'] or 'Only Deal Based'}'): a negotiated deal, not a rate card - the user's export has no rows for it"
                    LAST_NOT_WRITTEN.append(dict(sheet=sh.name, where=f"column {col['letter']}", holds=" / ".join(col["chain"])[:160], cells=f"{len(t.data)} regions ({nz} with a payout)", why=why))
                    if s["skip"]:
                        other_products.setdefault(s["other"], []).append(col["letter"])
                    continue
                for q in s["qualifiers"]:                                    # a model-level condition no make group can say: written for the makes, flagged
                    text = (f"{s['segment']}: '{s['label']}' holds a model-level condition ('{q}') that make groups cannot express - the rows are written for every model of the make group "
                            f"{s['makes']}")
                    flags.setdefault(_short(text), set()).add(col["letter"])
                if s["style"]:                                               # a style (Kaali Peeli) has no field in the upload: written as a T&C, flagged (the user, 23 Nov 2026)
                    text = (f"{s['segment']}: the style '{s['style']}' has no field in the upload - the rows are written as {s['product']} {s['klass']} cards with the T&C '{s['tnc']}'; the ordinary "
                            f"{s['klass']} cards of the same regions also cover these vehicles, so check how the portal tells them apart")
                    flags.setdefault(_short(text), set()).add(col["letter"])
                if s["guard"]:
                    guards[col["letter"]] = s
            if any(not (s["deal"] or s["skip"]) for s in specs):
                live.append((col, [s for s in specs if not (s["deal"] or s["skip"])]))
        for product, letters in other_products.items():
            ask.decide(f"'{sh.name}': column(s) {', '.join(letters)} are {product} columns inside the commercial-vehicle sheet: not converted in this build (listed in 'Not written')")
        hidden_rows = [r for r in t.data if sh.ws.row_dimensions[r].hidden]
        hidden_cols = [col["letter"] for col, _s in live if col["c"] in hidden_columns(sh.ws)]
        if hidden_rows:                                                      # rows / columns hidden in Excel are read like the others: said, never a silent surprise
            warnings.append(f"'{sh.name}': {len(hidden_rows)} row(s) with payouts are hidden in Excel (Excel row {', '.join(str(r) for r in hidden_rows[:8])}{' ...' if len(hidden_rows) > 8 else ''}): "
                            f"they are written like the others - unhide or delete them if they are not meant to count")
        if hidden_cols:
            warnings.append(f"'{sh.name}': column(s) {', '.join(hidden_cols)} with payouts are hidden in Excel: they are written like the others - unhide or delete them if they are not meant to count")
        for r in t.data:
            region = t.name_of(r)
            rto = rto_name(region)
            for col, specs in live:
                v = sh.raw(r, col["c"])
                cells_total += 1
                if v is None or (isinstance(v, str) and not v.strip()):
                    blanks += 1
                kind, x = read_number(ask, f"'{sh.name}'!{col['letter']}{r}", v, "fraction", "a payout fraction like 0.65 (= 65%)", zero_words=ZERO_WORDS, blank_zero=True)
                pi = round(float(x) * 100, RATE_DECIMALS) if kind == "num" else 0.0
                for s in specs:
                    for sub in s["subs"]:
                        for fuel in s["fuels"]:
                            rows.append(_row(rto, s, sub, fuel, region, col["letter"], pi, dates))
        # the text above, beside and under the table
        for r in range(1, t.top):
            for c in range(1, sh.max_col + 1):
                if norm(sh.raw(r, c)):
                    note_blocks.append((f"{sh.name}!{col_letter(c)}{r}", norm(sh.raw(r, c)), None))
        for r in range(t.top, t.first):
            for c in range(1, t.c0):
                if norm(sh.raw(r, c)) and not region_header(sh.raw(r, c)):
                    note_blocks.append((f"{sh.name}!{col_letter(c)}{r}", norm(sh.raw(r, c)), None))
        for r in t.text_rows:
            for c in range(1, sh.max_col + 1):
                if norm(sh.raw(r, c)) and num(sh.raw(r, c)) is None:
                    note_blocks.append((f"{sh.name}!{col_letter(c)}{r}", norm(sh.raw(r, c)), None))
    n_refused = sum(len(t.refused) for t in mine)
    if n_refused:                                                            # a half-read grid must never pass for a whole one (the user, 23 Nov 2026)
        n_cols = sum(len(t.good) + len(t.refused) for t in mine)
        where = "; ".join(f"'{t.sh.name}' column(s) {', '.join(c['letter'] for c, _w in t.refused[:12])}{' ...' if len(t.refused) > 12 else ''}" for t in mine if t.refused)
        warnings.insert(0, f"INCOMPLETE: {n_refused} of {n_cols} payout columns were not read ({where}): the upload does not hold their rows - read the warnings below and the review sheet 'Unread parts'")
    if not rows:
        raise GridError("nothing to write - no payout column of the table could be read")
    if blanks:
        ask.decide(f"{blanks} blank payout cell(s) were written as zero cards (a blank cell is a declined entry)")
    if blanks > 0.1 * max(cells_total, 1):
        warnings.append(f"{blanks:,} of {cells_total:,} payout cells are blank and were written as zero cards: if the workbook holds formulas whose saved values are missing, open it in Excel, "
                        f"save it and run again")
    if any("cng" in low(x) for t in mine for col, _s in t.good for x in col["chain"]):
        ask.decide("CNG in a header means CNG + LPG: the same payout is written for both (as in your export)")

    df = pd.DataFrame(rows)
    df["id"] = ROW_ID
    df["pi_type"] = df["sub_product"].map(PI_TYPES)
    df["po_type"] = df["pi_type"]
    net = (df["sub_product"] == "1+1").to_numpy()
    po = np.where(df["_pi"] > 0, (df["_pi"] - PO_CUT).clip(lower=0), 0.0).round(RATE_DECIMALS)
    df["pi_net_rate"], df["pi_tp_rate"] = np.where(net, df["_pi"], 0.0), np.where(net, 0.0, df["_pi"])
    df["po_net_rate"], df["po_tp_rate"] = np.where(net, po, 0.0), np.where(net, 0.0, po)

    # ---- what the grid says that the rows cannot carry: flagged on the rows it may affect, never guessed
    for text, letters in flags.items():
        review.flag(text, lambda d, letters=frozenset(letters): d["_col"].isin(letters).to_numpy())
    for letter, s in guards.items():
        regions_nz = sorted({x["_region"] for x in rows if x["_col"] == letter and x["_guard"]})
        if regions_nz:                                                       # only where the payout is NOT zero: a zero card pays nothing, whatever it covers
            review.flag(_short(f"{s['segment']} is written as a {s['klass']} card with no T&C, so it would pay EVERY {s['klass']} vehicle (flat bed, JCB ... too): its payout is not zero in "
                               f"{len(regions_nz)} region(s): {', '.join(regions_nz[:12])}{' ...' if len(regions_nz) > 12 else ''}"),
                        lambda d, letter=letter: ((d["_col"] == letter) & d["_guard"]).to_numpy())
    region_names = {t.name_of(r).lower() for t in mine for r in t.data}
    rto_list = None
    for sh in plain:                                                         # sheets of text: Guidelines, Contest ...
        listing = read_rto_list(sh)
        if listing:                                                          # the workbook's own RTO codes per region: 'did you mean' hints and the codes of 'RTO groups to create' only
            rto_list = listing
            n_codes = sum(len(v) for v in listing.values())
            note_unread(sh.name, "the whole sheet", f"{n_codes:,} RTO codes under {len(listing)} regions", n_codes, "left out on purpose",
                        "the workbook's RTO codes per region: used only for 'did you mean' hints and the RTO codes in 'RTO groups to create'; the names written are the grid's regions (the user's cluster rule)")
            log(f"RTO List: sheet '{sh.name}' holds {n_codes:,} RTO codes under {len(listing)} regions (used for hints and the codes of the RTO groups to create)")
            continue
        blocks = text_blocks(sh)
        if not any(PAYOUT_WORDS.search(b["text"]) for b in blocks):
            unread_sheet(sh.name, sh.rows(), "NOT READ", "no table and no sentence about payouts, slabs, contests or deals: nothing for this script to read", warnings)
            continue
        for b in blocks:
            keyed = keyed_regions(b["keys"], region_names)
            for part in split_block(b["lines"]):
                note_blocks.append((f"{sh.name}!row {b['row']}", part, keyed))
    for t in others:                                                         # the tables of the other products: not written in this build
        top, notes = describe_rows(t.sh.rows())
        LAST_NOT_WRITTEN.append(dict(sheet=t.sh.name, where="the whole sheet", holds="; ".join(top[:8] + [f"text: {n}" for n in notes[:2]])[:300],
                                     cells=f"{len(t.data)} regions x {len(t.columns())} columns",
                                     why="a table of another product: this build converts the commercial-vehicle sheet only (the user, 20 Nov 2026); its mapping rules are not given yet"))
        ask.decide(f"'{t.sh.name}': a table of another product - not converted in this build")
        for r in range(1, t.sh.max_row + 1):                                 # its sentences: listed in 'Notes read' (not applied), so the rules of a product to come are not lost
            for c in range(1, t.sh.max_col + 1):
                x = norm(t.sh.raw(r, c))
                if len(x) >= NOTE_MIN_CHARS and num(t.sh.raw(r, c)) is None:
                    NOTES_SEEN.setdefault(note_key(x), dict(text=x[:400], status="not applied (the sheet is not converted in this build)",
                                                            why=f"text of the sheet '{t.sh.name}' ({col_letter(c)}{r}): the rule is for a product that is not written yet"))
    flagged = set(unknown_notes([txt for _a, txt, _k in note_blocks], STANDING_NOTES))
    for addr, txt, keyed in note_blocks:
        if re.sub(r"\s+", " ", txt).strip() not in flagged:
            continue
        mask, named, written = note_rows(txt, keyed)
        if named and not written:                                            # a text about two-wheelers / Private Car only: no such row is written in this build
            NOTES_SEEN[note_key(txt)] = dict(text=txt[:400], status="no rows affected", why=f"it names {', '.join(named)} only: no row of that product is written in this build ({addr})")
            continue
        review.flag(_short(txt), mask)
    if LAST_NOT_WRITTEN:
        add_sheet("Not written", pd.DataFrame(LAST_NOT_WRITTEN))

    masters = load_masters(ask)
    check_regions(df, {t.name_of(r): (t.parent_of(r), t.zone_of(r)) for t in mine for r in t.data}, masters, review, warnings, log, ask, rto_list)
    check_names(df, review, masters, log)                                    # every make group written (and, in group mode, every RTO group) must be in the master lists
    fill_definitions()
    review.report(df, log)                                                   # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


RTO_LIST_MIN_CODES = 20                          # a sheet that lists at least this many RTO codes under a region is the workbook's RTO list
HINT_MIN_RATIO = 0.45                            # how alike two region names must be for a 'did you mean' hint, and by how much the closest free name must beat the next one ...
HINT_MARGIN = 0.15
HINT_ELIMINATION_RATIO = 0.3                     # ... or, when exactly one name is left on each side, how alike the pair left over must be


def read_rto_list(sh):
    """{region: [RTO codes]} of a sheet that lists the RTO codes under a region (a header row in its first rows with a code column and a city / cluster / region column - October 2026:
    'Region_Code | Column1 | Region_City | Market_Type | Zone'); None when the sheet is not one"""
    for r in range(1, min(sh.max_row, 10) + 1):
        heads = {c: _hwords(sh.raw(r, c)) for c in range(1, sh.max_col + 1) if isinstance(sh.raw(r, c), str)}
        code_c = next((c for c, w in heads.items() if "code" in w), None)
        city_c = next((c for c, w in heads.items() if c != code_c and ("city" in w or "cluster" in w or ("region" in w and "code" not in w))), None)
        if code_c and city_c:
            out, spelled = {}, {}                                            # a region spelt in capitals in one row and in title case in another is one region
            for rr in range(r + 1, sh.max_row + 1):
                code, city = norm(sh.raw(rr, code_c)), norm(sh.raw(rr, city_c))
                if code and city and num(sh.raw(rr, city_c)) is None:
                    out.setdefault(spelled.setdefault(city.upper(), city), []).append(code)
            return out if sum(len(v) for v in out.values()) >= RTO_LIST_MIN_CODES else None
    return None


def alike(a, b):
    """how alike two region names are: the best ratio of the whole names and of their words ('LEH & LAHDHK' has the word LAHDHK, which is nearly LADAKH); words of one or two letters do not count"""
    from difflib import SequenceMatcher
    a, b = a.upper(), b.upper()
    wa, wb = re.findall(r"[A-Z0-9]+", a), re.findall(r"[A-Z0-9]+", b)
    return max([SequenceMatcher(None, a, b).ratio()] + [SequenceMatcher(None, x, y).ratio() for x in wa for y in wb if len(x) > 2 and len(y) > 2])


def region_hints(regions, listing):
    """{region of the grid: the RTO List's own spelling} for the grid regions that are no region of the RTO List ('LEH & LAHDHK' = 'Ladakh', 'TRIVANDRUM' = 'Thiruvananthapuram'): matched to the
    regions of the RTO List that no grid region uses, by how alike the names are, and by elimination (a lower bar) when one is left on each side.  A HINT for the person - the names written stay
    the grid's."""
    known = {norm(k).upper(): k for k in listing}
    mine = {norm(r).upper(): r for r in regions}
    lonely, spare = [r for u, r in mine.items() if u not in known], [k for u, k in known.items() if u not in mine]
    best = {}                                                                # the closest free name of the list for each lonely region, when it is clearly the closest
    for r in lonely:
        cands = sorted(((alike(r, s), s) for s in spare), reverse=True)
        if cands and cands[0][0] >= HINT_MIN_RATIO and (len(cands) == 1 or cands[0][0] - cands[1][0] >= HINT_MARGIN):
            best[r] = cands[0]
    out, used = {}, set()
    for r, (ratio, s) in sorted(best.items(), key=lambda kv: -kv[1][0]):
        if s not in used:
            out[r] = s
            used.add(s)
    left_r, left_s = [r for r in lonely if r not in out], [s for s in spare if s not in used]
    if len(left_r) == 1 and len(left_s) == 1 and alike(left_r[0], left_s[0]) >= HINT_ELIMINATION_RATIO:        # one left on each side: the pair by elimination
        out[left_r[0]] = left_s[0]
    return out


def check_regions(df, parents, masters, review, warnings, log, ask=None, rto_list=None):
    """The user's decision (20 Nov 2026): a region with no RTO group in the master is written all the same and flagged.  The group is looked up by the name the portal's groups have
    (RTO_GROUP_PREFIX + the region, spaces -> '_', capitals ignored); the name WRITTEN stays the bare region.  In group mode check_names does this itself.  When the workbook has an RTO list
    (`rto_list`: region -> RTO codes) a region it spells differently gets a 'did you mean' hint and the sheet 'RTO groups to create' carries the RTO codes (the user, 23 Nov 2026)."""
    if RTO_NAMES != "cluster":
        return
    known = {k.lower(): k for k in masters.rto}
    regions = sorted(df["_region"].unique())
    hints = region_hints(regions, rto_list) if rto_list else {}
    REGION_HINTS.clear()
    REGION_HINTS.update({re.sub(r"[^a-z0-9]+", "_", k.lower()).strip("_"): re.sub(r"[^a-z0-9]+", "_", v.lower()).strip("_") for k, v in hints.items()})

    def group_of(reg):
        name = RTO_GROUP_ALIASES.get(reg.lower(), reg)
        return known.get((RTO_GROUP_PREFIX + re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")).lower())
    have = {reg: group_of(reg) for reg in regions}
    share = sum(1 for g in have.values() if g) / max(len(regions), 1)
    if share < RTO_GROUP_MIN_SHARE:
        warnings.append(f"only {sum(1 for g in have.values() if g)} of {len(regions)} regions have an RTO group named {RTO_GROUP_PREFIX}<region> in the master: the prefix is probably out of date, "
                        f"so the check for regions with no RTO group was skipped (RTO_GROUP_PREFIX in the settings)")
        return
    missing = [reg for reg in regions if not have[reg]]
    spelled = {norm(k).upper(): k for k in (rto_list or {})}
    if hints and ask is not None:
        ask.decide("regions the workbook's RTO List spells differently (the rows keep the grid's spelling): " + ", ".join(f"{k} = {v}" for k, v in sorted(hints.items())))
    rows = []
    for reg in missing:
        n = int((df["_region"] == reg).sum())
        parent, zone = parents.get(reg, ("", ""))
        want = RTO_GROUP_PREFIX + re.sub(r"[^A-Za-z0-9]+", "_", reg).strip("_")
        hint = hints.get(reg)
        codes = rto_list[spelled[norm(hint or reg).upper()]] if rto_list and norm(hint or reg).upper() in spelled else []
        mean = ""
        if hint:                                                             # the RTO List spells the region another way: a hint, never applied
            theirs = group_of(hint)
            mean = f"; did you mean '{hint}' - the workbook's RTO List spells it so" + (f", and the master has the group {theirs}" if theirs else "") + "?"
        review.flag(f"no RTO group in the master for the region '{reg}' (looked for {want}{mean}): create the group in the portal - the rows carry the region name the grid writes",
                    lambda d, reg=reg: (d["_region"] == reg).to_numpy())
        row = dict(group_needed=want, rows_flagged=n,
                   items=((f"the grid lists no RTO codes; it puts '{reg}' under '{parent}'" if parent and parent.lower() != reg.lower() else "the grid lists no RTO codes")
                          + (f" (zone {zone})" if zone else "") if not codes else
                          (f"RTO codes from the workbook's RTO List (under '{hint or reg}'); the grid puts '{reg}' under '{parent}'" if parent and parent.lower() != reg.lower()
                           else f"RTO codes from the workbook's RTO List (under '{hint or reg}')") + (f" (zone {zone})" if zone else "")))
        if rto_list:
            row["rto_codes"] = ", ".join(codes)
        rows.append(row)
    add_sheet("RTO groups to create", pd.DataFrame(rows))
    log(f"Regions: {len(regions) - len(missing)} of {len(regions)} have an RTO group in the master" + (f"; no group for {', '.join(missing)} (flagged)" if missing else ""))


def fill_definitions():
    """the sheet 'Make groups to create' says how each missing group is made (MAKE_DEFINITIONS: the family group except the makes)"""
    sheet = EXTRA_SHEETS.get("Make groups to create")
    if sheet is None or not len(sheet):
        return
    sheet = sheet.copy()
    sheet["items"] = [(f"= {MAKE_DEFINITIONS[g][0]} except {'|'.join(MAKE_DEFINITIONS[g][1])}" if g in MAKE_DEFINITIONS else it) for g, it in zip(sheet["group_needed"], sheet["items"])]
    EXTRA_SHEETS["Make groups to create"] = sheet


# %% ---------------------------------------------------------------- OUTPUT AND CHECKS
def fmt(x):
    x = round(float(x), 4)
    return str(int(x)) if x == int(x) else repr(x)


def to_csv_frame(df):
    out = df.copy()
    for c in NUMERIC_COLUMNS:
        out[c] = out[c].map(fmt)
    return out


REGION_HINTS = {}        # the regions of THIS grid the workbook's RTO List spells differently, as folded keys ({'leh_lahdhk': 'ladakh'}): used only to pair a region with the earlier upload's spelling


def rto_key(name):
    """a region as the earlier upload spells it (RELIANCE_SEPT26_Mumbai, capitals, underscores) and as the grid spells it, folded to one key (and, when the workbook's RTO List spells the
    region another way, that spelling)"""
    t = re.sub(r"^reliance_[a-z0-9]+_", "", str(name).strip().lower())
    t = re.sub(r"[^a-z0-9]+", "_", t).strip("_")
    back = {re.sub(r"[^a-z0-9]+", "_", v.lower()).strip("_"): k for k, v in RTO_GROUP_ALIASES.items()}
    t = back.get(t, t)
    return REGION_HINTS.get(t, t)


def make_key(name):
    t = str(name).strip().lower()
    return REF_MAKE_ALIASES.get(t, t)


def key_of(d, cols=None):
    """the comparison key of a frame of upload rows: numbers to 4 decimals, regions and make names folded (the user's earlier names for the same groups are the same key)"""
    d = d.copy()
    for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max"):
        d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
    d["new_rto_list"] = d["new_rto_list"].astype(str).map(rto_key)
    d["new_vehicle_makes"] = d["new_vehicle_makes"].astype(str).map(make_key)
    return d[cols or KEY_COLUMNS].astype(str).agg("|".join, axis=1)


def pair_leftovers(mine, ref1, new_keys, ref_keys):
    """The rows no key matched, paired by the CARD (every key column but the make group and the T&C): the earlier upload named the make group or wrote the T&C another way.  A group of equal
    cards is paired only when both sides hold the same number of rows, in the order of their payins.  Returns (this grid's paired rows, the earlier upload's paired rows), row for row."""
    soft = [c for c in KEY_COLUMNS if c not in ("new_vehicle_makes", "add_tnc")]
    nl = mine[mine["_k"].isin(new_keys)].copy().reset_index(drop=True)
    rl = ref1[ref1["_k"].isin(ref_keys)].copy().reset_index(drop=True)
    if not len(nl) or not len(rl):
        return nl.iloc[0:0], rl.iloc[0:0]
    for d in (nl, rl):
        d["_s"] = key_of(d, soft)
        net = (d["sub_product"] == "1+1").to_numpy()
        d["_pi"] = pd.to_numeric(pd.Series(np.where(net, d["pi_net_rate"], d["pi_tp_rate"]), index=d.index), errors="coerce").fillna(0.0)
        d["_po"] = pd.to_numeric(pd.Series(np.where(net, d["po_net_rate"], d["po_tp_rate"]), index=d.index), errors="coerce").fillna(0.0)
    rg = rl.groupby("_s").indices
    take_a, take_b = [], []

    def order(d, idx):
        return sorted(idx, key=lambda i: (round(float(d["_pi"].iat[i]), 4), round(float(d["_po"].iat[i]), 4), make_key(d["new_vehicle_makes"].iat[i]), str(d["add_tnc"].iat[i])))
    for s_key, ia in nl.groupby("_s").indices.items():
        ib = rg.get(s_key)
        if ib is None or len(ib) != len(ia):
            continue
        take_a += order(nl, ia)
        take_b += order(rl, ib)
    return nl.iloc[take_a].reset_index(drop=True), rl.iloc[take_b].reset_index(drop=True)


def diff_against_reference(df, ref_path, log=say):
    """Compare with the user's earlier upload (an export of the portal).  The regions and make groups are folded to one key (RELIANCE_SEPT26_Mumbai = MUMBAI; the user's two taxi make names =
    the master's groups they chose on 20 Nov 2026; a region the workbook's RTO List spells another way = its spelling).  The rows no key matches are then paired by the CARD (everything but the
    make group and the T&C: the earlier upload may have named a make group or written a T&C another way) and counted by what differs (the sheet 'Other names vs earlier upload').
    Every row whose payin or payout differs is LISTED, here and in the sheet 'Changed vs earlier upload'."""
    global LAST_CHANGES
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")
    mine["_k"], ref["_k"] = key_of(mine), key_of(ref)
    if ref["_k"].duplicated().any():
        log(f"  note: reference has {int(ref['_k'].duplicated().sum())} duplicate keys")
    ref1 = ref.drop_duplicates("_k")
    merged = mine.merge(ref1, on="_k", how="outer", suffixes=("", "_ref"), indicator=True)
    only_new = merged[merged["_merge"] == "left_only"]
    only_ref = merged[merged["_merge"] == "right_only"]
    both = merged[merged["_merge"] == "both"]
    pa, pb = pair_leftovers(mine, ref1, set(only_new["_k"]), set(only_ref["_k"]))          # the rows only the make group / the T&C tells apart
    n_pair = len(pa)
    cols = [c for c in OUTPUT_COLUMNS if c not in ("id", "remarks") and c in ref.columns and c + "_ref" in both.columns]

    def differs(c, x, y):
        if c in NUMERIC_COLUMNS + ["user_id"]:
            return (pd.to_numeric(x, errors="coerce") - pd.to_numeric(y, errors="coerce")).abs() > 1e-6
        if c in ("from_date", "to_date"):
            return x.astype(str).str.replace("-", "/") != y.astype(str).str.replace("-", "/")
        return x.astype(str) != y.astype(str)
    changed, changed2 = pd.Series(False, index=both.index), pd.Series(False, index=pa.index)
    detail, per_col, per_col2 = {}, {}, {}
    for c in cols:
        if c in KEY_COLUMNS and c not in NUMERIC_COLUMNS:
            continue                                   # part of the key: equal by construction
        d = differs(c, both[c], both[c + "_ref"])
        d2 = differs(c, pa[c], pb[c]) if n_pair else pd.Series(False, index=pa.index)
        if d.any() or d2.any():
            detail[c] = int(d.sum() + d2.sum())
            per_col[c], per_col2[c] = d, d2
        changed |= d
        changed2 |= d2
    n_new, n_removed, n_changed = len(only_new) - n_pair, len(only_ref) - n_pair, int(changed.sum() + changed2.sum())
    log(f"  vs {os.path.basename(ref_path)}: {n_new} new rows, {n_removed} removed rows, "
        f"{n_changed} rows with changed values (of {len(both) + n_pair} matching keys)")
    for c, n in detail.items():
        ex = both[per_col[c]][["_k", c, c + "_ref"]].head(3).values.tolist() or [[pa["_k"].iat[i], pa[c].iat[i], pb[c].iat[i]] for i in list(per_col2[c][per_col2[c]].index[:3])]
        log(f"    column {c}: {n} differ, e.g. {ex}")
    rows = []
    for i in both.index[changed.to_numpy()]:
        r = both.loc[i]
        diff = {c: (r[c], r[c + "_ref"]) for c, d in per_col.items() if bool(d.loc[i]) and c not in ("from_date", "to_date")}
        rows.append(dict(region=CLUSTER_OF.get(r["new_rto_list"], r["new_rto_list"]), product=r["product"], sub_product=r["sub_product"], fuel=r["fuel_type"], make_model_class=r["make_model_class"], makes=r["new_vehicle_makes"],
                         is_zd=r["is_zd"], columns=", ".join(diff), this_grid=" | ".join(str(v[0]) for v in diff.values()), earlier_upload=" | ".join(str(v[1]) for v in diff.values())))
    for i in pa.index[changed2.to_numpy()]:
        diff = {c: (pa[c].iat[i], pb[c].iat[i]) for c, d in per_col2.items() if bool(d.iat[i]) and c not in ("from_date", "to_date")}
        rows.append(dict(region=CLUSTER_OF.get(pa["new_rto_list"].iat[i], pa["new_rto_list"].iat[i]), product=pa["product"].iat[i], sub_product=pa["sub_product"].iat[i], fuel=pa["fuel_type"].iat[i],
                         make_model_class=pa["make_model_class"].iat[i], makes=pa["new_vehicle_makes"].iat[i], is_zd=pa["is_zd"].iat[i], columns=", ".join(diff),
                         this_grid=" | ".join(str(v[0]) for v in diff.values()), earlier_upload=" | ".join(str(v[1]) for v in diff.values())))
    LAST_CHANGES = rows
    if rows:
        add_sheet("Changed vs earlier upload", pd.DataFrame(rows[:3000]))
        log(f"    the {len(rows)} rows whose value differs from the earlier upload (the grid wins; listed in the review workbook, sheet 'Changed vs earlier upload'):")
        for r in rows[:60]:
            log(f"      {r['region']:<16} {r['product']} {r['sub_product']:<3} {r['fuel']:<8} {r['make_model_class']:<12} {r['columns']}: grid {r['this_grid']} | earlier upload {r['earlier_upload']}")
        if len(rows) > 60:
            log(f"      ... and {len(rows) - 60} more (all in the review workbook)")
    if n_pair:                                                               # the same card, named another way: counted by what differs
        names = {}
        for i in range(n_pair):
            ma, mb = make_key(pa["new_vehicle_makes"].iat[i]), make_key(pb["new_vehicle_makes"].iat[i])
            ta, tb = str(pa["add_tnc"].iat[i]).strip(), str(pb["add_tnc"].iat[i]).strip()
            if ma != mb or ta != tb:
                key = (pa["product"].iat[i], pa["make_model_class"].iat[i], pa["new_vehicle_makes"].iat[i], pb["new_vehicle_makes"].iat[i], ta, tb)
                names[key] = names.get(key, 0) + 1
        if names:
            add_sheet("Other names vs earlier upload", pd.DataFrame([dict(rows=n, product=k[0], make_model_class=k[1], makes_this_grid=k[2], makes_earlier_upload=k[3], tnc_this_grid=k[4], tnc_earlier_upload=k[5])
                                                                     for k, n in sorted(names.items(), key=lambda kv: -kv[1])]))
            log(f"    {sum(names.values())} rows pair with a row of the earlier upload that is the same card but names the make group and / or the T&C another way (this grid's names are written; "
                f"listed in the review sheet 'Other names vs earlier upload'):")
            for k, n in sorted(names.items(), key=lambda kv: -kv[1])[:14]:
                bits = ([f"make group {k[2]} / earlier {k[3]}"] if make_key(k[2]) != make_key(k[3]) else []) + ([f"T&C '{k[4]}' / earlier '{k[5]}'"] if k[4] != k[5] else [])
                log(f"      {n:>5} x {k[0]} {k[1]}: " + "; ".join(bits))
    only_ref_left = only_ref[~only_ref["_k"].isin(set(pb["_k"]))] if n_pair else only_ref
    only_new_left = only_new[~only_new["_k"].isin(set(pa["_k"]))] if n_pair else only_new
    if len(only_ref_left):
        by = only_ref_left.groupby(["product_ref" if "product_ref" in only_ref_left else "product", "sub_product_ref" if "sub_product_ref" in only_ref_left else "sub_product"]).size()
        log("    removed rows are: " + "; ".join(f"{n} x {p} {s}" for (p, s), n in by.head(8).items()) + "  (rows the earlier upload has and this grid does not)")
    if len(only_new_left):
        by = only_new_left.groupby(["product", "sub_product"]).size()
        regions = sorted({CLUSTER_OF.get(x, x) for x in only_new_left["new_rto_list"].astype(str).unique()})
        log("    new rows are: " + "; ".join(f"{n} x {p} {s}" for (p, s), n in by.head(8).items()) + f"  (regions: {', '.join(regions[:6])}{' ...' if len(regions) > 6 else ''})")
    theirs = {rto_key(t) for x in ref["new_rto_list"] for t in str(x).split(",") if t.strip()}          # a list of groups (the earlier Private Car rows) is read name by name
    ours = {rto_key(t) for x in mine["new_rto_list"] for t in str(x).split(",") if t.strip()}
    cl_new, cl_old = sorted(ours - theirs), sorted(theirs - ours)
    if cl_new:
        log(f"    regions not in the earlier upload ({len(cl_new)}): {cl_new[:6]}{' ...' if len(cl_new) > 6 else ''}")
    if cl_old:
        log(f"    regions in the earlier upload but not in this grid ({len(cl_old)}): {cl_old[:6]}{' ...' if len(cl_old) > 6 else ''}")
    return n_new, n_removed, n_changed


def unique_warnings(warnings):
    """each warning once, with how many times it came up"""
    seen, order = {}, []
    for w in warnings:
        if w not in seen:
            order.append(w)
        seen[w] = seen.get(w, 0) + 1
    return [w if seen[w] == 1 else f"{w} (x{seen[w]})" for w in order]


def report(df, warnings, log=say, ask=None):
    """Print what is about to be written; rows that repeat a key keep the lowest payin (resolve_duplicates). Returns the frame to write."""
    ask = ask or Asker()
    df = split_zd_both(df)                                     # 'with and without nil dep' = one row with it and one without (the user, 2 Dec 2026)
    df = resolve_duplicates(df, KEY_COLUMNS, ask)
    log(f"\nRows to write: {len(df):,}   ({df['new_rto_list'].nunique()} regions)")
    counts = df.groupby(["product", "make_model_class", "sub_product"]).size()
    for (prod, klass, sub), n in counts.items():
        log(f"  {prod:<8} {klass:<28} {sub:<4} {n:>7,}")
    log(f"Rows that repeat a key (two columns, two payouts: only the lowest is written): {len(LAST_LOWEST)} entries")
    pi = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate"]].max(axis=1)
    log(f"Zero cards: {int((pi == 0).sum()):,}   PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {int(((pi > 0) & (df[['po_od_rate', 'po_tp_rate', 'po_net_rate']].max(axis=1) == 0)).sum())}")
    for w in unique_warnings(warnings):
        log(f"WARNING: {w}")
        RUN_WARNINGS.append(w)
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
            notes.append("some columns or sheets are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"INDUSIND_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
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
            low_name = name.lower()
            (csvs if low_name.endswith(".csv") else books if low_name.endswith(EXCEL_EXTS) else ignored).append(name)
        if ignored:
            say(f"Ignored (neither a workbook nor a CSV): {ignored}")
        if books:
            break
        if not ask.confirm("No workbook (.xlsx) came with that upload. Upload again?", True):
            raise GridError("no workbook was uploaded")
    grid = books[0] if len(books) == 1 else ask.choose(
        "more than one workbook was uploaded", [(n, n) for n in books],
        question="You uploaded more than one workbook. Which one is this month's IndusInd / Reliance grid?", short="workbook")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the IndusInd / Reliance grid (.xlsx) and, optionally, an earlier upload (.csv) to compare with")
    try:
        grid, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("indusind_grid_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="IndusInd General (Reliance) commercial-vehicle grid -> upload CSV")
    ap.add_argument("--grid", help="the workbook (.xlsx) - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xlsx>",
                                  "Path of the IndusInd / Reliance workbook (.xlsx) - you can drag the file into this window:", exts=EXCEL_EXTS)
        grid = clean_path(grid)
        if not os.path.isfile(grid):
            raise GridError(f"workbook not found: {grid}")
        ref = a.ref
        if ref is None and ask.interactive:
            try:
                ref = ask_file(ask, "", "Earlier upload CSV to compare with (path), or press Enter to skip:",
                               exts=(".csv",), blank_ok=True) or None
            except NeedsAnswer:                   # no keyboard: the comparison is optional, just skip it
                ref = None
        if ref:
            ref = clean_path(ref)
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
        saved = crash_report("indusind_grid_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
