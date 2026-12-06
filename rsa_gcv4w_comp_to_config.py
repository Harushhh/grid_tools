"""
Royal Sundaram (RSA) GCV 4W comprehensive grid -> RSA upload CSV
================================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (56).csv") from the RSA workbook
circulated every month ("RSA - GCV Comp Grid Oct 26 V1 ...xlsx": one sheet per region - WEST, EAST, NORTH, SOUTH -
with weight bands down the side and clusters across).  Rates come only from that workbook.

How a grid cell becomes rows (checked against the October upload: every one of its 16,848 rate rows per fuel matches)
---------------------------------------------------------------------------------------------------------------------
Each cell is the payout for TATA & Ashok Leyland, for Old business (age 1+), without Nil Dep.  The notes under each
sheet say how the other cases move; the script READS those notes (they differ by region and Royal rewrites them from month
to month) and applies them.  Each rule is recognised in several wordings ("3% lower", "reduced by 3", "deduction of three",
"w.e.f. 22 Oct 2026" ...).  The words a rule understands are used up; any text that still holds a number afterwards is either a
region-specific discount note or something this script could not read.  Those are NEVER guessed at and NEVER stop the run (see
"Manual review" below):
  * Eicher is a few points lower, every other make lower still        ("For Eicher Make - payout will be 3% lower", ...)
  * Nil Dep business (is_zd = YES) is 2 points lower than without     ("Business sourced with Nil Dep - payout will be 2% lower")
  * New CV (age 0-1) is lower than Old by the note's cut - which can differ by weight ("upto 12 ton 2% lower, above 12 ton
    1% lower" / "same for old & new") - but a cell of 10% or less stays as it is
  * TATA & AL get 2 points extra when the discount is below 81% (85% in EAST): two discount bands, tariff 0-81.01 and
    81.01-86.01 (EAST 0-85.01 and 85.01-90.01); Eicher and the other makes have one band, up to 81% (EAST 85%)
  * a zero cell stays zero everywhere; nothing goes below zero; po_net_rate = pi_net_rate - 7 (zero stays zero)
All four fuels (Petrol, Diesel, CNG, LPG) get the same rates.  The grid says "NON EV"; Electric is not in it.
If a grid ever carries explicit "New" rows next to the "Old" ones, those are used for New instead of the New CV rule.
"This is effective from <date>" is compared with the from_date you give (rows are flagged for manual review if they differ);
"The existing grid continues" is read too - the UNCHANGED_SHEETS setting says whether such a sheet is written (include / skip / ask).

Manual review (the remarks column)
----------------------------------
A note or text rule this script cannot turn into logic - a region-specific discount, a sentence with a number it does not
understand, a rule the notes do not give, a New CV reduction whose weight limits do not clearly cover a band - is not
applied and not guessed at.  Instead the rows it may affect carry  Manual Review Required: [the note text]  in the `remarks`
column (the column already in the upload format), several notes joined with " | ".  Which rows: the clusters the note names
(a state brings in all its clusters; a place the script cannot place, such as NCR, or no place at all, means the whole
sheet) and the make groups it names.  Filter that column, take the notes up with Royal, and map those rates by hand.
Where a rule is missing the neutral value is used (no reduction, no extra, one discount band up to TARIFF_MAX).

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something about the GRID it needs is missing, unclear or odd - a
sheet or header that is not where it should be, a weight band it cannot read, an age label it does not know, a cell that is
not a rate, dates that look wrong, a file that will not open or write - it stops, asks
you a specific question (type the number of an option, or q to stop, or ? for the details), remembers the answer and
carries on.  Every answer is listed at the end of the run, and you confirm before the file is written.  It never asks you
for a rate.  With --no-prompt (or when there is no keyboard) it asks nothing and stops with the question as the error
message instead.  If something goes wrong that it did not foresee it says so in one line and saves the technical details
to a *_error_*.txt file instead of printing a traceback.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run rsa_gcv4w_comp_to_config.py`) and run it.
Upload the RSA workbook (and, optionally, an earlier upload CSV to get a diff report).  It then asks
for from_date and to_date (DD/MM/YYYY), writes them into every row, and downloads RSA_GCV4W_COMP_UPLOAD_<yyyy-mm>.csv.

Command line
------------
    python rsa_gcv4w_comp_to_config.py [--grid <workbook.xlsx>] [--from-date 01/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--prefix ROYAL_SEPT26_] [--out file.csv] [--no-prompt]
(anything left out - the workbook, the dates, the earlier upload - is asked for)

new_rto_list is RTO_PREFIX + the cluster name with spaces turned into underscores (see the settings).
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
INSURANCE_COMPANY = "ROYAL SUNDARAM GENERAL INSURANCE COMPANY LIMITED"
PRODUCT, SUB_PRODUCT = "GCV 4W", "1+1"
FUELS = ["Petrol", "Diesel", "CNG", "LPG"]      # the grid is "NON EV"; the same rate goes to each of these
# new_rto_list = RTO_PREFIX + cluster name (spaces and commas -> underscores). The portal's RTO groups were created with the
# September prefix and are still used; change it here (or pass --prefix) if new groups are ever created.
RTO_PREFIX = "ROYAL_SEPT26_"
# cluster name in the grid -> the part after the prefix, where the portal's group is not just "spaces -> underscores"
CLUSTER_NAME_EXCEPTIONS = {"DADRA & NAGAR HAVELI": "DADRA_AND_NAGAR_HAVELI"}
USER_ID = 2966
ROW_ID = 1                                       # the export carries id = 1 on every row
PI_TYPE = "On Net"
PO_CUT = 7.0                                     # po_net_rate = pi_net_rate - PO_CUT, never below 0

MAKE_TATA_AL = "TATA,Ashok"                      # the make / model master spells it "Ashok" (the October upload had "ASHOK")
MAKE_EICHER = "EICHER"
MAKE_OTHERS = "GCV_4W_ALL_EX_ASHOK_TATA_EICHER"
OLD_AGE, NEW_AGE = (1, 99), (0, 1)               # vehicle_age_min / max of Old and New business
KG_OPEN_END = 99999                              # cc_max of the top weight band
HEADER_SCAN_ROWS = 20                            # the "Tonnage Band" header is looked for in these rows
ZERO_WORDS = ("NA", "N/A", "-", "--", "NIL", "BLOCK", "BLOCKED", "NOT APPLICABLE")
# A sheet whose note says "the existing grid continues" (no new rates): "include" it anyway with the dates you typed,
# "skip" it, or "ask" each time.
UNCHANGED_SHEETS = "include"

TARIFF_MAX = 100.01                              # upper discount limit used when the notes give none
MAX_NOTE_CHARS = 500                             # a note longer than this is cut short in the remarks column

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
    "new_vehicle_makes", "new_rto_list", "product", "sub_product", "policy_type", "fuel_type", "vehicle_age_min",
    "vehicle_age_max", "make_model_class", "is_ncb", "is_cpa", "is_zd", "cc_min", "cc_max", "add_tnc",
    "tariff_min", "tariff_max",
]


OUTPUT_FOLDER = "rsa"            # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="rsa", script="rsa_gcv4w")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
class EmptySheet(GridError):
    """A sheet that cannot be used at all (no header, no clusters, no weight bands): the caller leaves it out or asks."""


def _text(v):
    return "" if v is None else str(v).replace(" ", " ").replace("​", "").strip()


def _col_letter(idx):
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx + 1)


def read_workbook(path):
    """Open with values only. NOT read-only mode: the sheets have merged note cells and only the normal mode keeps them intact."""
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def sheet_rows(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


def label_key(s):
    """A label without spaces, punctuation and capitals: 'Tonnage Band' and 'tonnage  band' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def is_rate_cell(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v.strip().upper() in ZERO_WORDS)


# ---- weight bands ("A. 0 to 2.3 Ton" -> cc_min / cc_max in kg)
def _limits(label):
    """'A. 0 to 2.3 Ton' -> (0, 2.3, 1000); '48+ Ton' -> (48, None, 1000); 'Upto 2 T' -> (0, 2, 1000); None if unreadable.
    The last number is the multiplier to kg (1000 for tonnes, 1 when the label says kg)."""
    t = re.sub(r"^\s*[A-Za-z]\s*[.)]\s+", "", str(label))
    scale = 1.0 if re.search(r"\bkgs?\b", t, re.I) else 1000.0
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:to|-|–|—)\s*(\d+(?:\.\d+)?)", t, re.I)
    if m:
        lo, hi = float(m.group(1)), float(m.group(2))
        return (lo, hi, scale) if hi > lo else None
    m = (re.search(r"(\d+(?:\.\d+)?)\s*\+", t)
         or re.search(r"(\d+(?:\.\d+)?)\s*(?:tons?|tonnes?|t|kgs?)?\s*(?:and\s+|&\s+|or\s+)?(?:above|over|more|plus|onwards?|upwards?)\b", t, re.I)
         or re.search(r"(?:above|over|more than|greater than|>=|>)\s*(\d+(?:\.\d+)?)", t, re.I))
    if m:
        return float(m.group(1)), None, scale
    m = re.search(r"(?:upto|up to|below|under|less than|<=|<)\s*(\d+(?:\.\d+)?)", t, re.I)
    if m:
        return 0.0, float(m.group(1)), scale
    return None


def resolve_band(label, ask):
    """(cc_min, cc_max, low_kg, high_kg or None) of a weight band label; asks once if the label cannot be read."""
    got = _limits(label)
    if got is None:
        def check(a):
            g = _limits(a)
            if g is None:
                raise ValueError("Type it like 7.5-12 (tonnes), 0-2.3, or 48+ for no upper limit.")
            return g
        key = ("band", label_key(label))
        if key not in ask.memory:
            ask.memory[key] = ask.text(f"cannot read the weight band '{label}'",
                                       question=f"I can't read the weight limits in the band '{_text(label)}'. "
                                                f"Type its limits in tonnes, like 7.5-12 (or 48+ for no upper limit):",
                                       validate=check)
            ask.decide(f"weight band '{_text(label)}' -> limits typed by you")
        got = ask.memory[key]
    lo, hi, scale = got
    lo_kg, hi_kg = lo * scale, (hi * scale if hi is not None else None)
    cc_min = 0 if lo_kg == 0 else round(lo_kg + 0.01, 2)
    cc_max = round(hi_kg + 0.01, 2) if hi_kg is not None else KG_OPEN_END
    return cc_min, cc_max, lo_kg, hi_kg


# ---- the rules written in the notes under each sheet
# The notes are plain text that Royal rewrites from month to month. Every note (one cell) is run through the patterns
# below; the words a pattern understands are used up. Whatever is left that still holds a number is either a
# region-specific discount note or something this script did not understand. Neither is guessed at and neither stops the
# run: the rows they may affect get "Manual Review Required: [the note]" in the remarks column, so they can be taken up
# with Royal and mapped by hand afterwards.
# Notes (or what is left of a note after the patterns below used up their words) that need no action: they say how the grid is built and the script builds its rows the same way.  Anything else
# that holds words and no number is flagged like a note with a number (the user, 18 Nov 2026: 'Eicher make is not allowed in Gujarat' was dropped in silence).
STANDING_STRICT = True      # a standing phrase covers its own words only (the shared unknown_notes, 18 Nov 2026)
STANDING_NOTES = [
    "Note",
    "The above payout grid is applicable for TATA & AL makes",
    "The above payout grid (old) is applicable for business sourced without Nil Dep",
    "Business sourced",
    "No other payout will provided apart from the above mentioned grid",
]
STANDING_WHY = {
    "Note": "the heading of the notes",
    "The above payout grid is applicable for TATA & AL makes": "applied by the layout: the grid's cell is the TATA & AL payout, the other makes are worked out from it with the notes' cuts",
    "The above payout grid (old) is applicable for business sourced without Nil Dep": "applied by the layout: the grid's Old cell is the payout without Nil Dep, the Nil Dep rows take the note's cut",
    "Business sourced": "what is left of 'Business sourced with Nil Dep - payout will be N% lower' after that rule was applied",
    "No other payout will provided apart from the above mentioned grid": "a statement that the grid is all there is: nothing to apply",
}
_N = r"\d+(?:\.\d+)?"
_TON = r"(?:tons?|tonnes?|tonnages?|t)\b"
_LOWERS = r"lower|less|lesser|reduced|reduction|deducted|deduction|lowered|decreased|decrease"
_HIGHERS = r"higher|more|extra|increased|increase|additional|added|plus"
# an adjustment, however it is worded: "2% lower", "lower by 2%", "reduced by 2", "deduction of 2%", "extra 2%"
_ADJ = (rf"(?:(?P<n1>{_N})\s*%\s*(?P<d1>{_LOWERS}|{_HIGHERS})\b"
        rf"|(?P<d2>{_LOWERS}|{_HIGHERS})\b\s*(?:by|of)?\s*(?P<n2>{_N})\s*%?)")
_THAN = r"(?:\s+than\s+(?:the\s+)?(?:current|old|existing|above)\s+grid)?"
_DATE = r"(?P<d>\d{1,2})\s*(?:st|nd|rd|th)?(?:\s+|\s*[-/.]\s*)(?P<m>[a-z]{3,9}|\d{1,2})(?:\.?\s*,?\s*|\s*[-/.]\s*)(?P<y>\d{4})"
_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
          "eleven": 11, "twelve": 12, "fifteen": 15, "twenty": 20}

# "All new CV [upto 12 ton] - payout will be 2% lower than the current grid"
P_NEW = re.compile(rf"all\s+new\s+cv(?:\s+(?:up\s*to|upto|below|under|less\s+than)\s*(?P<x>{_N})\s*{_TON})?\s*[-–:,]*\s*"
                   rf"(?:the\s+)?(?:payout\s+)?(?:will\s+be\s+|is\s+|shall\s+be\s+|would\s+be\s+)?{_ADJ}{_THAN}", re.I)
# "For GVW above 12 ton - payout will be 1% lower than the current grid"  /  "... the payout will be same for old & new"
P_NEW_ABOVE = re.compile(rf"for\s+(?:gvw\s+|weight\s+)?(?:above|over|more\s+than|greater\s+than)\s*(?P<x>{_N})\s*{_TON}\s*[-–:,]*\s*"
                         rf"(?:the\s+)?(?:payout\s+)?(?:will\s+be\s+|is\s+)?(?:{_ADJ}{_THAN}"
                         rf"|(?:the\s+)?(?P<same>same)(?:\s+for\s+old\s*(?:&|and)\s*new)?)", re.I)
# "(If the current payout is less than 10% then same payout as current grid will be maintained)"
P_KEEP = re.compile(rf"\(?\s*(?:if\s+)?(?:the\s+)?current\s+payout\s+is\s+(?:less\s+than|below|under|upto|up\s+to)\s*(?P<t>{_N})\s*%\s*,?\s*"
                    rf"(?:then\s+)?(?:the\s+)?same\s+payout(?:\s+as\s+(?:the\s+)?(?:current|old|existing)\s+grid)?"
                    rf"(?:\s+will\s+be\s+maintained)?\s*\)?", re.I)
# "For Eicher Make - payout will be 3% lower"  /  "For other makes - payout will be 5% lower"  /  "For Eicher make - deduction of 3%"
P_MAKE = re.compile(rf"for\s+(?P<who>[a-z][a-z &,/]*?)\s+makes?\s*[-–:,]*\s*(?:the\s+)?(?:payout\s+)?(?:will\s+be\s+|is\s+)?{_ADJ}{_THAN}", re.I)
# "Deduction of 3% for Eicher make"
P_MAKE2 = re.compile(rf"(?:payout\s+)?(?:deduction|reduction)\s+of\s+(?P<n>{_N})\s*%?\s+(?:for|on)\s+(?P<who>[a-z][a-z &,/]*?)\s+makes?", re.I)
# "Business sourced with Nil Dep - payout will be 2% lower"
P_ZD = re.compile(rf"\bwith\s+(?:(?:nil|zero)[\s\-]*dep\w*|z\.?d\b)\s*[-–:,]*\s*(?:the\s+)?(?:payout\s+)?(?:will\s+be\s+|is\s+)?{_ADJ}{_THAN}", re.I)      # ZD, Zero Dep, Nil Dep ... are one thing (the user, 2 Dec 2026)
# "Discounts for Tata & AL makes will be at max 86% for all tonnages, for discount less than 81% additional 2% payout"
P_TATA = re.compile(rf"discounts?\s+for\s+tata[^.%]*?at\s+max(?:imum)?\s*(?P<mx>{_N})\s*%[^.%]*?(?:less\s+than|below|under)\s*(?P<lo>{_N})\s*%\s*,?\s*"
                    rf"additional\s*(?P<ex>{_N})\s*%\s*(?:payout)?", re.I)
# "Discounts for Eicher and others will be at max 81%, no additional payouts applicable"
P_OTHER_MAX = re.compile(rf"discounts?\s+for\s+eicher\s*(?:&|and)\s*others?(?:\s+makes?)?\s+will\s+be\s+at\s+max(?:imum)?\s*(?P<mx>{_N})\s*%"
                         rf"(?:\s*,?\s*no\s+additional\s+payouts?\s+(?:applicable|will\s+be\s+(?:given|provided)))?", re.I)
# "This is effective from 22nd Oct 2026"  /  "The existing 1st Oct 2026 grid continues"  /  "valid till 31 Mar 2027"
P_EFF = re.compile(rf"(?:this\s+(?:is\s+)?)?(?:(?:effective|with\s+effect|w\.?e\.?f\.?)\s*(?:from\s+|date\s*[-:]?\s*)?|(?:applicable|valid)\s+from\s+)(?:the\s+)?{_DATE}", re.I)
P_CONT = re.compile(rf"(?:the\s+)?(?:existing|current|previous|old|earlier)\s+(?:{_DATE}\s+)?grid\s+(?:continues?|remains?|will\s+continue|stays?|is\s+continued)", re.I)
P_VALID = re.compile(rf"valid\s+(?:till|until|upto|up\s+to|through)\s+(?:the\s+)?{_DATE}", re.I)

_MAKE_KEY = {"eicher": "eicher_cut", "tata": "tata_cut", "al": "tata_cut", "ashok": "tata_cut", "leyland": "tata_cut",
             "other": "other_cut", "others": "other_cut"}
_FILLER = {"and", "the", "all", "of", "make", "makes", "for"}


def _who_keys(who):
    """{'eicher_cut'} for 'Eicher', {'other_cut'} for 'other', {'tata_cut'} for 'Tata & AL' ... None if a word is not a known make group."""
    words = [w for w in re.findall(r"[a-z]+", who.lower()) if w not in _FILLER]
    keys = {_MAKE_KEY.get(w) for w in words}
    return None if (not words or None in keys) else keys


def _adj(m):
    """The signed cut of a P_... match: positive = points taken off the grid cell, negative = added."""
    first = m.group("n1") is not None
    n, d = (m.group("n1"), m.group("d1")) if first else (m.group("n2"), m.group("d2"))
    return float(n) if re.fullmatch(_LOWERS, d, re.I) else -float(n)


def _normalise(item):
    """One note cell as a single line, with "three percent" / "3 points" / "of three" turned into "3%" / "of 3"."""
    t = re.sub(r"\s+", " ", _text(item)).strip()
    words = "|".join(_WORDS)
    t = re.sub(rf"\b({words})\b(?=\s*(?:%|percent|per\s*cent|points?|pts?)\b)", lambda m: str(_WORDS[m.group(1).lower()]), t, flags=re.I)
    t = re.sub(rf"\b(of|by)\s+({words})\b", lambda m: f"{m.group(1)} {_WORDS[m.group(2).lower()]}", t, flags=re.I)
    return re.sub(rf"({_N})\s*(?:percent|per\s*cent|pct|ppt|points?|pts?)\b", r"\1%", t, flags=re.I)


def _note_date(m):
    sep = "/" if m.group("m").isdigit() else " "
    try:
        return parse_ddmmyyyy(f"{m.group('d')}{sep}{m.group('m')}{sep}{m.group('y')}")
    except ValueError:
        return None


def _take(pattern, state, accept=None):
    """The matches of `pattern` in the part of a note not yet understood; those characters are then used up."""
    hits = []
    for m in pattern.finditer("".join(state)):
        if accept is not None and not accept(m):
            continue
        hits.append(m)
        for i in range(m.start(), m.end()):
            state[i] = " "
    return hits


RULE_TEXT = {
    "keep_below": "the payout at or below which New CV stays unreduced",
    "eicher_cut": "the payout reduction for Eicher make",
    "other_cut": "the payout reduction for other makes",
    "zd_cut": "the payout reduction for Nil Dep business",
    "tata_discount": "the maximum discount and the extra payout for Tata & AL makes",
    "other_max": "the maximum discount for Eicher and other makes",
}
# which output rows go without a rule the notes did not give: the arguments of rows_where()
MISSING_SCOPE = {
    "keep_below": {"new_only": True}, "eicher_cut": {"makes": {MAKE_EICHER}}, "other_cut": {"makes": {MAKE_OTHERS}},
    "zd_cut": {"zd": {"YES"}}, "tata_discount": {"makes": {MAKE_TATA_AL}}, "other_max": {"makes": {MAKE_EICHER, MAKE_OTHERS}},
}
_STATE_ABBR = {"MP": ("madhyapradesh",), "UP": ("uttarpradesh", "eastup", "westup"), "RJ": ("rajasthan",), "HR": ("haryana",),
               "PB": ("punjab",), "TN": ("tamilnadu",), "AP": ("andhrapradesh",), "KA": ("karnataka",), "KL": ("kerala",),
               "WB": ("westbengal",), "MH": ("maharashtra", "maharastra"), "GJ": ("gujarat",), "OD": ("odisha",),
               "JH": ("jharkhand",), "BR": ("bihar",), "CG": ("chattisgarh", "chhattisgarh"), "TS": ("telangana",)}


class Reading:
    """What one sheet's notes say - and what in them could not be turned into logic."""

    def __init__(self):
        self.rules, self.effective, self.continues = {}, None, False
        self.region_notes, self.unread, self.missing = [], [], []
        self.words = []                    # (note text, what is left of it) of the notes whose leftover holds words but no number: build() asks unknown_notes whether they are standing
        self.new_spec = {"main": None, "above": None, "text": ""}


def _believable(key, v):
    return -50 <= v <= 100 if key.endswith("_cut") else 0 <= v <= 100


def read_rules(items, geo_words=()):
    """Read the notes of one sheet (a list of note texts, one per cell) into a Reading. Nothing is asked and nothing is guessed:
    a rule the notes do not give - or give in words that are not understood - gets a neutral value (no reduction, no extra,
    no discount band) and its name goes to .missing; text with numbers that matches no rule goes to .unread, and a note
    about maximum discounts for particular places to .region_notes. The caller flags, in the remarks column, the rows each
    of these may affect."""
    out, got, new_texts = Reading(), {}, []
    new_main = new_above = None
    for item in items:
        text = _normalise(item)
        if not text:
            continue
        state = list(text)
        lead = re.match(r"\s*\d+\s*[.)]\s*", text)                       # the note's own number: "7."
        for i in range(lead.end() if lead else 0):
            state[i] = " "
        for m in _take(P_TATA, state):
            got.update(tata_max=float(m["mx"]), tata_below=float(m["lo"]), tata_extra=float(m["ex"]))
        for m in _take(P_OTHER_MAX, state):
            got["other_max"] = float(m["mx"])
        for m in _take(P_NEW, state):
            new_main = (float(m["x"]) if m["x"] else None, _adj(m))
            new_texts.append(text)
        for m in _take(P_NEW_ABOVE, state):
            new_above = (float(m["x"]), 0.0 if m["same"] else _adj(m))
            new_texts.append(text)
        for m in _take(P_KEEP, state):
            got["keep_below"] = float(m["t"])
        for m in _take(P_MAKE, state, lambda m: _who_keys(m["who"]) is not None):
            for key in _who_keys(m["who"]):
                got[key] = _adj(m)
        for m in _take(P_MAKE2, state, lambda m: _who_keys(m["who"]) is not None):
            for key in _who_keys(m["who"]):
                got[key] = float(m["n"])
        for m in _take(P_ZD, state):
            got["zd_cut"] = _adj(m)
        for m in _take(P_CONT, state):
            out.continues = True
        for m in _take(P_EFF, state, lambda m: _note_date(m) is not None):          # an impossible date stays unread
            out.effective = _note_date(m)
        _take(P_VALID, state)                                            # understood, not used
        left = re.sub(r"\s+", " ", "".join(state)).strip(" .,;:-–()")
        if left and not re.search(r"\d", left) and re.search(r"[A-Za-z]{3,}", left):
            out.words.append((text, left))                                   # 'Eicher make is not allowed in Gujarat': words, no number - it used to be dropped in silence (18 Nov 2026)
        if re.search(r"\d", left):
            words = set(re.findall(r"[a-z]+", left.lower()))
            geography = re.search(r"\b(?:rtos?|rto's|states?|clusters?|mp|ncr)\b", left, re.I) or words & set(geo_words)
            if geography and re.search(r"\bdis?count|\bdicount", left, re.I):    # "Discounts ... in the RTOs of MP & Rajasthan ..."
                out.region_notes.append(text)
            else:
                out.unread.append(text)
    got = {k: v for k, v in got.items() if _believable(k, v)}
    main = new_main if new_main and _believable("new_cut", new_main[1]) else None
    above = new_above if new_above and _believable("new_cut", new_above[1]) else None
    out.new_spec = {"main": main, "above": above, "text": " ".join(dict.fromkeys(new_texts))}
    rules = {"tata_cut": got.get("tata_cut", 0.0)}
    for k in ("eicher_cut", "other_cut", "zd_cut"):
        rules[k] = got.get(k, 0.0)
        if k not in got:
            out.missing.append(k)
    rules["keep_below"] = got.get("keep_below", 0.0)
    if "keep_below" not in got and (main or above):
        out.missing.append("keep_below")
    if all(k in got for k in ("tata_max", "tata_below", "tata_extra")) and got["tata_below"] < got["tata_max"]:
        rules.update(tata_max=got["tata_max"], tata_below=got["tata_below"], tata_extra=got["tata_extra"])
    else:
        rules.update(tata_max=None, tata_below=None, tata_extra=0.0)
        out.missing.append("tata_discount")
    rules["other_max"] = got.get("other_max")
    if rules["other_max"] is None:
        out.missing.append("other_max")
    out.rules = rules
    return out


def new_cut_for(spec, lo_kg, hi_kg):
    """(New CV cut of one weight band, why that band is not reduced - or None). Only what the note says is applied: a band the
    note does not clearly cover gets no cut and a reason, which the caller turns into a manual-review flag."""
    main, above = spec["main"], spec["above"]
    if not main and not above:
        return 0.0, "the New CV payout reduction was not found in the notes, so New is not reduced"
    if main and main[0] is None and not above:
        return main[1], None

    def within(limit_t):                                                 # the band lies at or below the limit
        return hi_kg is not None and hi_kg <= limit_t * 1000 + 0.5

    def beyond(limit_t):                                                 # the band lies at or above the limit
        return lo_kg >= limit_t * 1000 - 0.5

    if main and above:
        a, b = sorted((main[0] if main[0] is not None else above[0], above[0]))
        if within(a):
            return main[1], None
        if beyond(b):
            return above[1], None
        return 0.0, f"this weight band crosses or falls between the weight limits of the New CV note ({a:g} / {b:g} ton), so New is not reduced"
    if main:
        if within(main[0]):
            return main[1], None
        return 0.0, f"the New CV note only gives a reduction for up to {main[0]:g} ton, so heavier bands are not reduced"
    if beyond(above[0]):
        return above[1], None
    return 0.0, f"the New CV note only gives a reduction for above {above[0]:g} ton, so lighter bands are not reduced"


def make_groups(rules):
    """[(make, points added to the grid cell, [(tariff_min, tariff_max, extra points)])] for one sheet's rules. Discount limits
    the notes did not give become one band up to TARIFF_MAX."""
    o_hi = round(rules["other_max"] + 0.01, 2) if rules["other_max"] is not None else TARIFF_MAX
    if rules["tata_max"] is not None:
        t_lo, t_hi = round(rules["tata_below"] + 0.01, 2), round(rules["tata_max"] + 0.01, 2)
        tata_tiers = [(t_lo, t_hi, 0.0), (0.0, t_lo, rules["tata_extra"])]
    else:
        tata_tiers = [(0.0, TARIFF_MAX, 0.0)]
    return [(MAKE_TATA_AL, -rules["tata_cut"], tata_tiers),
            (MAKE_EICHER, -rules["eicher_cut"], [(0.0, o_hi, 0.0)]),
            (MAKE_OTHERS, -rules["other_cut"], [(0.0, o_hi, 0.0)])]


def _pm(cut):
    return "0" if cut == 0 else (f"-{cut:g}" if cut > 0 else f"+{-cut:g}")


def rules_line(rd):
    rules, spec = rd.rules, rd.new_spec
    main, above = spec["main"], spec["above"]
    if main and above:
        a = main[0] if main[0] is not None else above[0]
        new = f"{_pm(main[1])} up to {a:g} T, {_pm(above[1])} above {above[0]:g} T"
    elif main:
        new = _pm(main[1]) if main[0] is None else f"{_pm(main[1])} up to {main[0]:g} T only"
    elif above:
        new = f"{_pm(above[1])} above {above[0]:g} T only"
    else:
        new = "not found"
    tata = f"TATA & AL {_pm(rules['tata_cut'])} | " if rules["tata_cut"] else ""
    disc = (f"TATA & AL: discount up to {rules['tata_max']:g}, +{rules['tata_extra']:g} below {rules['tata_below']:g}"
            if rules["tata_max"] is not None else "TATA & AL: discount limits not found")
    other = f"Eicher & others: discount up to {rules['other_max']:g}" if rules["other_max"] is not None else "Eicher & others: discount limit not found"
    when = f" | effective {rd.effective:%d/%m/%Y}" if rd.effective else ""
    when += " | note says the existing grid continues" if rd.continues else ""
    return (f"new CV {new} (cells of {rules['keep_below']:g} or less stay) | Nil Dep {_pm(rules['zd_cut'])} | {tata}"
            f"Eicher {_pm(rules['eicher_cut'])} | other makes {_pm(rules['other_cut'])} | {disc} | {other}{when}")


def note_scope(text, reg):
    """(clusters, make groups) a note may concern. Clusters: the ones it names (a state name or abbreviation brings in all of that
    state's clusters); if it names none the script can match - or names a place it cannot place, such as NCR - None = the
    whole sheet. Make groups: the ones it names, None = all. A superset is flagged, never a subset."""
    compact = note_key(text)
    hit = set()
    for name in reg.states:
        k = note_key(name)
        if len(k) >= 4 and k in compact:
            hit.add(name)
    for label in set(reg.states.values()):
        k = note_key(label)
        if len(k) >= 4 and k in compact:
            hit |= {c for c, s in reg.states.items() if s == label}
    for m in re.finditer(r"\b(" + "|".join(_STATE_ABBR) + r")\b", text):         # capitals only: "up to" is not UP
        hit |= {c for c, s in reg.states.items() if note_key(s) in _STATE_ABBR[m.group(1)]}
    clusters = None if (not hit or re.search(r"\b(?:NCR|NCT)\b", text)) else hit
    low = text.lower()
    makes = set()
    if re.search(r"\btata\b|\bal\b|ashok|leyland", low):
        makes.add(MAKE_TATA_AL)
    if re.search(r"\beicher\b", low):
        makes.add(MAKE_EICHER)
    if re.search(r"\bothers?\b", low):
        makes.add(MAKE_OTHERS)
    if re.search(r"\ball\s+makes?\b", low):
        makes = set()
    return clusters, (makes or None)


def rows_where(sheet, rto_names=None, makes=None, new_only=False, zd=None, bands=None):
    """A function of the output frame: the rows of one sheet, narrowed by cluster, make group, New business, Nil Dep, weight band."""
    def fn(df):
        m = np.array(df["_sheet"] == sheet, dtype=bool)
        if rto_names is not None:
            m = m & np.array(df["new_rto_list"].isin(rto_names), dtype=bool)
        if makes is not None:
            m = m & np.array(df["new_vehicle_makes"].isin(makes), dtype=bool)
        if new_only:
            m = m & np.array(df["add_tnc"] == "New", dtype=bool)
        if zd is not None:
            m = m & np.array(df["is_zd"].isin(zd), dtype=bool)
        if bands is not None:
            m = m & np.array(df["cc_min"].isin(bands), dtype=bool)
        return m
    return fn


# ---- one sheet
class Region:
    """One sheet: weight bands down the side (an Old row, sometimes a New row, per band) and clusters across."""

    def __init__(self, sheet, rows, head, ask, fuels, title_row=0):
        self.sheet, self.rows, self.ask, self.head, self.fuels = sheet, rows, ask, head, fuels
        header = rows[head]
        self.age_col = next((j for j, v in enumerate(header) if j > 0 and label_key(v) == "age"), None)
        self.default_kind = "old"
        if self.age_col is None:
            self.default_kind = ask.choose(
                f"'{sheet}': no 'Age' column in the header row {head + 1}",
                [("Every row is Old business (age 1+); New is worked out from the notes", "old"),
                 ("Every row is New business (age 0-1)", "new")],
                question=f"'{sheet}' has no 'Age' column. What do its rows hold?", short=f"{sheet}: no Age column",
                memo=("noage", sheet))
        first = (self.age_col if self.age_col is not None else 0) + 1
        self.region = (_text(rows[title_row][first]) if len(rows) > title_row and len(rows[title_row]) > first else "") or sheet
        self.bands, self.order = {}, []
        for r in range(head + 1, len(rows)):
            row = rows[r]
            label = _text(row[0]) if row else ""
            age_text = _text(row[self.age_col]) if (self.age_col is not None and row and self.age_col < len(row)) else ""
            if not label and age_text and self.order:                       # a band name merged over its Old / New rows
                label = self.order[-1]
            has_numbers = any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in row[first:])
            if not label or not (re.search(r"\d", label) or has_numbers):   # a band is named with numbers, or at least has some
                if self.order:
                    if self._band_follows(r + 1, first):
                        continue                                            # a blank row inside the table: the weight bands go on below it
                    break                                                   # the first blank or non-band row that no band follows ends the table
                continue
            kind = self._kind(age_text, r, label)
            if kind is None:
                continue
            slot = self.bands.setdefault(label, {})
            if kind in slot:
                keep = ask.choose(f"'{sheet}': the band '{label}' has two {kind.upper()} rows (rows {slot[kind] + 1} and {r + 1})",
                                  [("Use the first of them", "first"), ("Use the last of them", "last")],
                                  question=f"'{sheet}' has the band '{label}' twice for {kind.upper()} business (rows {slot[kind] + 1} "
                                           f"and {r + 1}). Which one should I use?",
                                  short=f"{sheet}: repeated '{label}' {kind.upper()} row", memo=("dupband", sheet, label, kind))
                if keep == "first":
                    continue
            slot[kind] = r
            if label not in self.order:
                self.order.append(label)
        if not self.order:
            raise EmptySheet(f"'{sheet}': no weight-band rows found under the header row {head + 1}")
        self.last_band_row = max(r for slot in self.bands.values() for r in slot.values())
        self.clusters, self.no_data = [], []
        for j, v in enumerate(header):
            if j < first or not _text(v):
                continue
            has_rates = any(j < len(rows[r]) and is_rate_cell(rows[r][j]) for slot in self.bands.values() for r in slot.values())
            (self.clusters if has_rates else self.no_data).append((j, _text(v)))
        if not self.clusters:
            raise EmptySheet(f"'{sheet}': no cluster column with rates under the header row {head + 1}")
        named = {j for j, _ in self.clusters} | {j for j, _ in self.no_data}
        self.unnamed = [j for j in range(first, max(len(rows[r]) for r in range(head, self.last_band_row + 1)))
                        if j not in named and any(j < len(rows[r]) and isinstance(rows[r][j], (int, float))
                                                  and not isinstance(rows[r][j], bool) and rows[r][j] != 0
                                                  for slot in self.bands.values() for r in slot.values())]
        above = rows[head - 1] if head > 0 else []
        self.states = {name: (_text(above[j]) if j < len(above) else "") for j, name in self.clusters}   # cluster -> state label
        notes = []                                                          # one item per cell: a note can run over several lines
        for r in range(self.last_band_row + 1, min(len(rows), self.last_band_row + 80)):
            for v in rows[r]:
                if isinstance(v, str) and _text(v):
                    notes.append(_text(v))
        self.notes = notes
        words = set()                                                       # state / cluster names: they tell a region note from other text
        for row in (rows[head - 1] if head > 0 else [], header):
            for v in row[first:]:
                words |= {w for w in re.findall(r"[a-z]+", _text(v).lower()) if len(w) >= 4}
        self.geo_words = words - {"rest", "india", "other", "others"}

    def _band_follows(self, start, first):
        """True when the next non-blank row from `start` is a weight-band row of this table (a band label and at least three numbers in the cluster columns): notes under the table are not."""
        for i in range(start, len(self.rows)):
            row = self.rows[i]
            if not any(_text(v) for v in (row or [])):
                continue
            label = _text(row[0]) if row else ""
            age_text = _text(row[self.age_col]) if (self.age_col is not None and self.age_col < len(row)) else ""
            numbers = sum(1 for v in row[first:] if isinstance(v, (int, float)) and not isinstance(v, bool))
            return bool((label or age_text) and numbers >= 3 and (label_key(age_text).startswith(("old", "new")) or self.age_col is None))
        return False

    def _kind(self, age_text, r, label):
        if self.age_col is None:
            return self.default_kind
        t = label_key(age_text)
        if t.startswith("old"):
            return "old"
        if t.startswith("new"):
            return "new"
        return self.ask.choose(
            f"'{self.sheet}' row {r + 1}: the age label {age_text!r} is neither Old nor New",
            [("Treat these rows as Old business (age 1+)", "old"), ("Treat these rows as New business (age 0-1)", "new"),
             ("Leave these rows out of the upload", None)],
            question=f"'{self.sheet}' row {r + 1} ('{label}') has the age label {age_text!r}, which is neither Old nor New. What is it?",
            short=f"age label {age_text!r}", memo=("age", t))

    def rate(self, r, j):
        """The cell as a payout in percent (0.34 in the grid -> 34)."""
        row = self.rows[r]
        v = row[j] if j < len(row) else None
        addr = f"'{self.sheet}'!{_col_letter(j)}{r + 1}"
        kind, x = read_number(self.ask, addr, v, "fraction", "a payout such as 0.34 (= 34%)", zero_words=ZERO_WORDS)
        return round(x * 100, 4) if kind == "num" else 0.0


def find_header(rows):
    """(row index, column index) of the weight-band header cell ('Tonnage Band'), wherever it sits in the first rows, or (None, 0)."""
    for i, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        for c0, v in enumerate(row or []):
            t = _text(v)
            k = label_key(t)
            short = len(t) <= 30                                                 # a note that mentions "tonnages" is not the header
            if t and short and ("tonnage" in k or "gvw" in k or "weightband" in k) and sum(1 for x in row[c0 + 1:] if _text(x)) >= 3:
                return i, c0
    return None, 0


UNUSED_SHEETS = []        # (sheet, status, why) of the sheets of this run that no region was read from: build() lists them in 'Unread parts' (find_regions fills it)


def find_regions(wb, ask, log):
    """Every sheet that holds a GCV 4W comprehensive table: its header row is found by the label 'Tonnage Band'."""
    regions, left_out, hidden = [], [], []
    for name in wb.sheetnames:
        if getattr(wb[name], "sheet_state", "visible") != "visible":
            hidden.append(name)                                                  # an old version nobody deleted is not this month's grid
            continue
        rows = sheet_rows(wb, name)
        head, c0 = find_header(rows)
        if head is not None and c0:
            rows = [list(r)[c0:] if r else r for r in rows]                      # the table is read from its own first column on
        looks = "gcv" in label_key(name) and "4w" in label_key(name)
        if head is None:
            if looks:
                pick = ask.choose(f"sheet '{name}' looks like a GCV 4W sheet but has no 'Tonnage Band' header",
                                  [("Tell me which row holds the header", "row"), ("Leave this sheet out", None)],
                                  question=f"The sheet '{name}' looks like a GCV 4W sheet, but I can't find a 'Tonnage Band' header "
                                           f"in its first {HEADER_SCAN_ROWS} rows. What should I do?",
                                  short=f"sheet '{name}'", memo=("nohead", name))
                if pick == "row":
                    head = ask.text(f"no header row given for '{name}'", question=f"Which row of '{name}' holds the header "
                                    f"(the one with the cluster names)? Type its row number:",
                                    validate=lambda a: row_number(a, len(rows)) - 1)
                    c0 = 0
            if head is None:
                left_out.append(name)
                continue
        above = [(i, _text(r[0])) for i, r in enumerate(rows[:head]) if r and _text(r[0])]      # the texts in the table's first column above its header: the title, then the fuel label
        title_row = above[-2][0] if len(above) >= 2 else (above[0][0] if above else 0)
        title = above[-2][1] if len(above) >= 2 else (above[0][1] if above else "")
        tk = label_key(title) + label_key(name)
        odd = [w for w, word in (("4W", "4w"), ("GCV", "gcv"), ("COMP (comprehensive)", "comp")) if word not in tk]
        if odd:
            use = ask.choose(f"sheet '{name}' (title {title!r}) does not say {', '.join(odd)}",
                             [("Use it anyway - it is a GCV 4W comprehensive sheet", True), ("Leave this sheet out", False)],
                             question=f"The sheet '{name}' has the title {title!r}, which does not say {', '.join(odd)}. "
                                      f"Is it a GCV 4W comprehensive sheet?", short=f"sheet '{name}' title", memo=("title", name))
            if not use:
                left_out.append(name)
                continue
        fuel_label = above[-1][1] if len(above) >= 2 else ""
        fk = label_key(fuel_label)
        fuels = FUELS
        if fk and "nonev" not in fk:
            fuels = ask.choose(f"sheet '{name}' is labelled {fuel_label!r}, not NON EV",
                               [(f"Write the usual fuels ({', '.join(FUELS)})", FUELS), ("Write Electric rows only", ["Electric"]),
                                ("Leave this sheet out", None)],
                               question=f"The sheet '{name}' says {fuel_label!r} where the other sheets say NON EV. Which fuels do its rows get?",
                               short=f"sheet '{name}' fuel", memo=("fuel", name))
            if fuels is None:
                left_out.append(name)
                continue
        try:
            regions.append(Region(name, rows, head, ask, fuels, title_row))
        except EmptySheet as e:
            pick = ask.choose(str(e), [("Leave this sheet out", None)],
                              question=f"{e}. I can't use this sheet. Leave it out?", short=f"sheet '{name}' unusable")
            left_out.append(name)
    if not regions:
        raise GridError("no GCV 4W comprehensive sheet found - looked for a header cell 'Tonnage Band' in the first "
                        f"{HEADER_SCAN_ROWS} rows of every visible sheet ({wb.sheetnames})")
    for i, a in enumerate(regions):                                              # two sheets with the same clusters = this month's grid and a copy of another month: which one is current is not for a script to guess
        for b in regions[i + 1:]:
            both = {n for _, n in a.clusters} & {n for _, n in b.clusters}
            if both:
                raise GridError(f"the sheets '{a.sheet}' and '{b.sheet}' both hold the clusters {sorted(both)[:4]}{' ...' if len(both) > 4 else ''} - expected one sheet per region; "
                                f"hide or delete the one that is not this month's grid")
    log(f"Sheets used: {[r.sheet for r in regions]}" + (f" | not used: {left_out}" if left_out else "") + (f" | hidden, not read: {hidden}" if hidden else ""))
    UNUSED_SHEETS[:] = [(n, "NOT READ", "no GCV 4W comprehensive table (a 'Tonnage Band' header) was found on this sheet, or you left it out") for n in left_out] + \
                       [(n, "left out on purpose", "a hidden sheet (an older version nobody deleted): never read") for n in hidden]
    return regions


# %% ---------------------------------------------------------------- BUILD
def rto_name(cluster):
    """new_rto_list of a cluster: the prefix + the grid's name with spaces -> underscores (see CLUSTER_NAME_EXCEPTIONS).
    A comma becomes an underscore too: new_rto_list is itself a comma-separated list, so a comma inside a name would split it."""
    special = {label_key(k): v for k, v in CLUSTER_NAME_EXCEPTIONS.items()}
    return rto_cluster(RTO_PREFIX + special.get(label_key(cluster), cluster.replace(",", "_").replace(" ", "_")), cluster)      # the CSV carries the grid's cluster name (apply_cluster_names)


def _row(rto, make, fuel, age, cc, zd, tnc, tariff, rate, dates, sheet=""):
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=PRODUCT, sub_product=SUB_PRODUCT,
        policy_type="Renew", fuel_type=fuel, make_model_class="NA", new_vehicle_makes=make, new_rto_list=rto,
        vehicle_age_min=age[0], vehicle_age_max=age[1], cc_min=cc[0], cc_max=cc[1], sc_min=0, sc_max=999,
        pi_od_rate=0.0, pi_tp_rate=0.0, pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0, pi_net_rate=rate, pi_flat_amount=0,
        pi_vli=0, pi_type=PI_TYPE, tariff_min=tariff[0], tariff_max=tariff[1], is_ncb="NA", is_cpa="NA", is_zd=zd,
        from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc=tnc, remarks="", _sheet=sheet,
    )


def cell_variants(old_base, new_base, adj, extra, rules, new_cut):
    """(Old with Nil Dep, Old without, New) payouts in percent for one cell, one make and one discount band.
    The make's points are added to the grid cell, the extra points only when the cell is above zero; New is the Old
    payout minus new_cut (the cut of this weight band) unless the cell is at or below keep_below; Nil Dep takes zd_cut
    off; nothing goes below zero."""
    old = max(old_base + adj, 0.0) + (extra if old_base > 0 else 0.0)
    zd = max(old - rules["zd_cut"], 0.0)
    if new_base is None:
        core = max(old_base + adj, 0.0)
        core = max(core - new_cut, 0.0) if old_base > rules["keep_below"] else core
        new = core + (extra if old_base > 0 else 0.0)
    else:
        new = max(new_base + adj, 0.0) + (extra if new_base > 0 else 0.0)
    return zd, old, new


def _short(text):
    text = re.sub(r"\s+", " ", str(text)).strip()
    return text if len(text) <= MAX_NOTE_CHARS else text[:MAX_NOTE_CHARS].rstrip() + "..."


def build(grid_path, from_date, to_date, log=say, ask=None, wb=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the grid itself is missing something. The NOTES are never asked about: what they
    say is applied, and what cannot be applied is flagged in the remarks column (see ManualReview)."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if wb is None:
        log(f"Reading {os.path.basename(str(grid_path))}...")
        grid_path, wb = open_file(ask, grid_path, "the RSA workbook", read_workbook, EXCEL_EXTS)
    log(f"Sheets in the workbook: {wb.sheetnames}")
    regions = find_regions(wb, ask, log)
    log(f"new_rto_list = {RTO_PREFIX}<cluster name>   (RTO_PREFIX in the settings, or --prefix)")
    warnings, rows, band_sets, review = [], [], {}, ManualReview()
    for name, status, why in UNUSED_SHEETS:                              # sheets of the workbook that no region was read from: in the review workbook, and a warning for a visible one
        unread_sheet(name, sheet_rows(wb, name), status, why, warnings)

    # ---- what the notes of every sheet say
    readings = {reg.sheet: read_rules(reg.notes, reg.geo_words) for reg in regions}
    for reg in list(regions):
        rd = readings[reg.sheet]
        if rd.continues:
            mode = UNCHANGED_SHEETS
            if mode == "ask":
                mode = ask.choose(f"'{reg.sheet}': its note says the existing grid continues",
                                  [("Write this sheet anyway, with the dates you gave", "include"), ("Leave this sheet out (its rows already exist)", "skip")],
                                  question=f"The note of '{reg.sheet}' says the existing grid continues, so its rates may not be new. What should I do?",
                                  short=f"{reg.sheet}: 'existing grid continues'", memo=("continues", reg.sheet))
            if mode == "skip":
                log(f"'{reg.sheet}': its note says the existing grid continues - left out")
                regions.remove(reg)
            else:
                log(f"'{reg.sheet}': its note says the existing grid continues - written anyway (UNCHANGED_SHEETS = '{UNCHANGED_SHEETS}')")
    if not regions:
        raise GridError("nothing to write - every sheet was left out")

    for reg in regions:
        rd = readings[reg.sheet]
        rules = rd.rules
        groups = make_groups(rules)
        bands = [(label, resolve_band(label, ask)) for label in reg.order]
        ordered = sorted((b for _, b in bands), key=lambda b: b[2])
        problems = []
        if ordered[0][2] != 0:
            problems.append(f"the lowest band starts at {ordered[0][2] / 1000:g} T, not at 0")
        for a, b in zip(ordered, ordered[1:]):
            if a[3] is None or abs(a[3] - b[2]) > 0.5:
                problems.append(f"a band ends at {('open' if a[3] is None else f'{a[3] / 1000:g} T')} but the next starts at {b[2] / 1000:g} T")
        if ordered[-1][3] is not None:
            problems.append(f"the highest band stops at {ordered[-1][3] / 1000:g} T (no 'and above' band)")
        if problems and not ask.choose(
                f"'{reg.sheet}': the weight bands do not join up: {'; '.join(problems)}",
                [("Carry on with the bands as they are", True), ("Stop so I can look at the grid", False)],
                question=f"In '{reg.sheet}' the weight bands do not join up ({'; '.join(problems)}). What should I do?",
                short=f"{reg.sheet}: weight bands", memo=("bandjoin", reg.sheet)):
            raise GridError(f"stopped by you - '{reg.sheet}' weight bands do not join up")
        band_sets[reg.sheet] = {(b[0], b[1]) for _, b in bands}
        n_new = sum(1 for label in reg.order if "new" in reg.bands[label])
        log(f"'{reg.sheet}' ({reg.region}): {len(reg.clusters)} clusters x {len(reg.order)} weight bands, fuels {', '.join(reg.fuels)}"
            + (f"; New rows in the grid for {n_new} band(s), New worked out from the notes for the rest" if n_new else
               "; Old rows only - New worked out from the notes"))
        log(f"    rules from the notes: {rules_line(rd)}")
        for j, name in reg.no_data:
            warnings.append(f"'{reg.sheet}' column {_col_letter(j)} ('{name}') has a header but no rates - left out")
        for j in reg.unnamed:
            warnings.append(f"'{reg.sheet}' column {_col_letter(j)} has rates but no cluster name in the header - its rates are NOT in the output")

        # ---- what in the notes could not be applied: flagged on the rows it may affect, never guessed
        rto_of = lambda clusters: None if clusters is None else {rto_name(c) for c in clusters}
        for text in rd.region_notes:                                     # a different maximum discount for particular places / weights
            clusters, makes = note_scope(text, reg)
            review.flag(_short(text), rows_where(reg.sheet, rto_of(clusters), makes))
        for text in rd.unread:                                           # text with a number that matches no rule
            clusters, _ = note_scope(text, reg)
            review.flag(_short(text), rows_where(reg.sheet, rto_of(clusters), None))
        for text, left in rd.words:                                      # words but no number: standing (the layout of the grid) or flagged - never dropped in silence
            if unknown_notes([left], STANDING_NOTES, min_len=4):
                clusters, makes = note_scope(text, reg)
                review.flag(_short(text), rows_where(reg.sheet, rto_of(clusters), makes))
        for key in rd.missing:                                           # a rule the notes did not give
            review.flag(f"{reg.sheet}: {RULE_TEXT[key]} not found or not readable in the notes, so it was not applied",
                        rows_where(reg.sheet, **MISSING_SCOPE[key]))
        if rd.effective and rd.effective != from_date and not rd.continues:
            review.flag(f"{reg.sheet}: the note says it is effective from {rd.effective:%d/%m/%Y} but these rows carry from_date {from_date:%d/%m/%Y}",
                        rows_where(reg.sheet))
        band_reasons = {}
        for label, (cc_min, cc_max, lo_kg, hi_kg) in bands:
            slot = reg.bands[label]
            if "old" not in slot:
                ask.choose(f"'{reg.sheet}': the band '{label}' has no Old row, so its other cases cannot be worked out",
                           [("Leave this weight band out of the upload", None)],
                           question=f"'{reg.sheet}': the band '{label}' has only a New row. I can't work out the Old and Nil Dep rows "
                                    f"from it. Leave this weight band out?", short=f"{reg.sheet}: band '{label}' without Old row",
                           memo=("noold", reg.sheet, label))
                continue
            new_cut, reason = new_cut_for(rd.new_spec, lo_kg, hi_kg)
            if reason:
                band_reasons.setdefault(reason, set()).add(cc_min)
            for j, cluster in reg.clusters:
                rto = rto_name(cluster)
                old_base = reg.rate(slot["old"], j)
                new_base = reg.rate(slot["new"], j) if "new" in slot else None
                for make, adj, tiers in groups:
                    for t_lo, t_hi, extra in tiers:
                        zd, old, new = cell_variants(old_base, new_base, adj, extra, rules, new_cut)
                        for fuel in reg.fuels:
                            for age, z, tnc, rate in ((OLD_AGE, "YES", "Old", zd), (OLD_AGE, "NO", "Old", old), (NEW_AGE, "NA", "New", new)):
                                rows.append(_row(rto, make, fuel, age, (cc_min, cc_max), z, tnc, (t_lo, t_hi), rate, dates, reg.sheet))
        for reason, cc_mins in band_reasons.items():                     # weight bands the New CV note does not clearly cover
            note = f" Note: {rd.new_spec['text']}" if rd.new_spec["text"] else ""
            review.flag(_short(f"{reg.sheet}: {reason}.{note}"), rows_where(reg.sheet, new_only=True, bands=cc_mins))
    first = next(iter(band_sets))
    for sheet, bs in band_sets.items():
        if bs != band_sets[first]:
            warnings.append(f"'{sheet}' has different weight bands from '{first}' - check both sheets")
    if not rows:
        raise GridError("nothing to write - every part of the workbook was left out")
    df = pd.DataFrame(rows)
    df["id"] = ROW_ID
    df["po_type"] = df["pi_type"]
    df["po_net_rate"] = np.where(df["pi_net_rate"] > 0, (df["pi_net_rate"] - PO_CUT).clip(lower=0), 0.0)
    df["po_od_rate"] = 0.0
    df["po_tp_rate"] = 0.0
    df["po_flat_amount"] = 0
    check_names(df, review, load_masters(ask), log)                      # every RTO / make group written must be in the master lists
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

    def key(d):
        d = d.copy()
        for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "tariff_min", "tariff_max"):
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
    for c in [c for c in OUTPUT_COLUMNS if c not in ("id", "remarks") and c in ref.columns and c + "_ref" in both.columns]:
        if c in KEY_COLUMNS and c not in NUMERIC_COLUMNS:
            continue                                   # part of the key: equal by construction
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
    if len(only_ref):
        by = only_ref.groupby(["fuel_type_ref" if "fuel_type_ref" in only_ref else "fuel_type",
                               "new_vehicle_makes_ref" if "new_vehicle_makes_ref" in only_ref else "new_vehicle_makes"]).size()
        log("    removed rows are: " + "; ".join(f"{n} x {f} / {m}" for (f, m), n in by.head(4).items())
            + "  (rows the earlier upload has and this grid does not, for example Electric rows from another grid)")
    cl_new = sorted(set(mine["new_rto_list"]) - set(ref["new_rto_list"]))
    cl_old = sorted(set(ref["new_rto_list"]) - set(mine["new_rto_list"]))
    if cl_new:
        log(f"    clusters not in the earlier upload ({len(cl_new)}): {cl_new[:8]}{' ...' if len(cl_new) > 8 else ''}"
            f" - their RTO groups must exist in the portal")
    if cl_old:
        log(f"    clusters in the earlier upload but not in this grid ({len(cl_old)}): {cl_old[:8]}{' ...' if len(cl_old) > 8 else ''}")
    return len(only_new), len(only_ref), int(changed.sum())


def report(df, warnings, log=say, ask=None):
    """Print what is about to be written; rows that repeat a key keep the lowest payin (resolve_duplicates). Returns the frame to write."""
    ask = ask or Asker()
    df = resolve_duplicates(df, KEY_COLUMNS, ask)
    log(f"\nRows to write: {len(df):,}   ({df['new_rto_list'].nunique()} clusters, fuels {', '.join(sorted(df['fuel_type'].unique()))})")
    counts = df.groupby(["new_vehicle_makes", "add_tnc", "is_zd"]).size()
    for (mk, tnc, zd), n in counts.items():
        log(f"  {mk:<33} {tnc:<4} Nil Dep {zd:<3} {n:>7,}")
    log(f"Duplicate keys: {int(df.duplicated(KEY_COLUMNS).sum())}")
    floored = int(((df['pi_net_rate'] > 0) & (df['po_net_rate'] == 0)).sum())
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
            notes.append("some notes or columns are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"RSA_GCV4W_COMP_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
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
        question="You uploaded more than one workbook. Which one is the RSA GCV 4W grid?", short="workbook")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the RSA GCV 4W workbook (.xlsx) and, optionally, an earlier upload (.csv) to compare with")
    try:
        grid, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("rsa_gcv4w_comp_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    global RTO_PREFIX
    ap = argparse.ArgumentParser(description="RSA GCV 4W comprehensive grid -> RSA upload CSV")
    ap.add_argument("--grid", help="RSA workbook (.xlsx) - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--prefix", help=f"RTO group prefix for new_rto_list (default {RTO_PREFIX})")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        if a.prefix:
            if re.search(r"\s", a.prefix):
                raise GridError(f"the prefix {a.prefix!r} contains a space - RTO group names use underscores")
            RTO_PREFIX = a.prefix
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xlsx>",
                                  "Path of the RSA GCV 4W workbook (.xlsx) - you can drag the file into this window:",
                                  exts=EXCEL_EXTS)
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
        saved = crash_report("rsa_gcv4w_comp_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
