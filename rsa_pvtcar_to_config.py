"""
Royal Sundaram (RSA) Private Car grid -> RSA upload CSV
=======================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (58).csv") from the RSA Private Car workbook
circulated every month ("RSA - Pvt Car Grid Agency RB Oct26 V1.xlsx").  Rates come only from that workbook.

What the workbook holds and how it becomes rows (checked against the October upload: every one of its 17,430 rows matches;
the October upload had no New rows for other makes, they are written on top of it)
---------------------------------------------------------------------------------------------------------------------------
* One sheet per region (West, North, East, South).  Down the side: Comp (1+1), SAOD and New car, each by engine size
  (Upto 1000 / 1000-1500 / >1500 cc) and, for Comp and SAOD, With NCB / Without NCB.  Across: the clusters.  A cell is a
  payout as a fraction (0.26 = 26%).
    Comp   -> sub_product 1+1,  policy_type Renew, is_ncb YES / NO
    SAOD   -> sub_product SAOD, policy_type Renew, is_ncb YES / NO
    New    -> sub_product 1+3,  policy_type New,   is_ncb NA
  Every row is written for each of the five fuels (Petrol, Diesel, CNG, LPG, Electric) with the same rate, age 0-99.
* Two make groups.  The "Top End Variant List" sheet names the top variants of Maruti, Tata, Mahindra, Hyundai, Toyota, Kia,
  MG and Skoda; the portal keeps them as one make group (MAKES_TOP).  The notes under each sheet say what that group gets:
    Comp and SAOD:  the make group gets the cell PLUS the "Additional N% payout for the Top Variant Models" of the note
                    (when the cell is above zero) - or, in the September layout, the base-payout extra of the "Top Variant
                    Models Drive" block, which differs with / without NCB ("Base payout  4% additional" / "2% additional");
                    every other make (MAKES_OTHER) gets the cell as it stands.  The business-share steps of that block
                    ("25% business share ... Base + 1% additional", "50% ... Base + 2% additional") are NOT in the upload
    New car:        MAKES_TOP gets the cell as it stands (the note says the New car payout is for those makes); every other
                    make (MAKES_OTHER) gets the flat rate of the note "Any other make New car payout will be N% flat"
                    (OTHER_MAKES_NEW)
* The "Pvt Car STP" sheet: third-party only, by RTO division and engine size, one set of columns for Diesel and one for
  Non Diesel (Petrol, CNG, LPG, Electric).  Rows: sub_product STP, make group Private_Car_ALL, pi_type / po_type On TP.
* Payout (po) is the payin (pi) minus 7 points, never below 0 (zero stays zero).  Rates are rounded to 2 decimals from the
  full-precision cell (0.3312502 -> 33.13, 0.0972496 -> 9.72, as in the September upload); a true half rounds up.
* new_rto_list = RTO_PREFIX + "PVT_CAR_" + cluster (STP: "PVT_STP_CAR_" + division).  A name is the grid's name in capitals
  with spaces and commas turned into underscores and any "(...)" dropped - except where the portal's group is spelt
  differently (CLUSTER_NAME_EXCEPTIONS: Baroda -> VADODARA, Delhi NCR -> Delhi_NCR, Mysore, Vijayawada ...).

Notes are READ, not just skipped
--------------------------------
The text under each sheet is run through patterns that pick out the rules this script applies ("Additional 2% payout for the
Top Variant Models of ...", "Any other make New car payout will be 28% flat", the makes the New car payout is for).  Text
about volume-linked payouts (VLI) and the other notes in STANDING_NOTES is known not to change the rows of this upload.  Everything
else that is a rule-sized piece of text is NEVER guessed at and NEVER stops the run: the rows it may affect carry
Manual Review Required: [the note text]  in the `remarks` column (the column already in the upload format), several notes joined
with " | ".  Filter that column, take the notes up with Royal and map those rates by hand.  Which rows: the clusters the note
names (a state brings in all its clusters), or the whole sheet when it names none.  Also flagged:
  * a rule the notes do not give (no "Additional N%" note -> the top-variant rows get no extra)
  * the makes a note names differ from the make group (the group in the portal needs checking)
  * "Any other make New car payout will be 28% flat": New rows are written for the other makes (MAKES_OTHER, every engine size,
    flat rate from the note) - the October upload had none, you asked for them.  If that note is missing or unreadable in a sheet,
    no such rows are written for it and its New rows are flagged.  Set OTHER_MAKES_NEW = "flag" for the October behaviour.

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something about the GRID it needs is missing, unclear or odd - a
sheet or header that is not where it should be, an engine-size band it cannot read, a business type or NCB label it does not
know, a cell that is not a rate, dates that look wrong, a file that will not open or write - it stops, asks you a specific
question (type the number of an option, or q to stop, or ? for the details), remembers the answer and carries on.  Every
answer is listed at the end of the run, and you confirm before the file is written.  It never asks you for a rate.  With
--no-prompt (or when there is no keyboard) it asks nothing and stops with the question as the error message instead.  If
something goes wrong that it did not foresee it says so in one line and saves the technical details to a *_error_*.txt file.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run rsa_pvtcar_to_config.py`) and run it.
Upload the RSA workbook (and, optionally, an earlier upload CSV to get a diff report).  It then asks
for from_date and to_date (DD/MM/YYYY), writes them into every row, and downloads RSA_PVTCAR_UPLOAD_<yyyy-mm>.csv.

Command line
------------
    python rsa_pvtcar_to_config.py [--grid <workbook.xlsx>] [--from-date 01/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--prefix ROYAL_SEPT26_] [--out file.csv] [--no-prompt]
(anything left out - the workbook, the dates, the earlier upload - is asked for)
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
PRODUCT = "Private Car"
FUELS = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]   # the same rate goes to each fuel (the grid has one set of columns)
# new_rto_list = RTO_PREFIX + COMP_RTO_PART + cluster (Comp / SAOD / New) or RTO_PREFIX + STP_RTO_PART + division (STP).
# The portal's RTO groups were created with the September prefix and are still used; change it here (or pass --prefix) if
# new groups are ever created.
RTO_PREFIX = "ROYAL_SEPT26_"
COMP_RTO_PART = "PVT_CAR_"
STP_RTO_PART = "PVT_STP_CAR_"
# the grid's name (without any "(...)") -> the part after the prefix, where the portal's group is not just "capitals, spaces -> underscores"
CLUSTER_NAME_EXCEPTIONS = {
    "Baroda": "VADODARA", "Delhi NCR": "Delhi_NCR", "DELHI": "Delhi_NCR", "Bhuvaneshwar": "BHUBANESWAR",
    "ANDAMAN and NICOBAR": "ANDAMAN_and_NICOBAR", "Mysore": "Mysore", "Vijayawada": "Vijayawada",
    "Vishakapatnam": "VISAKHAPATANAM", "ERNAKULAM": "ERNAKULAM/KOCHI",
}
# make groups of the portal (new_vehicle_makes)
MAKES_TOP = "ROYAL_SEP26_Skoda_TATA_MAHINDRA_KIA_Maruti_MG_Toyota_Hyundai_SPE"        # the top variants of the listed makes
MAKES_OTHER = "ROYAL_SEP26_EX_Skoda_TATA_MAHINDRA_KIA_Maruti_MG_Toyota_Hyundai_SPE"   # everything else
MAKES_STP = "Private_Car_ALL"
LISTED_MAKES = {"maruti", "tata", "mahindra", "hyundai", "toyota", "kia", "mg", "skoda"}   # the makes of MAKES_TOP
# "Any other make New car payout will be 28% flat": "write" = write New rows for the other makes (MAKES_OTHER, the flat rate of
# the note; chosen by the user on 24 Oct 2026); "flag" = write none, as the October upload did, and flag the New rows instead.
OTHER_MAKES_NEW = "write"
USER_ID = 2966
ROW_ID = 1                                       # the export carries id = 1 on every row
MAKE_MODEL_CLASS = "Car"
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 2                                # the grid has cells such as 0.2598599; the upload carries 25.99
AGE = (0, 99)                                    # vehicle_age_min / max of every row
CC_OPEN_END = 99999                              # cc_max of the top engine-size band
TARIFF = (0, 100.01)                             # tariff_min / tariff_max of every row
HEADER_SCAN_ROWS = 12                            # the table headers are looked for in these rows
ZERO_WORDS = ("NA", "N/A", "-", "--", "NIL", "BLOCK", "BLOCKED", "NOT APPLICABLE")
MAX_NOTE_CHARS = 500                             # a note longer than this is cut short in the remarks column

# Notes (text under a table, or above it) already known not to change the rows of this upload: titles, the volume-linked
# payout (VLI) tables and their exemptions - the upload carries the base payout only (pi_vli = 0).  A text is matched when
# it CONTAINS one of these phrases (capitals, spaces and punctuation ignored); a note that is not here and not read by a
# rule is flagged for manual review.  Add a phrase only after checking that the note really needs no action.
STANDING_NOTES = [
    "Pvt Car New/Renewal & Roll-over",
    "volume linked payouts applicable",
    "Base (Payout shown as per Grid above)",
    "exempted from the Volume linked payout slab",
    "exempted from VLI payouts",
    "VLI payouts are applicable only for Comp",
    # the September "Top Variant Models Drive" block: its base-payout extra is READ (see read_rules); these lines are its other text -
    # the business-share steps ("Base + 1% additional" at 25%, "Base + 2% additional" at 50%) are conditions on the agent's business mix,
    # not rate-card rows, and the upload does not carry them. A step with another percentage is a new line and gets flagged.
    "This payout is over & above the Grid payout",
    "List of Top End Variants attached in a separate sheet",
    "25% business share from Top variant models",
    "50% business share from Top variant models",
]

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
grid_core.install(globals(), insurer="rsa", script="rsa_pvtcar")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
class EmptySheet(GridError):
    """A sheet that cannot be used at all (no header, no clusters, no rate rows): the caller leaves it out or asks."""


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
    """A label without spaces, punctuation and capitals: 'NCB Status' and 'ncb  status' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def is_rate_cell(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v.strip().upper() in ZERO_WORDS)


def rto_name(cluster, part):
    """new_rto_list of a cluster: the prefix + part + the grid's name in capitals with spaces and commas -> underscores
    (see CLUSTER_NAME_EXCEPTIONS).  A name broken over two lines is joined, text in brackets is dropped.  A comma becomes an
    underscore: new_rto_list is itself a comma-separated list, so a comma inside a name would split it."""
    t = re.sub(r"\s*[\r\n]+\s*", " ", _text(cluster))
    t = re.sub(r"\s*\([^)]*\)", "", t).strip()
    special = {label_key(k): v for k, v in CLUSTER_NAME_EXCEPTIONS.items()}
    return rto_cluster(RTO_PREFIX + part + special.get(label_key(t), t.upper().replace(",", "_").replace(" ", "_")), t)      # the CSV carries the grid's cluster name (apply_cluster_names)


# ---- engine-size bands ("Upto 1000" -> cc_min / cc_max)
def cc_limits(label):
    """'Upto 1000' / 'Below 1000 CC' -> (0, 1000); '1000-1500' / '1000 to 1500 CC' -> (1000, 1500); '>1500' / 'Above 1500 CC'
    -> (1500, None); None if unreadable."""
    t = _text(label).lower().replace(",", "")
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", t)]
    if len(nums) >= 2 and re.search(r"\d\s*(?:cc)?\s*(?:to|-|–|—)\s*\d", t) and nums[1] > nums[0]:
        return nums[0], nums[1]
    if len(nums) == 1 and re.search(r"above|over|more|greater|>|\+|onwards", t):
        return nums[0], None
    if len(nums) == 1 and re.search(r"upto|up to|below|under|less|<", t):
        return 0.0, nums[0]
    return None


def resolve_cc(label, ask):
    """(cc_min, cc_max) of an engine-size label; asks once if the label cannot be read."""
    got = cc_limits(label)
    if got is None:
        def check(a):
            g = cc_limits(a)
            if g is None:
                raise ValueError("Type it like 1000-1500 (cc), upto 1000, or >1500 for no upper limit.")
            return g
        key = ("cc", label_key(label))
        if key not in ask.memory:
            ask.memory[key] = ask.text(f"cannot read the engine size '{label}'",
                                       question=f"I can't read the engine-size limits in '{_text(label)}'. "
                                                f"Type them like 1000-1500 (or >1500 for no upper limit):", validate=check)
            ask.decide(f"engine size '{_text(label)}' -> limits typed by you")
        got = ask.memory[key]
    lo, hi = got
    return (0 if lo == 0 else round(lo + 0.01, 2)), (round(hi + 0.01, 2) if hi is not None else CC_OPEN_END)


def check_bands(sheet, bands, ask):
    """The engine-size bands of a sheet should start at 0, join up and end open; anything else is put to the person."""
    ordered = sorted(set(bands))
    problems = []
    if ordered[0][0] != 0:
        problems.append(f"the lowest band starts at {ordered[0][0]:g} cc, not at 0")
    for a, b in zip(ordered, ordered[1:]):
        if abs(a[1] - b[0]) > 0.5:
            problems.append(f"a band ends at {a[1]:g} cc but the next starts at {b[0]:g} cc")
    if ordered[-1][1] != CC_OPEN_END:
        problems.append(f"the highest band stops at {ordered[-1][1]:g} cc (no 'above' band)")
    if problems and not ask.choose(
            f"'{sheet}': the engine-size bands do not join up: {'; '.join(problems)}",
            [("Carry on with the bands as they are", True), ("Stop so I can look at the grid", False)],
            question=f"In '{sheet}' the engine-size bands do not join up ({'; '.join(problems)}). What should I do?",
            short=f"{sheet}: engine-size bands", memo=("bandjoin", sheet)):
        raise GridError(f"stopped by you - '{sheet}' engine-size bands do not join up")


# ---- business type / NCB labels
def business_kind(label, ask):
    """'Renewal & Roll Over Comp (1+1)' -> 'comp'; '... SAOD' -> 'saod'; 'New Car(including EV)' -> 'new'; None = leave out."""
    k = label_key(label)
    if "saod" in k:
        return "saod"
    if "comp" in k:
        return "comp"
    if k.startswith("new") and "renew" not in k:
        return "new"
    return ask.choose(
        f"unknown business type {_text(label)!r}",
        [("Comprehensive (1+1)", "comp"), ("SAOD (own damage only)", "saod"), ("New car (1+3)", "new"), ("Leave these rows out of the upload", None)],
        question=f"I don't know the business type {_text(label)!r}. What is it?", short=f"business type {_text(label)!r}",
        memo=("business", k))


def ncb_value(label, ask):
    """'With NCB' -> 'YES', 'Without NCB' -> 'NO', 'NA' / blank -> 'NA'."""
    k = label_key(label)
    if "without" in k or k in ("nonncb", "noncb"):
        return "NO"
    if "with" in k:
        return "YES"
    if k in ("", "na", "nil", "notapplicable"):
        return "NA"
    return ask.choose(
        f"unknown NCB label {_text(label)!r}",
        [("With NCB (is_ncb = YES)", "YES"), ("Without NCB (is_ncb = NO)", "NO"), ("Not applicable (is_ncb = NA)", "NA")],
        question=f"I don't know the NCB label {_text(label)!r}. What is it?", short=f"NCB label {_text(label)!r}", memo=("ncb", k))


def fuels_for(label, ask):
    """The fuels a column group of the STP sheet is for: 'DIESEL' -> Diesel, 'Non Diesel' -> every other fuel."""
    k = label_key(label)
    if "non" in k and "diesel" in k:
        return [f for f in FUELS if f != "Diesel"]
    named = [f for f in FUELS if label_key(f) in k]
    if named:
        return named
    if "ev" in k or "electric" in k:
        return ["Electric"]
    return ask.choose(
        f"unknown fuel group {_text(label)!r} in the STP sheet",
        [("Diesel only", ["Diesel"]), ("Every fuel except Diesel", [f for f in FUELS if f != "Diesel"]),
         ("Every fuel", list(FUELS)), ("Leave these columns out", None)],
        question=f"I don't know which fuels the STP columns headed {_text(label)!r} are for. Which are they?",
        short=f"STP fuel group {_text(label)!r}", memo=("fuelgroup", k))


# ---- the rules written in the notes under each sheet
_N = r"\d+(?:\.\d+)?"
_PCT = rf"(?P<n>{_N})\s*(?:%|percent|pts|points)"
_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10}
P_TOP = re.compile(rf"(?:additional|extra|plus|more)\s+{_PCT}[^.]*?top[\s-]*(?:end\s+)?variants?", re.I)
P_OTHER_NEW = re.compile(rf"other\s+makes?\s+new\s+(?:car\s+)?payout\s+(?:will\s+be|is|shall\s+be)\s+{_PCT}", re.I)
P_NEW_MAKES = re.compile(r"new\s+car\s+payout\s+is\s+applicable\s+only\s+for\s+the\s+following\s+makes?\s*[-–:]*\s*(?P<who>.+)", re.I | re.S)
P_TOP_MAKES = re.compile(r"top[\s-]*(?:end\s+)?variants?\s+models?\s+of\s+(?P<who>[^()]+)", re.I)
P_ELIGIBLE = re.compile(r"eligible\s+makes?\s*[-–:]*\s*(?P<who>.+)", re.I | re.S)
# the "Top Variant Models Drive" block: "With NCB:" / "Without NCB:" headings, then a "Base payout" cell followed by the "N% additional" cell
P_NCB_HEAD = re.compile(r"^\s*(?P<w>with|without)\s+ncb\s*:?\s*$", re.I)
P_BASE_TIER = re.compile(r"^\s*base\s+payout\s*:?\s*$", re.I)
P_TIER_VALUE = re.compile(rf"^\s*(?P<n>{_N})\s*(?:%|percent)\s*additional\s*$", re.I)


def _normalise(text):
    """'two percent' -> '2%' so the patterns see digits"""
    text = re.sub(r"\b(" + "|".join(_WORDS) + r")\b(?=\s*(?:%|percent|points?|pts))", lambda m: str(_WORDS[m.group(1).lower()]), text, flags=re.I)
    return re.sub(r"\s*percent\b", "%", text, flags=re.I)


def parse_makes(text):
    """'Maruti/Tata/Mahindra/Hyundai/Toyota/Kia/MG & Skoda.' -> {'maruti', 'tata', ...} (a mangled S in Skoda is understood)"""
    out = set()
    for tok in re.split(r"[/,&]|\band\b", text, flags=re.I):
        k = re.sub(r"[^a-z]", "", tok.lower())
        if k.endswith("koda"):
            k = "skoda"
        if k:
            out.add(k)
    return out


class Reading:
    """What the notes of one sheet say."""

    def __init__(self):
        self.top_extra, self.top_text = None, ""            # "Additional N% payout for the Top Variant Models" (the same for every NCB)
        self.top_ncb = {}                                   # the "Drive" block: {"YES": N, "NO": N} = the base-payout extra With / Without NCB
        self.other_new, self.other_text = None, ""          # "Any other make New car payout will be N% flat"
        self.new_makes, self.new_makes_text = None, ""      # makes the New car payout is for
        self.top_makes, self.top_makes_text = None, ""      # makes the top-variant extra is for
        self.conflicts = []                                 # notes that give two different values for one rule
        self.conflict_rules = set()                         # which rules ("top", "other") have such a conflict
        self.leftover = []                                  # notes no rule understood

    def extra_for(self, ncb):
        """The top-variant extra in points for rows with this is_ncb (YES / NO), or None when the notes do not give it."""
        return self.top_ncb[ncb] if ncb in self.top_ncb else self.top_extra


def read_rules(items):
    """Run every note (one cell) through the patterns; the notes none of them understood are left in .leftover."""
    rd = Reading()
    found = {"top": [], "other": []}
    drive = {}                                              # NCB ("YES" / "NO") -> [(N, the cell text)] from the "Drive" block
    ncb, expect = None, False
    for raw in items:
        text = _normalise(re.sub(r"\s+", " ", raw)).strip()
        used = False
        h = P_NCB_HEAD.match(text)
        if h:
            ncb, expect = ("NO" if h.group("w").lower() == "without" else "YES"), False
            continue
        if P_BASE_TIER.match(text):
            expect = ncb is not None
            continue
        m = P_TIER_VALUE.match(text)
        if m and expect:
            drive.setdefault(ncb, []).append((float(m.group("n")), raw))
            expect = False
            continue
        if "business share" in text.lower():
            expect = False
        m = P_ELIGIBLE.search(text)
        if m:
            rd.top_makes, rd.top_makes_text, used = parse_makes(m.group("who")), raw, True
        m = P_TOP.search(text)
        if m:
            found["top"].append((float(m.group("n")), raw))
            used = True
        m = P_OTHER_NEW.search(text)
        if m:
            found["other"].append((float(m.group("n")), raw))
            used = True
        m = P_NEW_MAKES.search(text)
        if m:
            rd.new_makes, rd.new_makes_text, used = parse_makes(m.group("who")), raw, True
        m = P_TOP_MAKES.search(text)
        if m:
            rd.top_makes, rd.top_makes_text, used = parse_makes(m.group("who")), raw, True
        if not used:
            rd.leftover.append(raw)
    for key, attr in (("top", "top"), ("other", "other")):
        hits = found[key]
        if not hits:
            continue
        if len({v for v, _ in hits}) > 1:
            rd.conflicts += [t for _, t in hits]
            rd.conflict_rules.add(key)
            continue
        if attr == "top":
            rd.top_extra, rd.top_text = hits[0]
        else:
            rd.other_new, rd.other_text = hits[0]
    for w, hits in drive.items():                          # the "Drive" block: one base-payout extra per NCB heading
        if len({v for v, _ in hits}) > 1:
            rd.conflicts += [t for _, t in hits]
            rd.conflict_rules.add("top")
            rd.top_ncb.pop(w, None)
        else:
            rd.top_ncb[w] = hits[0][0]
    if rd.top_extra is not None and any(v != rd.top_extra for v in rd.top_ncb.values()):
        rd.conflicts += [rd.top_text] + [t for hits in drive.values() for _, t in hits]    # a flat note AND a "Drive" block that disagree
        rd.conflict_rules.add("top")
        rd.top_extra, rd.top_ncb = None, {}
    if "top" in rd.conflict_rules:
        rd.top_extra, rd.top_ncb = None, {}
    return rd


def rules_line(rd):
    if rd.top_ncb:
        top = "top-variant extra " + " / ".join(f"+{rd.extra_for(w):g} pts {'With' if w == 'YES' else 'Without'} NCB" for w in ("YES", "NO") if rd.extra_for(w) is not None)
        if any(rd.extra_for(w) is None for w in ("YES", "NO")):
            top += " (the other NCB NOT FOUND, none added)"
    elif rd.top_extra is not None:
        top = f"top-variant extra +{rd.top_extra:g} pts"
    else:
        top = "top-variant extra NOT FOUND (none added)"
    if rd.other_new is not None:
        other = f"other makes New {rd.other_new:g}% flat ({'written' if OTHER_MAKES_NEW == 'write' else 'NOT written, rows flagged'})"
    else:
        other = "no flat New rate for other makes in the notes"
    return f"{top}; {other}"


def _short(text):
    text = re.sub(r"\s+", " ", str(text)).strip()
    return text if len(text) <= MAX_NOTE_CHARS else text[:MAX_NOTE_CHARS].rstrip() + "..."


# ---- one comprehensive / SAOD / New sheet
def find_comp_header(rows):
    """Index of the row that holds 'Business Type', 'CC' and 'NCB Status', or None."""
    for i, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        keys = [label_key(v) for v in row]
        if "businesstype" in keys and "ncbstatus" in keys and "cc" in keys:
            return i
    return None


class CompSheet:
    """One region sheet: business type / engine size / NCB down the side, clusters across."""

    def __init__(self, sheet, rows, head, ask):
        self.sheet, self.rows, self.ask = sheet, rows, ask
        header = rows[head]
        keys = [label_key(v) for v in header]
        self.bcol, self.ccol, self.ncol = keys.index("businesstype"), keys.index("cc"), keys.index("ncbstatus")
        first = max(self.bcol, self.ccol, self.ncol) + 1
        self.region = next((_text(v) for r in range(head) for v in rows[r][first:] if _text(v)), "") or sheet
        self.table, seen, label = [], {}, ""
        for r in range(head + 1, len(rows)):
            row = rows[r]
            get = lambda c: _text(row[c]) if c < len(row) else ""
            cc_text = get(self.ccol)
            if not cc_text or not any(is_rate_cell(v) for v in row[first:]):
                if self.table:
                    if self._table_follows(r + 1, first):
                        continue                                            # a blank row inside the table: its rows go on below it
                    break                                                   # the first blank or non-rate row that no table row follows ends the table
                continue
            label = get(self.bcol) or label                                 # a business type merged over several rows
            kind = business_kind(label, ask)
            if kind is None:
                continue
            ncb = "NA" if kind == "new" and not get(self.ncol) else ncb_value(get(self.ncol), ask)
            band = resolve_cc(cc_text, ask)
            key = (kind, ncb, band)
            if key in seen:
                keep = ask.choose(f"'{sheet}': {kind.upper()} / NCB {ncb} / {band[0]:g}-{band[1]:g} cc appears twice (rows {seen[key] + 1} and {r + 1})",
                                  [("Use the first of them", "first"), ("Use the last of them", "last")],
                                  question=f"'{sheet}' has the same row twice ({kind.upper()}, NCB {ncb}, {cc_text}: rows {seen[key] + 1} and "
                                           f"{r + 1}). Which one should I use?", short=f"{sheet}: repeated row {cc_text}",
                                  memo=("duprow", sheet, key))
                if keep == "first":
                    continue
                self.table = [t for t in self.table if t["key"] != key]
            seen[key] = r
            self.table.append(dict(r=r, kind=kind, ncb=ncb, band=band, key=key))
        if not self.table:
            raise EmptySheet(f"'{sheet}': no Comp / SAOD / New rate rows found under the header row {head + 1}")
        check_bands(sheet, [t["band"] for t in self.table], ask)
        self.last_row = max(t["r"] for t in self.table)
        self.clusters, self.no_data = [], []
        for j, v in enumerate(header):
            if j < first or not _text(v):
                continue
            has = any(j < len(rows[t["r"]]) and is_rate_cell(rows[t["r"]][j]) for t in self.table)
            (self.clusters if has else self.no_data).append((j, _text(v)))
        if not self.clusters:
            raise EmptySheet(f"'{sheet}': no cluster column with rates under the header row {head + 1}")
        named = {j for j, _ in self.clusters} | {j for j, _ in self.no_data}
        self.unnamed = [j for j in range(first, max(len(rows[t["r"]]) for t in self.table))
                        if j not in named and any(j < len(rows[t["r"]]) and isinstance(rows[t["r"]][j], (int, float))
                                                  and not isinstance(rows[t["r"]][j], bool) and rows[t["r"]][j] != 0
                                                  for t in self.table)]
        above = rows[head - 1] if head > 0 else []
        self.states = {name: (_text(above[j]) if j < len(above) else "") for j, name in self.clusters}   # cluster -> state label
        notes = []                                                          # one item per cell: a note can run over several lines
        for r in list(range(head)) + list(range(self.last_row + 1, min(len(rows), self.last_row + 80))):
            for v in rows[r]:
                if isinstance(v, str) and _text(v):
                    notes.append(_text(v))
        self.notes = notes

    def _table_follows(self, start, first):
        """True when the next non-blank row from `start` is a row of this table (a CC text and rates); notes under the table are not"""
        for i in range(start, len(self.rows)):
            row = self.rows[i]
            if not any(_text(v) for v in (row or [])):
                continue
            cc = _text(row[self.ccol]) if self.ccol < len(row) else ""
            return bool(cc and any(is_rate_cell(v) for v in row[first:]))
        return False

    def rate(self, r, j):
        """The cell as a payout in percent (0.26 in the grid -> 26)."""
        row = self.rows[r]
        v = row[j] if j < len(row) else None
        addr = f"'{self.sheet}'!{_col_letter(j)}{r + 1}"
        kind, x = read_number(self.ask, addr, v, "fraction", "a payout such as 0.26 (= 26%)", zero_words=ZERO_WORDS)
        return x * 100 if kind == "num" else 0.0                # full precision: rounding to 2 decimals is done once, in _row


# ---- the STP sheet
def find_stp_header(rows):
    """Index of the row that holds 'RTO DIVISION', or None."""
    for i, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        if any(label_key(v) == "rtodivision" for v in row):
            return i
    return None


class StpSheet:
    """Third-party-only rates by RTO division: a column group per fuel kind (Diesel / Non Diesel), engine-size columns in each."""

    def __init__(self, sheet, rows, head, ask):
        self.sheet, self.rows, self.ask = sheet, rows, ask
        header = rows[head]
        self.dcol = next(j for j, v in enumerate(header) if label_key(v) == "rtodivision")
        sub = rows[head + 1] if head + 1 < len(rows) else []
        groups = [(j, _text(v)) for j, v in enumerate(header) if j > self.dcol and _text(v)]
        self.cols = []                                                      # (column, (cc_min, cc_max), fuels)
        for j in range(self.dcol + 1, len(sub)):
            if not _text(sub[j]) or cc_limits(sub[j]) is None:
                continue
            owner = [g for g in groups if g[0] <= j]
            if owner:
                fuels = fuels_for(owner[-1][1], ask)
            else:
                fuels = ask.choose(f"'{sheet}': no fuel heading above column {_col_letter(j)}",
                                   [("Every fuel", list(FUELS)), ("Leave these columns out", None)],
                                   question=f"'{sheet}' has no fuel heading (Diesel / Non Diesel) above the column '{_text(sub[j])}'. Which fuels is it for?",
                                   short=f"{sheet}: no fuel heading", memo=("stpnofuel", sheet))
            if fuels:
                self.cols.append((j, resolve_cc(sub[j], ask), fuels))
        if not self.cols:
            raise EmptySheet(f"'{sheet}': no engine-size rate columns found under the header row {head + 1}")
        check_bands(sheet, [c[1] for c in self.cols], ask)
        self.divisions = []                                                 # (row index, division name)
        for r in range(head + 2, len(rows)):
            row = rows[r]
            name = _text(row[self.dcol]) if self.dcol < len(row) else ""
            if not name or not any(c < len(row) and is_rate_cell(row[c]) for c, _, _ in self.cols):
                if self.divisions:
                    if self._division_follows(r + 1):
                        continue                                            # a blank row inside the table: the divisions go on below it
                    break
                continue
            self.divisions.append((r, name))
        if not self.divisions:
            raise EmptySheet(f"'{sheet}': no RTO division rows found under the header row {head + 1}")
        self.last_row = self.divisions[-1][0]
        notes = []
        for r in list(range(head)) + list(range(self.last_row + 1, min(len(rows), self.last_row + 80))):
            for v in rows[r]:
                if isinstance(v, str) and _text(v):
                    notes.append(_text(v))
        self.notes = notes
        covered = {f for _, _, fs in self.cols for f in fs}
        self.uncovered = [f for f in FUELS if f not in covered]

    def _division_follows(self, start):
        """True when the next non-blank row from `start` is a division row of this table (a name and rates); notes under the table are not"""
        for i in range(start, len(self.rows)):
            row = self.rows[i]
            if not any(_text(v) for v in (row or [])):
                continue
            name = _text(row[self.dcol]) if self.dcol < len(row) else ""
            return bool(name and any(c < len(row) and is_rate_cell(row[c]) for c, _, _ in self.cols))
        return False

    def rate(self, r, j):
        row = self.rows[r]
        v = row[j] if j < len(row) else None
        addr = f"'{self.sheet}'!{_col_letter(j)}{r + 1}"
        kind, x = read_number(self.ask, addr, v, "fraction", "a payout such as 0.35 (= 35%)", zero_words=ZERO_WORDS)
        return x * 100 if kind == "num" else 0.0                # full precision: rounding to 2 decimals is done once, in _row


def top_variant_counts(rows):
    """{make: number of variant rows} from the 'Top End Variant List' sheet: a block starts at a cell such as 'Skoda - Top-end Variants',
    two rows below it the make / model / variant rows follow until a blank row."""
    out = {}
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if isinstance(v, str) and label_key(v).endswith("topendvariants"):
                n, i = 0, r + 2
                while i < len(rows) and any(_text(rows[i][k]) for k in range(c, min(c + 3, len(rows[i])))):
                    n, i = n + 1, i + 1
                out[_text(v).split(" - ")[0].strip() or _text(v)] = n
    return out


def find_sheets(wb, ask, log):
    """(comp sheets, STP sheets, variant counts). Sheets are found by their headers, not their names; hidden sheets are not read."""
    comp, stp, top, hidden, left_out = [], [], {}, [], []
    for name in wb.sheetnames:
        if getattr(wb[name], "sheet_state", "visible") != "visible":
            hidden.append(name)
            continue
        rows = sheet_rows(wb, name)
        key = label_key(name)
        ch, sh = find_comp_header(rows), find_stp_header(rows)
        if "topend" in key and ch is None and sh is None:
            top = top_variant_counts(rows)
            continue
        if ch is None and sh is None:
            if any(w in key for w in ("comp", "saod", "stp")):
                ask.choose(f"sheet '{name}' looks like a rate sheet but has no 'Business Type / NCB Status' or 'RTO DIVISION' header",
                           [("Leave this sheet out", None)],
                           question=f"The sheet '{name}' looks like a rate sheet, but I can't find its header row in the first "
                                    f"{HEADER_SCAN_ROWS} rows. Leave it out?", short=f"sheet '{name}'", memo=("nohead", name))
            left_out.append(name)
            continue
        title = " ".join(_text(v) for r in rows[:3] for v in r if _text(v))
        if ch is not None and not any(w in label_key(name) + label_key(title) for w in ("pvtcar", "privatecar")):
            if not ask.choose(f"sheet '{name}' (title {title[:60]!r}) does not say Pvt Car / Private Car",
                              [("Use it anyway - it is a Private Car sheet", True), ("Leave this sheet out", False)],
                              question=f"The sheet '{name}' has the title {title[:60]!r}, which does not say Pvt Car. Is it a Private Car sheet?",
                              short=f"sheet '{name}' title", memo=("title", name)):
                left_out.append(name)
                continue
        try:
            if ch is not None:
                comp.append(CompSheet(name, rows, ch, ask))
            else:
                stp.append(StpSheet(name, rows, sh, ask))
        except EmptySheet as e:
            ask.choose(str(e), [("Leave this sheet out", None)], question=f"{e}. I can't use this sheet. Leave it out?",
                       short=f"sheet '{name}' unusable")
            left_out.append(name)
    for group, names_of in ((comp, lambda x: {n for _, n in x.clusters}), (stp, lambda x: {n for _, n in x.divisions})):
        for i, a in enumerate(group):
            for b in group[i + 1:]:
                both = names_of(a) & names_of(b)
                if both:
                    raise GridError(f"the sheets '{a.sheet}' and '{b.sheet}' both hold {sorted(both)[:4]}{' ...' if len(both) > 4 else ''} - expected one sheet per region; "
                                    f"hide or delete the one that is not this month's grid")
    if not comp:
        raise GridError("no Private Car Comp / SAOD sheet found - looked for the header cells 'Business Type', 'CC', 'NCB Status' "
                        f"in the first {HEADER_SCAN_ROWS} rows of every visible sheet ({wb.sheetnames})")
    if not stp:
        ask.choose("no STP sheet found (a sheet with the header 'RTO DIVISION')",
                   [("Carry on without STP rows", None)],
                   question="I can't find the STP sheet (the one with the header 'RTO DIVISION'). Carry on without STP rows?",
                   short="no STP sheet", memo=("nostp",))
    log(f"Sheets used: {[s.sheet for s in comp + stp]}" + (f" | not used: {left_out}" if left_out else "")
        + (f" | hidden, not read: {hidden}" if hidden else ""))
    return comp, stp, top


def note_scope(text, sh):
    """The clusters a note may concern: the ones it names (a state name brings in all of that state's clusters, and also every
    "Priority Cities" column, because the sheet does not say which state those cities are in); None = the whole sheet (it names
    none the script can match). A superset is flagged, never a subset."""
    compact = note_key(text)
    hit = set()
    for name in sh.states:
        k = note_key(re.sub(r"\s*\([^)]*\)", "", name))
        if len(k) >= 4 and k in compact:
            hit.add(name)
    for label in set(sh.states.values()):
        k = note_key(label)
        if len(k) >= 4 and not k.startswith("priority") and k in compact:
            hit |= {c for c, s in sh.states.items() if s == label}
            hit |= {c for c, s in sh.states.items() if not note_key(s) or note_key(s).startswith("priority")}
    return hit or None


def rows_where(sheet, rto_names=None, makes=None, subs=None, ncbs=None):
    """A function of the output frame: the rows of one sheet, narrowed by cluster, make group, sub_product, is_ncb."""
    def fn(df):
        m = np.array(df["_sheet"] == sheet, dtype=bool)
        if rto_names is not None:
            m = m & np.array(df["new_rto_list"].isin(rto_names), dtype=bool)
        if makes is not None:
            m = m & np.array(df["new_vehicle_makes"].isin(makes), dtype=bool)
        if subs is not None:
            m = m & np.array(df["sub_product"].isin(subs), dtype=bool)
        if ncbs is not None:
            m = m & np.array(df["is_ncb"].isin(ncbs), dtype=bool)
        return m
    return fn


def round_half_up(x, places=RATE_DECIMALS):
    """Round to `places` decimals with a true half going up, as Excel does (Python's round() sends 33.125 to 33.12). The value is
    first cleaned of binary noise (6 decimals), so 0.285 * 100 = 28.499999999999996 is the half it was meant to be."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(round(float(x), 6))).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))


# %% ---------------------------------------------------------------- BUILD
SUBS = {"comp": ("1+1", "Renew"), "saod": ("SAOD", "Renew"), "new": ("1+3", "New")}


def _row(rto, make, sub, policy, fuel, cc, ncb, rate, dates, sheet, stp=False):
    """One upload row. `rate` is the payin in percent; the payout is rate - PO_CUT, never below 0 (zero stays zero)."""
    pi = round_half_up(rate)
    po = round_half_up(max(pi - PO_CUT, 0.0)) if pi > 0 else 0.0
    kind = "On TP" if stp else "On OD"
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=PRODUCT, sub_product=sub,
        policy_type=policy, fuel_type=fuel, make_model_class=MAKE_MODEL_CLASS, new_vehicle_makes=make, new_rto_list=rto,
        vehicle_age_min=AGE[0], vehicle_age_max=AGE[1], cc_min=cc[0], cc_max=cc[1], sc_min=0, sc_max=999,
        pi_od_rate=0.0 if stp else pi, pi_tp_rate=pi if stp else 0.0, pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0,
        pi_net_rate=0.0, pi_flat_amount=0, pi_vli=0, pi_type=kind, tariff_min=TARIFF[0], tariff_max=TARIFF[1],
        is_ncb=ncb, is_cpa="NA", is_zd="NA", from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc="",
        remarks="", po_type=kind, po_od_rate=0.0 if stp else po, po_tp_rate=po if stp else 0.0, po_net_rate=0.0,
        po_flat_amount=0, _sheet=sheet,
    )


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
    comp, stps, top = find_sheets(wb, ask, log)
    log(f"new_rto_list = {RTO_PREFIX}{COMP_RTO_PART}<cluster>  /  {RTO_PREFIX}{STP_RTO_PART}<division>   (RTO_PREFIX in the settings, or --prefix)")
    if top:
        log("Top End Variant List: " + ", ".join(f"{k} {v}" for k, v in top.items()) + f"  (total {sum(top.values())} variants) - if this "
            f"list changed since last month, the make group {MAKES_TOP} in the portal needs the same change")
    warnings, rows, review = [], [], ManualReview()
    rto_of = lambda clusters, part: None if clusters is None else {rto_name(c, part) for c in clusters}

    for sh in comp:
        rd = read_rules(sh.notes)
        log(f"'{sh.sheet}' ({sh.region}): {len(sh.clusters)} clusters x {len(sh.table)} rate rows")
        log(f"    rules from the notes: {rules_line(rd)}")
        for j, name in sh.no_data:
            warnings.append(f"'{sh.sheet}' column {_col_letter(j)} ('{name}') has a header but no rates - left out")
        for j in sh.unnamed:
            warnings.append(f"'{sh.sheet}' column {_col_letter(j)} has rates but no cluster name in the header - its rates are NOT in the output")
        for kind in SUBS:
            if not any(t["kind"] == kind for t in sh.table):
                warnings.append(f"'{sh.sheet}' has no {kind.upper()} rows")
        write_other = OTHER_MAKES_NEW == "write" and rd.other_new is not None
        for t in sh.table:
            sub, policy = SUBS[t["kind"]]
            for j, cluster in sh.clusters:
                base = sh.rate(t["r"], j)
                rto = rto_name(cluster, COMP_RTO_PART)
                for fuel in FUELS:
                    if t["kind"] == "new":
                        rows.append(_row(rto, MAKES_TOP, sub, policy, fuel, t["band"], t["ncb"], base, dates, sh.sheet))
                        if write_other:
                            rows.append(_row(rto, MAKES_OTHER, sub, policy, fuel, t["band"], t["ncb"], rd.other_new, dates, sh.sheet))
                    else:
                        extra = rd.extra_for(t["ncb"]) or 0.0
                        rows.append(_row(rto, MAKES_TOP, sub, policy, fuel, t["band"], t["ncb"], base + extra if base > 0 else 0.0, dates, sh.sheet))
                        rows.append(_row(rto, MAKES_OTHER, sub, policy, fuel, t["band"], t["ncb"], base, dates, sh.sheet))

        # ---- what in the notes could not be applied: flagged on the rows it may affect, never guessed
        for text in unknown_notes(rd.leftover, STANDING_NOTES):
            review.flag(_short(text), rows_where(sh.sheet, rto_of(note_scope(text, sh), COMP_RTO_PART)))
        for text in rd.conflicts:
            review.flag(_short(f"{sh.sheet}: two notes give different values for one rule: {text}"), rows_where(sh.sheet))
        if "top" not in rd.conflict_rules:
            missing = [w for w in ("YES", "NO") if rd.extra_for(w) is None]
            if missing:
                which = "" if len(missing) == 2 else f" (rows with is_ncb {missing[0]} only)"
                review.flag(f"{sh.sheet}: the 'Additional N% payout for the Top Variant Models' note was not found or not readable, "
                            f"so no extra was added to the top-variant rows{which}",
                            rows_where(sh.sheet, makes=[MAKES_TOP], subs=["1+1", "SAOD"], ncbs=missing))
        if rd.other_text and OTHER_MAKES_NEW != "write":
            review.flag(_short(rd.other_text) + " - not applied: no New rows are written for other makes", rows_where(sh.sheet, subs=["1+3"]))
        if OTHER_MAKES_NEW == "write" and rd.other_new is None and "other" not in rd.conflict_rules:
            review.flag(f"{sh.sheet}: the flat New car payout for other makes was not found in the notes, so no rows were written for them",
                        rows_where(sh.sheet, subs=["1+3"]))
        for names, text, what in ((rd.new_makes, rd.new_makes_text, "New car payout"), (rd.top_makes, rd.top_makes_text, "top-variant extra")):
            if names is not None and names != LISTED_MAKES:
                review.flag(_short(f"{sh.sheet}: the {what} note names the makes {sorted(names)} but the make group {MAKES_TOP} is for "
                                   f"{sorted(LISTED_MAKES)} - check the group in the portal. Note: {text}"),
                            rows_where(sh.sheet, makes=[MAKES_TOP]))

    for st in stps:
        rd = read_rules(st.notes)
        log(f"'{st.sheet}': {len(st.divisions)} RTO divisions x {len(st.cols)} rate columns")
        for f in st.uncovered:
            warnings.append(f"'{st.sheet}' has no columns for {f} - no STP rows are written for it")
        for r, name in st.divisions:
            rto = rto_name(name, STP_RTO_PART)
            for j, cc, fuels in st.cols:
                base = st.rate(r, j)
                for fuel in fuels:
                    rows.append(_row(rto, MAKES_STP, "STP", "Renew", fuel, cc, "NA", base, dates, st.sheet, stp=True))
        for text in unknown_notes(st.notes, STANDING_NOTES):
            review.flag(_short(text), rows_where(st.sheet))

    first = comp[0]
    for sh in comp[1:]:
        if {t["band"] for t in sh.table} != {t["band"] for t in first.table}:
            warnings.append(f"'{sh.sheet}' has different engine-size bands from '{first.sheet}' - check both sheets")
    if not rows:
        raise GridError("nothing to write - every part of the workbook was left out")
    df = pd.DataFrame(rows)
    df["id"] = ROW_ID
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
    counts = df.groupby(["sub_product", "new_vehicle_makes"]).size()
    for (sub, mk), n in counts.items():
        log(f"  {sub:<5} {mk:<68} {n:>7,}")
    log(f"Duplicate keys: {int(df.duplicated(KEY_COLUMNS).sum())}")
    pi = df[["pi_od_rate", "pi_tp_rate"]].max(axis=1)
    po = df[["po_od_rate", "po_tp_rate"]].max(axis=1)
    log(f"PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {int(((pi > 0) & (po == 0)).sum())}")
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
            notes.append("some columns or sheets are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"RSA_PVTCAR_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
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
        question="You uploaded more than one workbook. Which one is the RSA Private Car grid?", short="workbook")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the RSA Private Car workbook (.xlsx) and, optionally, an earlier upload (.csv) to compare with")
    try:
        grid, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("rsa_pvtcar_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    global RTO_PREFIX
    ap = argparse.ArgumentParser(description="RSA Private Car grid -> RSA upload CSV")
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
                                  "Path of the RSA Private Car workbook (.xlsx) - you can drag the file into this window:",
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
        saved = crash_report("rsa_pvtcar_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
