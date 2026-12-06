"""
Shriram General Insurance broker grid -> Shriram upload CSV
===========================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (NN).csv") from the workbook Shriram circulates to brokers
every month ("Shriram - OCT26 BROKER GRID.xlsx").  Rates come only from that workbook.

What the workbook holds and how it becomes rows (checked against the portal export "rates_export (63).csv", the answer key of October 2026)
---------------------------------------------------------------------------------------------------------------------------------------
* One sheet of rate rows ("GRID OCT' 26"): STATE | PRODUCTS | DIS % | % PO | POLICY TYPE | AGE | UW REMARKS | REMARKS 1 | EFFECTIVE DATE.
  One grid row becomes one or more upload rows:
    PRODUCTS      -> product / make_model_class / make group / fuels / GVW (cc) or seating (sc) band   (see KINDS and gvw_band)
    POLICY TYPE   -> P = package (1+1)   L = STP   P & L = both   P & SA-OD = 1+1 and SAOD   SA-OD = SAOD   Bundle (1+3) = 1+3 (New)
    % PO          -> the PAYIN (pi).  "25" = plain, "15 OD" / "19.5% OD" = on OD, "16 Net", "15 OD + 2.5 TP" = On OD and TP, IRDA = On OD 15.
                     Plain numbers are On Net (On OD for Private Car) for the package, On TP for STP, On OD for SAOD.  po = pi - 7, never below 0.
    DIS %         -> tariff_max = DIS + 0.01 for package rows (STP is always 0 - 100.01).  A higher DIS slab of the SAME key starts where
                     the lower one ends (tariff_min = the lower slab's tariff_max), as in the answer key.
    AGE           -> vehicle_age_min / max: "upto 15 years" = 0 - 15.01, "4 to 20 years" = 3.01 - 20.01, "... & upto 25 Years for STP" = a
                     different band for the STP row.
    UW REMARKS    -> read by READ_RULES: "Except New Mahindra" (an all-makes row + a Mahindra row for old vehicles), NCB cases, tankers,
                     make lists, SMP / Nil-dep conditions, Bangalore / zone / RTO-code lists ...  Whatever a rule does not understand is NEVER
                     guessed at: the rows carry  Manual Review Required: [text]  in the remarks column (see ManualReview).
* RTO scope.  The STATE column names an area (a state, a state pair such as Odisha = OD + OR, Mumbai / ROM / Delhi & NCR ...).  The declined
  RTOs of the sheet "Declined-Excluded" (per product and state) and, where that sheet has nothing for the product and state, the declined
  RTOs of the sheet "PAN India" are taken out of the area (pan-India exemptions: e-rickshaw / e-cart, school and corporate buses).  The upload
  then names the RTO group of the portal's master that holds EXACTLY the remaining RTOs (resolve_rto); a whole state is written as its state
  code(s).  If the master has no such group the row is written for the whole area and flagged  (the group is named in the message so it can
  be created in the portal).
* ADDENDUM (--addendum <workbook>): Shriram sends a monthly addendum with the same columns as the rate sheet ("w.e.f 1st Sep" rows); its rows OVERRIDE grid rows.  A goods-vehicle addendum row replaces the grid rows
  of the same state whose GVW band it covers (together with the other addendum rows of that state and policy type - a band split in two is still a cover), only for the policy types it names (P, L or P & L):
  an addendum "L" row replaces just the STP part of a grid "P & L" row.  A band that overlaps only in part is NOT trimmed: both rows are written and both say so in the remarks.  Rows with no grid
  counterpart ("New Addition") are simply added.  Addendum rows of other products are added and flagged where a grid row of the same state, product and policy type exists.  Row numbers above 10000 in the
  messages are addendum rows (number - 10000).
* STP rows carry no NCB and no zero-dep (is_ncb and is_zd are NA): the grid's "NCB cases" / "Without NCB" (and "Zero dep" / "Without Zero Dep") pair of one P & L row therefore gives one STP entry two payins, and
  whenever grid rows give one entry (the same card key) different payins the LOWEST is written (the user, 27 Oct 2026); every such entry is listed in the sheet 'Lowest rate chosen' of the review workbook (next to the upload CSV).
* Not converted (warnings): the sheet "PCV 6+1 Short-term policy" (the portal has no short-term sub_product), hazardous-category payout
  reductions, declined vehicle lists (they live in the make groups) and every other rule in the text that the rules cannot read.

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something about the GRID it needs is missing, unclear or odd - a sheet or header
that is not where it should be, dates that look wrong, a file that will not open or write - it stops, asks you a specific question (type the
number of an option, or q to stop, or ? for the details), remembers the answer and carries on.  Every answer is listed at the end of the run,
and you confirm before the file is written.  It never asks you for a rate.  With --no-prompt (or when there is no keyboard) it asks nothing
and stops with the question as the error message instead.  If something goes wrong that it did not foresee it says so in one line and saves
the technical details to a *_error_*.txt file.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run shriram_broker_grid_to_config.py`) and run it.  Upload the Shriram workbook (and,
optionally, an earlier upload CSV to get a diff report).  It then asks for from_date and to_date (DD/MM/YYYY), writes them into every row,
and downloads SHRIRAM_UPLOAD_<yyyy-mm>.csv.  The master workbooks (RTO / make-model) must be in a `master` folder next to the script.

Command line
------------
    python shriram_broker_grid_to_config.py [--grid <workbook.xlsx>] [--addendum <addendum.xlsx>] [--from-date 01/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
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
INSURANCE_COMPANY = "SHRIRAM GENERAL INSURANCE COMPANY LTD"
USER_ID = 2966
ROW_ID = 1                                       # the export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 2
IRDA_RATE = 15.0                                 # a % PO cell that says IRDA = the IRDA cap on OD
CC_OPEN_END = 99999
AGE_OPEN_END = 99
TARIFF_STP = (0, 100.01)                         # STP rows carry no discount band
HEADER_SCAN_ROWS = 12
MAX_NOTE_CHARS = 500

# sheet names (matched ignoring capitals, spaces and punctuation; the rate sheet is found by its header when the name changed)
GRID_SHEETS = ["GRID OCT' 26", "GRID"]
DECLINED_SHEET = "Declined-Excluded"
PAN_SHEET = "PAN India"
# the side tables are found by their column headers, not by the sheet's name or the columns' places (shared helpers `find_tables` / `pick_table`)
DECLINED_FIELDS = {"product": ["product"], "state": ["rto state", "state"], "code": ["rto code", "rto codes", "code"], "name": ["rto name", "city"], "remarks": ["remarks", "remark"]}
DECLINED_REQUIRED = ("product", "code")
PAN_FIELDS = {"code": ["declined rto", "decline rto", "declined rto code"], "city": ["decline rto city", "declined rto city", "city"], "state": ["state"], "product": ["product"]}
PAN_REQUIRED = ("code", "product")
METRO_SHEET = "Metro RTO Codes"
SHORT_TERM_SHEET = "PCV 6+1 Short-term policy"

# ---- areas: the STATE column -> the RTOs it stands for.  A piece is ("codes", letters) = every RTO of the master's ALLINDIA list whose code starts
# with one of the letters, or ("group", master RTO group).  A multi-state label is written as a comma list of its pieces (GJ,DD,DN).
def _L(*letters):
    return ("codes", tuple(letters))


def _G(name):
    return ("group", name)


STATE_AREAS = {
    "ANDHRA PRADESH": [_L("AP")],
    "ASSAM": [_L("AS")],
    "ASSAM/TRIPURA/ARUNACHAL/MEGHALAYA/ MIZORAM": [_L("AS"), _L("TR"), _L("AR"), _L("ML"), _L("MZ")],
    "ASSAM/TRIPURA": [_L("AS"), _L("TR")],
    "ASSAM/ARUNACHAL/MEGHALAYA/ MIZORAM": [_L("AS"), _L("AR"), _L("ML"), _L("MZ")],
    "TRIPURA": [_L("TR")],
    "BIHAR": [_L("BR")],
    "CHATTISGARH": [_L("CG")],
    "DELHI&NCR": [_G("SHRIRAM_JUNE26_Delhi_NCR")],
    "GOA": [_L("GA")],
    "GUJARAT & DADRA NAGAR HAVELI & DAMAN & DIU": [_L("GJ"), _L("DD"), _L("DN")],
    "HARYANA": [_L("HR")],
    "HIMACHAL PRADESH": [_L("HP")],
    "J & K": [_L("JK")],
    "JHARKHAND": [_L("JH")],
    "KARNATAKA": [_L("KA")],
    "KERALA": [_L("KL")],
    "KERELA": [_L("KL")],
    "MADHYA PRADESH": [_L("MP")],
    "MUMBAI": [_G("SHRIRAM_JUNE26_Mumbai")],
    "MUMBAI & GOA": [_G("SHRIRAM_JUNE26_Mumbai"), _L("GA")],
    "ODISHA": [_L("OD", "OR")],
    "PUNJAB/CHANDIGARH": [_L("PB"), _L("CH")],
    "RAJASTHAN": [_L("RJ")],
    "ROM": [_G("SHRIRAM_JUNE26_ROM")],
    "TAMILNADU & PONDICHERRY": [_L("TN"), _L("PY")],
    "TELANGANA": [_L("TG", "TS")],
    "UTTAR PRADESH": [_L("UP")],
    "UTTARANCHAL-AA": [_G("SHRIRAM_JUNE26_UTTARANCHAL-AA")],
    "UTTARANCHAL-KS": [_G("SHRIRAM_JUNE26_UTTARANCHAL-RSD")],          # the grid says KS, the portal's group is called RSD (same RTOs, per the answer key)
    "WEST BENGAL": [_L("WB")],
}
# spellings a grid has used for a state: read as that state in every rule, and said in a warning (the November 2026 grid has 'HIMANCHAL PRADESH' rows)
STATE_SPELLINGS = {"HIMANCHAL PRADESH": "HIMACHAL PRADESH"}
ALL_INDIA = "ALLINDIA"                           # the master group of every RTO; the PAN INDIA rows use it
# partitions named in the remarks (the master's groups); a name that the master lacks is flagged by check_names
NCR_GROUP = "SHRIRAM_JUNE26_Delhi_NCR"
BANGALORE_GROUP = "SHRIRAM_JUNE26_KA_BANGLORE"
TN_METRO_GROUP = "SHRIRAM_JUNE26_TN_METRO"
TN_NON_METRO_GROUP = "SHRIRAM_JUNE26_TN_NON_METRO"
CHENNAI_GROUP = "SGIC_CHENNAI_OCT26"
RJ_ZONE_GROUPS = {1: "SHRIRAM_JUNE26_RJ_ZONE1", 2: "SHRIRAM_JUNE26_RJ_ZONE2", 3: "SHRIRAM_JUNE26_RJ_ZONE3"}
METRO_GROUP = "SHRIRAM_AUG26_METRO_RTO"          # corporate bus: metro / non-metro RTOs (the sheet "Metro RTO Codes" lists the metro ones)
NON_METRO_GROUP = "SHRIRAM_AUG26_NON-METRO_RTO"
# among master groups that hold exactly the same RTOs, the one whose name starts with the first matching prefix is written
RTO_NAME_PREFERENCE = ("SHRIRAM_JUNE26", "SHRIRAM", "SGIC")
RTO_NAME_AVOID = ("_TW", "HDFC", "ICICI", "LIBERTY", "MAGMA", "ROYAL", "RELIANCE", "CHOLA", "GODIGIT", "BAJAJ")

# ---- make groups of the portal (new_vehicle_makes)
MAKES_PC = "SHRIRAM_PC_EX_DECLINE_JUNE26"
MAKES_PC_BUNDLE = "HONDA,Hyundai,KIA"
MAKES_TAXI_06 = "SHRIRAM_PCV_4W_0-7_JUNE26"
MAKES_TAXI_710 = "SHRIRAM_PCV_4W_7-10_JUNE26"
MAKES_TAXI_MSHB = "SHRIRAM_Maruti_Suzuki_Hyundai_M&M_Bolero"
MAKES_TAXI_EX_MSHB = "SHRIRAM_TAXI_EX_Maruti_Suzuki_Hyundai_M&M_Bolero"
MAKES_BUS = "BUS_ALL"
MAKES_3W_GCV = "GCV_3W_ALL"
MAKES_3W_PCV = "PCV_3W_ALL"
MAKES_3W_BOTH = "GCV_3W_ALL,PCV_3W_ALL"
MAKES_MISCD = "SHRIRAM_MISD_EX_DECLINE_JUNE26"
GCV_BASE = "SHRIRAM_GCV_4W_JUNE26_EX_Bharat_Benz_MAN_Truck_AMW_Volvo"      # every GCV make except the ones the insurer declines
GENERAL_MAKES = {GCV_BASE, MAKES_PC, MAKES_TAXI_06, MAKES_TAXI_710, MAKES_MISCD, MAKES_3W_GCV, MAKES_3W_PCV, MAKES_3W_BOTH, MAKES_BUS}      # the groups that price every make the insurer accepts
MAKES_BOLERO = "GCV_4W_BOLERO"                   # 'Bolero Model only' (the user's choice in November 2026; October used SGIC_CV_BOLERO, the master holds both)
MAKES_MAHINDRA_EX_BOLERO = "Mahindra_ex_Bolero"  # Mahindra without the Bolero models
# A row that prices ONE make on its own ('Only EECO' for Gujarat's cars, 'Bolero Model only' for Andhra Pradesh's goods vehicles) takes that make out of the other rows of the same state and
# product that would also cover it: the group those rows write -> the same group without the make.  The user did this by hand in the November 2026 upload (family, make) -> {group: group}.
CARVE_GROUPS = {("pc", "EECO"): {MAKES_PC: "SHRIRAM_PC_EX_Eecco_DECLINE_JUNE26"},
                ("gcv", "BOLERO"): {"Mahindra": MAKES_MAHINDRA_EX_BOLERO}}
# the groups that also leave out TATA / ASHOK / MAHINDRA: excluded set -> master name
GCV_EXCLUSIONS = {
    frozenset(): GCV_BASE,
    frozenset({"MAHINDRA"}): GCV_BASE + "_MAHINDRA",
    frozenset({"MAHINDRA", "ASHOK"}): GCV_BASE + "_MAHINDRA_ASHOK",
    frozenset({"TATA", "ASHOK"}): GCV_BASE + "_TATA_ASHOK",
    frozenset({"TATA", "ASHOK", "MAHINDRA"}): GCV_BASE + "_TATA_ASHOK_MAHINDRA",
}
# the grid's make -> the master's spelling (the master is the authority: 'Ashok', 'Mahindra', 'Hyundai', 'Maruti')
MAKE_TOKENS = {"TATA": "TATA", "ASHOK": "Ashok", "MAHINDRA": "Mahindra", "SML ISUZU": "SML_ISUZU", "BAJAJ": "BAJAJ", "TVS": "TVS",
               "HONDA": "HONDA", "HYUNDAI": "Hyundai", "KIA": "KIA", "CITROEN": "CITROEN", "MARUTI": "Maruti"}
GCV_CLASSES_OTHER = ["Dumper Tipper", "Goods Carrying Tractor", "Pick Up Van", "Trailer", "Truck"]      # every class except Tanker
TAXI_TNC = "Self Driven Taxi are decline"                              # the T&C of every taxi row ('Declined vehicle' sheet: Self Driven Car and Taxi are decline)

# ---- fuels
FUELS_ALL5 = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]
FUELS_NON_DIESEL = ["Petrol", "CNG", "LPG", "Electric"]                # "non-diesel = petrol": Electric is written with them
FUELS_NO_EV = ["Petrol", "Diesel", "CNG", "LPG"]

# ---- notes already known not to change the rows of this upload (matched when a remark CONTAINS the phrase, capitals / spaces / punctuation ignored)
STANDING_NOTES = [
    "Additional Slab", "New Slab Addtion", "No change", "Battery watt condition removed", "GVW criteria improved", "uw's guideline revised",
    "Net PO allowed", "ALL (EXCEPT - COMMANDER",
    # the user cleared these in the November 2026 upload without changing a row: an underwriting instruction the rate card cannot hold; the age and the RTO area the row already says
    "theft excess in E-cart and E-Rickshaw", "(NCR)(OR BASED DL)",
]
# the change notes of the column REMARKS 1 ("PO reduced by 2.5%", "PO increased by 9%" ...): they describe last month's change, the cell already holds the new payout
CHANGE_NOTE = re.compile(r"^\s*PO\s+(?:was\s+)?(?:reduced|decreased|increased|incresed|increase|decrease)\b[^|]*$", re.I)
# the words of a note that only describes a change of the grid (is_change_note); the verbs include the typos seen in the grids
CHANGE_WORDS = frozenset("po payout disc dic discount tp od by and age gvw uw uws guideline guidelines criteria slab new".split())
CHANGE_VERBS = frozenset("increased increase incresed increaed inceased reduced reduce redcued decreased decrease improved improve changed change revised revise removed added addition addtion".split())
# "For Hazardous category PO will be 5% less" (141 grid rows, goods vehicles). The hazardous category of a policy is not in the MIS and add_tnc does not take part in
# the matching, so the only thing that tells the portal a hazardous vehicle apart is its class:
#   "tanker_rows" = the Tanker class gets the payin HAZARDOUS_CUT points lower on the rows whose own remark already separates tankers ("Tankers", "All Tankers ...");
#                   the other rows that mention it are left as listed and counted in a warning
#   "tanker"      = as above, and every other row that mentions it is split into a Tanker row (payin lower) and the five other classes (the user asked on 26 Oct 2026 to apply
#                   the note wherever it is mentioned: this takes the upload from about 6,700 to 16,400 rows and makes 195 keys contradict each other)
#   "flag"        = not applied, every row that mentions it carries it in the remarks column (the user's working sheet does not reduce it either; "need to apply this if mentioned")
#   "off"         = not applied, one warning
#   "tnc"         = the text 'Hazardous category PO N% less' (N from the grid's own note) goes into add_tnc of every row that carries the note, no flag, the payouts as listed
#                   (the user, 31 Oct 2026: "add it in add_tnc as a condition")
HAZARDOUS_MODE = "tnc"
HAZARDOUS_CUT = 5.0                              # "5% less" read as 5 percentage points of payin (like "PO reduced by 2.5%" elsewhere in the grid)
# the grid's own words for a row that is an extra discount slab above another row of its segment (see open_slabs)
ADD_ON_SLAB = re.compile(r"\badditional\s+slab\b", re.I)
# a row identical (key and payin) to a row of the earlier upload given with --ref keeps that row's from_date ("the grids of September and October were the same")
KEEP_REF_DATES = True
ADDENDUM_ROW_BASE = 10000                        # addendum rows are numbered 10000 + their Excel row in messages and in the contradicting-payout notes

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
    "vehicle_age_max", "make_model_class", "is_ncb", "is_cpa", "is_zd", "cc_min", "cc_max", "sc_min", "sc_max", "add_tnc",
    "tariff_min", "tariff_max",
]


OUTPUT_FOLDER = "shriram"            # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="shriram", script="shriram_broker")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
class EmptySheet(GridError):
    """A sheet that cannot be used at all (no header, no rate rows): the caller leaves it out or asks."""


def _text(v):
    return "" if v is None else str(v).replace("\xa0", " ").replace("​", "").strip()


def norm(v):
    """A cell as one line of text: no line breaks, no double spaces, no non-breaking spaces."""
    return re.sub(r"\s+", " ", _text(v)).strip()


def _col_letter(idx):
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx + 1)


def read_workbook(path):
    """Open with values only. NOT read-only mode: the sheets have merged cells and only the normal mode keeps them intact."""
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def sheet_rows(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


def label_key(s):
    """A label without spaces, punctuation and capitals: 'NCB Status' and 'ncb  status' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def num(v):
    """A cell as a float, or None when it is not a plain number ('APBG', 'WITHDRAW', blank)."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*%?\s*", _text(v))
    return float(m.group(1)) if m else None


def round_half_up(x, places=RATE_DECIMALS):
    q = 10 ** places
    return math.floor(float(x) * q + 0.5 + 1e-9) / q


GRID_FIELDS = {          # field -> header label_keys that name it
    "state": ("state",), "product": ("products", "product"), "dis": ("dis", "dis%", "discount"), "po": ("po", "payout", "popercent"),
    "ptype": ("policytype",), "age": ("age",), "uw": ("uwremarks", "uwremark"), "rem1": ("remarks1", "remark1"), "eff": ("effectivedate", "effdate"),
    "rto": WORKING_HEADERS,          # the person's RTO working list (31 Oct 2026): optional, written exactly as typed
}
GRID_REQUIRED = ("state", "product", "po", "ptype", "age")


TWIN_PAYIN_FIELDS = ("po",)       # a payin column that is there twice under one heading: the LOWEST payin of the twins is written (the user, 12 Nov 2026); any other field twice stops the run
TWIN_ENTRIES = []                  # grid rows whose twin payin columns differ: the sheet 'Twin columns' of the review workbook (registered by build after ManualReview())


class TwinCols(dict):
    """{field: column} of a header row, plus `.twins` = {field: [every column with the SAME heading]} for the payin fields that are there more than once"""
    twins = {}


def find_header(rows, fields=GRID_FIELDS, required=GRID_REQUIRED):
    """(header row index, {field: column}) of the first row (within HEADER_SCAN_ROWS) that names every required field, else None."""
    for i, r in enumerate(rows[:HEADER_SCAN_ROWS]):
        keys = [label_key(c) for c in r]
        cols, twins = {}, {}
        for f, names in fields.items():
            for j, k in enumerate(keys):
                if k and k in names:
                    if f not in cols:
                        cols[f] = j
                    elif k == keys[cols[f]]:                # the SAME heading twice (a copy beside the original); a differently worded second column (the person's own mapping columns) is not
                        twins.setdefault(f, [cols[f]]).append(j)
        if all(f in cols for f in required):
            hard = {f: js for f, js in twins.items() if f not in TWIN_PAYIN_FIELDS}
            if hard:                                        # the same heading twice for something that is no payin (DIS %, STATE ...): there is no 'lowest' of two discount bands - which is meant is not in the sheet
                from openpyxl.utils import get_column_letter
                f, js = sorted(hard.items())[0]
                raise GridError(f"the header row {i + 1} has {len(js)} columns with the heading '{f}' ({', '.join(repr(_text(r[j])) + ' in column ' + get_column_letter(j + 1) for j in js)}) - expected one; "
                                f"which of them is meant is not in the sheet, so nothing is written (delete or rename the one that is not this month's, and run again)")
            cols = TwinCols(cols)
            cols.twins = twins                              # payin fields only (the others stopped above)
            return i, cols
    return None


def find_grid_sheet(wb, ask, log=say):
    """The rate sheet: a sheet called like GRID_SHEETS or "GRID <month> ' <yy>" (the name changes every month: GRID OCT' 26, GRID SEP' 26), else any sheet whose header
    names STATE / PRODUCTS / % PO / POLICY TYPE / AGE.  The short-term policy sheet has the same header and is never the rate sheet."""
    wanted = {label_key(n) for n in GRID_SHEETS}
    named = lambda n: label_key(n) in wanted or label_key(n).startswith("grid")
    order = sorted(wb.sheetnames, key=lambda n: (not named(n), wb.sheetnames.index(n)))
    found = []
    for name in order:
        if label_key(name) == label_key(SHORT_TERM_SHEET):
            continue
        h = find_header(sheet_rows(wb, name))
        if h:
            found.append((name, h))
    if not found:
        raise GridError("no sheet of the workbook has the rate-table header (STATE | PRODUCTS | DIS % | % PO | POLICY TYPE | AGE) - is this the Shriram broker grid?")
    if len(found) > 1 and not named(found[0][0]):
        pick = ask.choose("more than one sheet looks like the rate table", [(n, n) for n, _ in found],
                          question="More than one sheet has the rate-table header. Which one holds the Shriram rates?", short="rate sheet")
        found = [f for f in found if f[0] == pick]
    return found[0]


def read_state_spellings(rows, sheet):
    """A state the grid spells another way (STATE_SPELLINGS) is written as the state itself, so that its rows are converted and every rule that compares rows of one state sees them together.
    Returns the warnings that say so: nothing is renamed in silence."""
    known = {label_key(k): v for k, v in STATE_SPELLINGS.items()}
    seen = {}
    for g in rows:
        to = known.get(label_key(g["state"]))
        if to:
            seen[(g["state"], to)] = seen.get((g["state"], to), 0) + 1
            g["state"] = to
    return [f"'{sheet}': the state '{was}' is read as {to} ({n} rate row(s))" for (was, to), n in seen.items()]


def read_grid(wb, ask, log=say, working=True):
    """-> (rows, warnings). One dict per rate row: r (Excel row), state, product, dis, po, ptype, age, uw, rem1, eff (all text, blanks = ''), rto (the person's working-list name, '' = none:
    `working` False = not read, the addendum)."""
    name, (hdr, cols) = find_grid_sheet(wb, ask, log)
    rows = sheet_rows(wb, name)
    out, warnings = [], []
    twins = getattr(cols, "twins", {})
    for f, js in twins.items():
        from openpyxl.utils import get_column_letter
        warnings.append(f"'{name}': the payout column '{_text(rows[hdr][js[0]])}' is there {len(js)} times (columns {', '.join(get_column_letter(j + 1) for j in js)}): "
                        f"the LOWEST payin of them is written for each entry (the rows where they differ are listed in the sheet 'Twin columns')")
    if not working:
        cols = {f: c for f, c in cols.items() if f != "rto"}
    for i in range(hdr + 1, len(rows)):
        r = rows[i]
        get = lambda f: r[cols[f]] if f in cols and cols[f] < len(r) else None
        pos = [get("po")]
        if twins.get("po"):                                 # a payin column there twice: every twin's value is a candidate; a blank twin cell is no payin
            pos = [r[j] if j < len(r) else None for j in twins["po"]]
            if any(_text(v) != "" for v in pos):
                pos = [v for v in pos if _text(v) != ""]
            plain = [v for v in pos if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if len(pos) > 1 and len(plain) == len(pos):     # plain numbers: the lowest of the twins is the payin of this grid row
                if len(set(plain)) > 1:
                    TWIN_ENTRIES.append(dict(sheet=name, excel_row=i + 1, payins=" / ".join(str(v) for v in plain), written=min(plain)))
                pos = [min(plain)]
        if all(_text(get(f)) == "" for f in ("state", "product", "ptype")) and _text(pos[0]) == "":
            continue
        if _text(get("state")) == "" or _text(get("product")) == "":
            warnings.append(f"'{name}' row {i + 1} has a payout but no state or no product - left out: {[_text(x) for x in r[:6]]}")
            continue
        for po in pos:
            out.append(dict(r=i + 1, sheet=name, state=norm(get("state")), product=norm(get("product")), dis=get("dis"), po=po,
                            ptype=norm(get("ptype")), age=norm(get("age")), uw=norm(get("uw")), rem1=norm(get("rem1")), eff=norm(get("eff")), rto=working_value(get("rto"))))
    warnings.extend(read_state_spellings(out, name))
    if working:
        has = [g for g in out if g["rto"]]
        working_table(name, _text(rows[hdr][cols["rto"]]) if "rto" in cols else None, len(has), [g["r"] for g in out if not g["rto"]] if "rto" in cols else [])
    for f in ("dis", "uw", "rem1", "eff"):
        if f not in cols:
            warnings.append(f"'{name}' has no '{f}' column (looked for {GRID_FIELDS[f]}) - what it carried is not in the output")
    log(f"'{name}': {len(out)} rate rows (header on row {hdr + 1}, columns {sorted(cols)})")
    return out, warnings


def read_addendum(path, ask, log=say):
    """The addendum workbook: the same columns as the rate sheet (its extra RTO / MAKE mapping columns are ignored). -> (rows, warnings); the rows are numbered ADDENDUM_ROW_BASE + Excel row."""
    _, wb = open_file(ask, path, "the Shriram addendum", read_workbook, EXCEL_EXTS)
    rows, warnings = read_grid(wb, ask, log, working=False)
    for g in rows:
        g["r"] += ADDENDUM_ROW_BASE
        g["src"] = "addendum"
    return rows, warnings


def _overlap(a, b):
    return min(a[1], b[1]) - max(a[0], b[0]) > 0.005


def _covers(bands, target, eps=0.011):
    """True when the union of the GVW bands [(lo, hi)] covers the target band (adjacent bands count: 20000.01 meets 20000.01)"""
    cur = target[0]
    for lo, hi in sorted(bands):
        if lo > cur + eps:
            return False
        cur = max(cur, hi)
        if cur >= target[1] - eps:
            return True
    return cur >= target[1] - eps


def apply_addendum(grid, add, warnings, log=say):
    """The addendum rows override the grid rows (see the docstring of the script).  Returns the new row list: the grid rows (some with `drop` = the policy parts an addendum row replaced) + the addendum rows.
    Goods vehicles (kind gcv4w) are matched by state and GVW band; other products are only compared by state, product and policy type, and flagged, never replaced."""
    usable = []
    for a in add:
        kind, band = classify(a["product"])
        a["_kind"], a["_band"], a["_area"], a["_subs"] = kind, band, area_of(a["state"]), policy_subs(a["ptype"]) or []
        if kind is None or a["_area"] is None or not a["_subs"] or parse_po(a["po"]) is None:
            warnings.append(f"addendum row {a['r']} ({a['state']} | {a['product']} | {a['ptype']} | {_text(a['po'])}) is not readable - it replaces nothing and is converted only if the rules read it")
            a["_override"] = False
        else:
            a["_override"] = True
            usable.append(a)
    replaced, partial, touched = [], [], set()
    for g in grid:
        kind, band = classify(g["product"])
        subs, area = policy_subs(g["ptype"]) or [], area_of(g["state"])
        if kind is None or area is None:
            continue
        for part in subs:
            if kind == "gcv4w" and band:
                mates = [a for a in usable if a["_kind"] == "gcv4w" and a["_band"] and a["_area"] == area and part in a["_subs"] and _overlap(a["_band"], band)]
                if not mates:
                    continue
                touched.update(a["r"] for a in mates)
                if part in ("pkg", "stp") and _covers([a["_band"] for a in mates], band):
                    g.setdefault("drop", set()).add(part)
                    replaced.append((g["r"], part, sorted(a["r"] for a in mates)))
                else:
                    rows_txt = ", ".join(str(a["r"]) for a in mates)
                    g.setdefault("flags", []).append(f"the addendum row(s) {rows_txt} overlap this grid row ({part}) only in part - both are written, check the weight band")
                    for a in mates:
                        a.setdefault("flags", []).append(f"this addendum row overlaps grid row {g['r']} ({part}) only in part - both are written, check the weight band")
                    partial.append((g["r"], part, sorted(a["r"] for a in mates)))
            else:
                mates = [a for a in usable if a["_kind"] == kind and a["_area"] == area and part in a["_subs"] and label_key(a["product"]) == label_key(g["product"])]
                for a in mates:
                    touched.add(a["r"])
                    g.setdefault("flags", []).append(f"the addendum row {a['r']} covers the same state, product and policy type ({part}) - both are written, check which one applies")
                    a.setdefault("flags", []).append(f"this addendum row covers the same state, product and policy type ({part}) as grid row {g['r']} - both are written, check which one applies")
                    partial.append((g["r"], part, [a["r"]]))
    new_rows = [a["r"] for a in add if a["r"] not in touched]
    log(f"Addendum: {len(add)} rows; {len(replaced)} grid row part(s) replaced, {len(partial)} overlap(s) left as they are and flagged, {len(new_rows)} addendum row(s) with no grid counterpart (added).")
    if replaced:
        log("  replaced: " + "; ".join(f"grid row {r} ({part}) by addendum row {', '.join(map(str, ms))}" for r, part, ms in replaced[:12]) + (" ..." if len(replaced) > 12 else ""))
    if partial:
        warnings.append(f"{len(partial)} grid row part(s) overlap an addendum row only in part (not trimmed, both written and flagged): "
                        + "; ".join(f"grid {r} ({part}) / addendum {', '.join(map(str, ms))}" for r, part, ms in partial[:8]) + (" ..." if len(partial) > 8 else ""))
    return list(grid) + list(add)


# ---- the decline lists
CODE_RX = re.compile(r"\b([A-Z]{2})\s*[-_]?\s*(\d{1,2})\b")                # 'HR-19', 'SK01', 'TN_85'
PAIR_RX = re.compile(r"\b([A-Z]{2})\s*/\s*([A-Z]{2})\s*-?\s*(\d{1,2})\b")


def codes_in(text):
    """RTO codes named in a cell: 'HR-19,HR-84' -> {HR19, HR84}; 'TS/TG-05' -> {TS05, TG05}; 'SK01' -> {SK01}."""
    t = _text(text).upper()
    out = set()
    for a, b, n in PAIR_RX.findall(t):
        out |= {a + n.zfill(2), b + n.zfill(2)}
    t = PAIR_RX.sub(" ", t)
    for a, n in CODE_RX.findall(t):
        out.add(a + n.zfill(2))
    return out


def _has_codes(col):
    """check for `find_tables`: the column the header says holds RTO codes really holds them (half of its cells, at least)"""
    def check(body, cols):
        cells = [r[cols[col]] for r in body[:60] if len(r) > cols[col] and _text(r[cols[col]])]
        return bool(cells) and sum(1 for c in cells if codes_in(c)) * 2 >= len(cells)
    return check


class Declines:
    """The sheets 'Declined-Excluded' (product x state x RTO) and 'PAN India' (RTOs declined for everything except the exempt products).
    decline(labels, letters, exempt) -> the RTOs taken out of an area for a product: the sheet's entries for that product and state when it has
    any, else the pan-India RTOs of the state (unless the product is exempt); a whole state declined pan-India has no RTO left at all."""

    def __init__(self):
        self.entries = []            # (label_key, state text, codes, remark)
        self.pan = {}                # letters -> codes (the 'Pan India Except (...)' block)
        self.whole = set()           # letters of the states declined for everything ('Pan India')
        self.exempt_text = ""
        self.found = False
        self.declined_sheet, self.pan_sheet = DECLINED_SHEET, PAN_SHEET        # where the tables were really found (read)
        self.last_sheets = set()     # the sheets the last decline() took RTOs from (for the warning text)
        self.labels = {}             # label_key -> product text, to warn about a product the rules do not know

    def _declined_by_values(self, wb, warnings):
        """The declined-RTO table of a sheet called like 'Declined-Excluded' whose header does not say 'RTO Code' (a deleted or reworded header): the columns are inferred from the VALUES - the
        column whose cells are RTO codes, the text columns to its left (product, state), the remarks two columns after it - and the run says so in the warnings."""
        name = sheet_like(wb, DECLINED_SHEET, ("declined", "excluded"))
        if name is None:
            return None
        rows = sheet_rows(wb, name)
        best = None
        for j in range(max((len(r) for r in rows), default=0)):
            cells = [r[j] for r in rows if len(r) > j and _text(r[j])]
            n = sum(1 for c in cells if codes_in(c))
            if n and n * 2 >= len(cells) and (best is None or n > best[1]):
                best = (j, n)
        if best is None:
            return None
        code = best[0]
        texts = [j for j in range(code) if any(len(r) > j and _text(r[j]) and not codes_in(r[j]) for r in rows)]
        if not texts:
            return None
        cols = {"product": texts[0], "code": code, "remarks": code + 2}
        if code - 1 > texts[0]:
            cols["state"] = code - 1
        head = next((i for i, r in enumerate(rows[:15]) if any(head_match(c, "product") for c in r)), 0)
        warnings.append(f"the table of the declined RTOs on '{name}' has no 'RTO Code' header: its columns were inferred from the values (product, state, RTO code, RTO name, remarks)")
        return (name, head, cols, rows[head + 1:])

    def read(self, wb, warnings, ask=None, log=say):
        """Reads the two tables by their headers wherever they are (any sheet, any column, any title rows above): 'Declined-Excluded' says Product / RTO State / RTO Code /
        RTO Name / Remarks, 'PAN India' says Declined RTO / Decline RTO City / State / Product. A table that is not there is reported, never skipped silently."""
        hit = pick_table(find_tables(wb, DECLINED_FIELDS, DECLINED_REQUIRED, _has_codes("code")), DECLINED_SHEET, "the declined RTOs (product, state, RTO code)", ask, warnings, log)
        if hit is None:
            hit = self._declined_by_values(wb, warnings)
        used = set()
        if hit:
            self.found = True
            self.declined_sheet = hit[0]
            used.add(hit[0])
            cols = hit[2]
            at = lambda r, k: (r[cols[k]] if k in cols and len(r) > cols[k] else None)
            for r in hit[3]:
                if _text(at(r, "product")) and _text(at(r, "code")) and label_key(at(r, "product")) != "product":
                    codes = codes_in(at(r, "code"))
                    if codes:
                        extra = r[cols["remarks"]:cols["remarks"] + 2] if "remarks" in cols else []
                        self.entries.append((label_key(at(r, "product")), norm(at(r, "state") or ""), codes, " ".join(norm(x) for x in extra if _text(x))))
                        self.labels.setdefault(label_key(at(r, "product")), norm(at(r, "product")))
        else:
            warnings.append(f"no sheet with the declined RTOs (a table headed 'Product' and 'RTO Code'; usually '{DECLINED_SHEET}') - declined RTOs are not taken out of any area")
        hit = pick_table(find_tables(wb, PAN_FIELDS, PAN_REQUIRED, _has_codes("code"), exclude=used), PAN_SHEET, "the RTOs declined for every product (declined RTO, product)", ask, warnings, log)
        if hit:
            self.pan_sheet = hit[0]
            cols = hit[2]
            product = ""
            for r in hit[3]:
                if len(r) > cols["product"] and _text(r[cols["product"]]):
                    product = norm(r[cols["product"]])
                if not r or len(r) <= cols["code"] or not _text(r[cols["code"]]):
                    continue
                codes = codes_in(r[cols["code"]])
                if not codes:
                    continue
                if re.match(r"pan\s*india\s*except", product, re.I):
                    self.exempt_text = self.exempt_text or product
                    for c in codes:
                        self.pan.setdefault(c[:2], set()).add(c)
                elif re.fullmatch(r"pan\s*india", product, re.I):
                    self.whole |= {c[:2] for c in codes}
        else:
            warnings.append(f"no sheet with the pan-India declined RTOs (a table headed 'Declined RTO' and 'Product'; usually '{PAN_SHEET}') - they are not taken out of any area")

    def decline(self, labels, letters, exempt=False):
        out = set()
        self.last_sheets = set()
        for L in letters:
            if L in self.whole:
                out |= {"*" + L}                                    # marker: the whole state is declined
                self.last_sheets.add(self.pan_sheet)
                continue
            mine = set()
            hit = False
            for lab, _st, codes, _rem in self.entries:
                if lab in labels and any(c.startswith(L) for c in codes):
                    hit = True
                    mine |= {c for c in codes if c.startswith(L)}
            if hit:
                out |= mine
                self.last_sheets.add(self.declined_sheet)
            elif not exempt:
                out |= self.pan.get(L, set())
                if self.pan.get(L):
                    self.last_sheets.add(self.pan_sheet)
        return out

    def remarks_for(self, labels, letters):
        return [(rem, sorted(c for c in codes if c[:2] in letters)) for lab, _st, codes, rem in self.entries
                if lab in labels and rem and not re.fullmatch(r"(declined|excluded)\b[\s\w().,&-]*|\d+(st|nd|rd|th)\s+\w+\s+\d{4}", rem, re.I)]


def metro_codes(wb):
    """Every RTO code listed in the sheet 'Metro RTO Codes' (Bangalore, Chennai, Hyderabad, Coimbatore ... ), or None when the sheet is missing."""
    name = sheet_like(wb, METRO_SHEET, ("metro",))
    if name is None:                                        # renamed: the sheet that says 'metro' in its first rows and is full of RTO codes (every cell is read, so the columns' places do not matter)
        for n in wb.sheetnames:
            rows = sheet_rows(wb, n)
            if find_header(rows):
                continue                                    # the rate sheet itself
            if "metro" in _hwords(" ".join(str(c) for r in rows[:6] for c in r if isinstance(c, str))) and sum(1 for r in rows for c in r if isinstance(c, str) and codes_in(c)) >= 10:
                name = n
                break
    if name is None:
        return None
    out = set()
    for r in sheet_rows(wb, name):
        for c in r:
            if isinstance(c, str):
                out |= codes_in(c)
    return out


# 'Decline Product [MISC.D - OTHERS (BODY TYPE GARBAGE CARRIER OR GARBAGE COMPACTOR)' - a line of the sheet 'Declined vehicle' (new in the November 2026 grid; the first build did not read that sheet's
# text at all and said nothing).  A body type is not something the portal matches on, so it is written the way the person already records the bodies a MISC-D others row leaves out: into the exclusion
# text of add_tnc ('EX:Crane,Tractor,Ambulance' -> 'EX:Crane,Tractor,Ambulance,Garbage Carrier,Garbage Compactor'; the person's choice of 4 Nov 2026).  A line this script cannot write that way is flagged.
DECLINE_PRODUCT = re.compile(r"decline\s+product\s*\[\s*(?P<product>[^(\[\]]+?)\s*(?:\((?P<what>[^)\]]*)\)?)?\s*\]?\s*$", re.I)
DECLINE_PRODUCT_ROWS = {"miscd_others": ("MISCD", "MISCD-Others")}            # the kind of `classify` -> (product, make_model_class) of the rows it stands for
DECLINE_BODY = re.compile(r"body\s+type\s+(?P<bodies>.+)$", re.I)


def decline_product_notes(wb):
    """-> [(the line as written, the product label, the body types it names)] of every 'Decline Product [...]' line of the sheet 'Declined vehicle' (found by its name, spaces and capitals ignored);
    the body types are the words after 'BODY TYPE', split at 'OR' / ',' / '&' / 'AND' and written Like This ('GARBAGE  CARRIER OR GARBAGE COMPACTOR' -> Garbage Carrier, Garbage Compactor); [] when there are none"""
    name = sheet_like(wb, "Declined vehicle", ("declined", "vehicle"))
    out = []
    for r in (sheet_rows(wb, name) if name else []):
        for c in r:
            t = norm(c)
            m = DECLINE_PRODUCT.search(t) if t else None
            if m:
                b = DECLINE_BODY.match(norm(m.group("what") or ""))
                bodies = [x.strip().title() for x in re.split(r"\s+or\s+|\s*[,&]\s*|\s+and\s+", b.group("bodies"), flags=re.I) if x.strip()] if b else []
                out.append((t, m.group("product").strip(), bodies))
    return out


def add_declined_bodies(tnc, bodies):
    """The T&C of a MISC-D others row with the declined body types written into its exclusion list.  'EX:Crane,Tractor,Ambulance' gets them at the end of the list, 'EX:Crane,Tractor, Ambulance & other than
    Combined Harvester' before the 'other than' clause, a row with no T&C at all gets 'EX:<bodies>'.  Any other T&C is left as it is: a row for ONE body ('JCB /-', 'Combined Harvester /-') cannot have the
    declined body among its vehicles."""
    if not bodies:
        return tnc
    add = ",".join(bodies)
    if not tnc:
        return "EX:" + add
    m = re.match(r"(?P<head>EX:.*?)(?P<tail>\s+&\s+other\s+than\b.*)?$", tnc, re.I)
    return (m.group("head") + "," + add + (m.group("tail") or "")) if m else tnc


# ---- RTO areas -> master groups
class Rtos:
    """Turns an area (the STATE column) minus the declined RTOs into new_rto_list: the state code(s) when nothing is taken out, otherwise the master
    group that holds EXACTLY the remaining RTOs.  Nothing is invented: if the master has no such group the whole area is written and the caller
    flags the rows (the group is named in the message so it can be created in the portal)."""

    def __init__(self, masters):
        self.m = masters
        self.all = set(masters.rto.get(ALL_INDIA, ()))
        self.gaps = {}                                  # "what is missing in the master" -> the RTO codes the missing group would hold
        self.ncr = masters.codes(NCR_GROUP) - masters.codes("DL")          # the NCR RTOs outside Delhi (UP 14 / 16 / 37, HR 26 / 38 / 51 / 55)
        self.by_content = {}
        for name, codes in masters.rto.items():
            self.by_content.setdefault(frozenset(codes), []).append(name)

    def letters_codes(self, letters):
        """The RTOs of the states with these letters: the master's state group when it has one (ALLINDIA lacks OR and TG), else ALLINDIA's codes."""
        out = set()
        for L in letters:
            got = self.m.codes(L)
            out |= got if got else {c for c in self.all if c[:2] == L}
        return out

    def piece(self, p):
        """(codes, token, letters) of one piece of an area"""
        kind, v = p
        if kind == "codes":
            return self.letters_codes(v), ",".join(v), set(v)
        codes = self.m.codes(v)
        return codes, v, {c[:2] for c in codes}

    def pick(self, codes):
        names = self.by_content.get(frozenset(codes), [])
        names = [n for n in names if n != ALL_INDIA]
        if not names:
            return None

        def rank(n):
            pref = next((i for i, p in enumerate(RTO_NAME_PREFERENCE) if n.upper().startswith(p)), len(RTO_NAME_PREFERENCE))
            return (any(a in n.upper() for a in RTO_NAME_AVOID), pref, len(n), n)
        return sorted(names, key=rank)[0]

    def resolve(self, area, declines, labels, exempt=False, include=None, exclude=None, extra=frozenset(), include_names=(), sheet=""):
        """-> (new_rto_list, [what is missing in the master]).  `include` / `exclude` are sets of RTO codes from the remarks, `extra` more RTOs to take out.
        The name is an RtoScope: when the area is narrower than whole states it also carries, in plain English, the condition and the exact part (`rto_cell` writes
        them next to the cluster name in new_rto_list, with the product and the sub-product; the user's rule of 30 Oct 2026)."""
        if area == ALL_INDIA:
            return RtoScope(ALL_INDIA), []
        tokens, missing, parts, why, whole, warns = [], [], [], [], 0, []
        shown = lambda x: re.sub(RTO_STRIP, "", x)                  # a master group is shown without its insurer / month prefix
        for p in area:
            base, token, letters = self.piece(p)
            if not base:
                tokens.append(token)                                 # a group the master lacks: check_names flags it
                whole += 1
                continue
            gone = set(extra)
            marked = declines.decline(labels, letters, exempt)
            sources = set(getattr(declines, "last_sheets", ()))                # where this piece's RTOs were taken out (the sheets named in a new-mapping warning)
            whole_gone = {m[1:] for m in marked if m.startswith("*")}
            gone |= {m for m in marked if not m.startswith("*")}
            target = {c for c in base if c not in gone and c[:2] not in whole_gone}
            reasons = []
            if any(c in gone or c[:2] in whole_gone for c in base if c not in extra):
                reasons.append("the insurer declines some RTOs of this state for this product so they are left out")
            if extra and base & set(extra):
                reasons.append("the NCR RTOs belong to the Delhi NCR area so they are left out of the other states")
            if include is not None and letters & {c[:2] for c in include}:
                if target - include:
                    reasons.append("the grid row names only some RTOs of this state")
                    sources.add(sheet or "the grid")
                target &= include
            if exclude and letters & {c[:2] for c in exclude}:
                if target & exclude:
                    reasons.append("the grid row leaves some RTOs of this state out")
                    sources.add(sheet or "the grid")
                target -= exclude
            if not target:
                continue
            if target == base:
                tokens.append(token)
                whole += 1
                continue
            cut = sorted(base - target)
            part = f"{shown(token)} without {plain_list(cut)}" if len(cut) <= len(target) else f"only {plain_list(target)} of {shown(token)}"
            got = self.pick(target)
            if got and RTO_NAMES == "cluster" and _single_rtos(got):
                got = None                         # single RTOs (RJ41) are not a cluster name: the state is the name and the part says which RTOs (the user, 30 Oct 2026)
            if not got and self.ncr and target & self.ncr and target - self.ncr:
                got = self.pick(target - self.ncr)                 # the NCR RTOs belong to the Delhi & NCR area: a group without them is accepted
            names = [x for x in include_names if self.m.codes(x) & target]
            if not got and names and include is not None and letters & {c[:2] for c in include}:
                cover = set().union(*[self.m.codes(x) for x in names])      # the partition the remarks named (Bangalore, a zone, metro ...)
                tokens.append(",".join(names))
                parts.append(f"the {' and '.join(shown(n) for n in names)} part of {shown(token)}")
                reasons.append("the grid row names a part of this state")
                why.extend(reasons)
                if cover != target:
                    missing.append(f"{', '.join(names)} without {_codes_text(sorted(cover - target))}")
                    self.gaps[missing[-1]] = sorted(target)
                continue
            why.extend(reasons or ["this part of the state has its own rate"])
            if got:
                tokens.append(got)
                parts.append(part)
            elif RTO_NAMES == "master":
                # the master has no group with exactly these RTOs: the cell says so in plain text (master_builder.py reads it); nothing is guessed and nothing is widened to the whole state
                warns.append(master_text(" + ".join(sorted(sources)) or sheet or "the grid", sorted(target)))
                self.gaps[f"{token} {len(target)} RTOs"] = sorted(target)
            else:
                tokens.append(token)
                parts.append(part)
                cut = sorted(base - target)
                missing.append(f"{token} without {_codes_text(cut)}" if len(cut) <= len(target) else f"only {_codes_text(sorted(target))} of {token}")
                self.gaps[missing[-1]] = sorted(target)
        out = []
        for t in tokens + warns:
            if t not in out:
                out.append(t)
        if RTO_NAMES in ("cluster", "master"):
            missing = []                                            # the condition is written in the RTO cell itself: nothing is 'missing in the master' any more
        part_text = " and ".join(parts) + (" and the whole of every other state named in the cluster name" if parts and whole else "")
        return RtoScope(",".join(out), "; ".join(dict.fromkeys(why)), part_text if why else ""), missing


def _single_rtos(name):
    """True for a name that is only RTO codes ('RJ41', 'RJ14,RJ41'): a list of individual RTOs, not a cluster"""
    return bool(name) and all(re.fullmatch(r"[A-Z]{2}\d{1,3}", p.strip()) for p in str(name).split(","))


RTO_NAMES = os.environ.get("GRID_RTO_NAMES", "master")       # Shriram (31 Oct 2026): the master's group name when the RTO codes are exactly a group, else a plain-text warning for master_builder.py
RTO_STRIP = r"^(?:SHRIRAM|SGIC)_(?:[A-Za-z]+\d{2}_)?"       # the insurer (+ month) prefix of the master's cluster groups (new_rto_list carries the bare cluster, 30 Oct 2026)


def _codes_text(codes):
    """['HR16', 'HR17', 'HR19'] -> 'HR 16, 17, 19'"""
    by = {}
    for c in codes:
        by.setdefault(c[:2], []).append(c[2:])
    return "; ".join(f"{k} {', '.join(v)}" for k, v in by.items())


def parse_code_list(text, default_letters=()):
    """'JK-01,04,06,08' -> {JK01, JK04, JK06, JK08}; 'RJ04, RJ06' -> {RJ04, RJ06}; 'WB-02 & 06' -> {WB02, WB06}. A bare number takes the letters before it."""
    out, letters = set(), (list(default_letters)[:1] or [None])[0]
    for m in re.finditer(r"([A-Za-z]{2})?\s*[-/ ]?\s*(\d{1,2})(?!\d)", _text(text)):
        L, n = m.group(1), m.group(2)
        if L and L.upper() in ("TO", "OR", "IN", "OF", "AT", "ON", "AS"):
            if L.upper() in ("TO", "OF", "AT", "ON", "IN"):
                L = None
        if L:
            letters = L.upper()
        if letters:
            out.add(letters + n.zfill(2))
    return out


# ---- product labels
def gvw_band(label):
    """GVW band (kg) of a goods-vehicle label -> (cc_min, cc_max) in the +0.01 convention.
    'UPTO 2800 GVW' (0, 2800.01); 'ABOVE 2801 GVW TO 3500 GVW' (2800.01, 3500.01); '12001 TO 20000' (12000.01, 20000.01); 'Above 50000' (50000.01, 99999)."""
    t = _text(label).upper().replace(",", "")
    nums = [int(x) for x in re.findall(r"(?<!\d)\d{3,6}(?!\d)", t)]
    start = lambda n: round(n - 1 + 0.01, 2) if n % 100 == 1 else round(n + 0.01, 2)
    if len(nums) >= 2:
        a, b = sorted(nums[:2])
        return start(a), round(b + 0.01, 2)
    if len(nums) == 1:
        n = nums[0]
        if re.search(r"UP\s*TO|UPTO|BELOW", t):
            return 0, round(n + 0.01, 2)
        if re.search(r"ABOVE|OVER|MORE", t):
            return start(n), CC_OPEN_END
    return None


def classify(label):
    """(kind, extra) of a PRODUCTS label; kind None = not a product this script knows."""
    k = label_key(label)
    if k.startswith("privatecar"):
        return ("pc_diesel" if "diesel" in k else "pc_petrol"), None
    if "corporatebus" in k:
        return "corp", None
    if "schoolbus" in k:
        return "school", None
    if k.startswith("pccv4w"):
        if re.search(r"upto61|upto6\+?1|61", k) and "710" not in k:
            return "taxi06", None
        if re.search(r"7to10|710", k):
            return "taxi710", None
    if k.startswith("pccv3w"):
        if "erickshaw" in k or "ecart" in k:
            return "erick", None
        if "otherthandiesel" in k:
            return "p3w_other", None
        if "diesel" in k:
            return "p3w_diesel", None
    if k.startswith("gccv3w"):
        return "g3w", None
    if k.startswith("miscd"):
        return ("tractor" if "tractor" in k else "miscd_others" if "others" in k else None), None
    if "newmahindra" in k:
        return "newmah", None
    if k.startswith("gccv") and re.search(r"lcv|mcv|hcv|above42501", k):
        band = gvw_band(label)
        return ("gcv4w", band) if band else (None, None)
    return None, None


# declined-sheet product labels (label_key) that apply to a product kind
def decline_labels(kind, band=None):
    if kind in ("pc_petrol",):
        return ["privatecar"]
    if kind == "pc_diesel":
        return ["privatecar", "privatecardiesel"]
    if kind == "taxi06":
        return ["pccv4w61"]
    if kind == "taxi710":
        return ["pccv4w710"]
    if kind == "g3w":
        return ["gccv3wexceptecart"]
    if kind == "p3w_diesel":
        return ["pccv3wdiesel", "pccv3wotherthanelectric"]
    if kind == "p3w_other":
        return ["pccv3wotherthandiesel", "pccv3wotherthanelectric"]
    if kind == "tractor":
        return ["miscdtractor"]
    if kind == "gcv4w" and band:
        lo, hi = band
        if hi <= 7500.01:
            labs = ["gccvlcvupto7500gvw"]
            if lo >= 2800:
                labs.append("gccvlcv2801to7500gvw")
            if lo >= 3500:
                labs.append("gccvlcvabove3500gvw")
            return labs
        if hi <= 12000.01:
            return ["gccvmcv"]
        return ["gccvhcv"] + (["gccvhcvabove50000gvw"] if lo >= 50000 else [])
    return []


EXEMPT_KINDS = {"erick", "school", "corp"}       # 'Pan India Except (PCCV 3W E-Rickshaw, E Cart & E Bike, PCCV 4W School bus and PCCV 4W Corporate bus)'


# ---- policy type, payout, age
def policy_subs(text):
    k = label_key(text)
    table = {"p": ["pkg"], "l": ["stp"], "pl": ["pkg", "stp"], "psaod": ["pkg", "saod"], "saod": ["saod"], "bundle13": ["b13"], "": []}
    return table.get(k)


def parse_po(v):
    """(kind, od, tp) of a payout cell: plain 25 / 'od' '15 OD' / 'net' '16 Net' / 'odtp' '15 OD + 2.5 TP' / 'irda'; None if unreadable."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return ("plain", float(v), None)
    t = norm(v)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?", t)
    if m:
        return ("plain", float(m.group(1)), None)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?\s*OD", t, re.I)
    if m:
        return ("od", float(m.group(1)), None)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?\s*Net", t, re.I)
    if m:
        return ("net", float(m.group(1)), None)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?\s*OD\s*\+\s*(\d+(?:\.\d+)?)\s*%?\s*TP", t, re.I)
    if m:
        return ("odtp", float(m.group(1)), float(m.group(2)))
    if t.upper() == "IRDA":
        return ("irda", IRDA_RATE, None)
    return None


def parse_age(text):
    """-> dict(pkg=(lo, hi) or None, stp=(lo, hi) or None, new=bool, old=bool).  'upto 15 years' -> (0, 15.01); '4 to 20 years' -> (3.01, 20.01);
    'upto 15 years & upto 25 Years for STP' -> pkg (0, 15.01), stp (0, 25.01); 'NEW' -> new."""
    t = norm(text).lower().rstrip(".")
    out = dict(pkg=None, stp=None, new=False, old=False)
    if not t:
        return out
    if re.fullmatch(r"new", t):
        out["new"] = True
        return out
    if re.match(r"old\b", t):
        out["old"] = True
        t = re.sub(r"^old\s*[,(]*\s*(age\s*)?", "", t).rstrip(")")

    def span(s):
        m = re.search(r"(?:upto|up to|below|<=?)\s*(\d+)", s)
        if m:
            return 0, round(int(m.group(1)) + 0.01, 2)
        m = re.search(r"(\d+)\s*(?:years?)?\s*(?:to|-)\s*(\d+)", s)
        if m:
            return round(int(m.group(1)) - 1 + 0.01, 2), round(int(m.group(2)) + 0.01, 2)
        return None
    parts = [p.strip() for p in re.split(r"\s*(?:&|\band\b)\s*(?=(?:upto|up to|\d+\s*(?:years?)?\s*(?:to|-)))", t) if p.strip()]
    stp = [p for p in parts if "stp" in p]
    pkg = [p for p in parts if "stp" not in p]
    s_pkg = span(pkg[0]) if pkg else None
    s_stp = span(stp[0]) if stp else None
    if re.search(r"package\s+and", t):
        m = re.search(r"(\d+)\s*to\s*(\d+)\s*years\s*package\s+and\s*(\d+)\s*to\s*(\d+)\s*years?\s*for\s*stp", t)
        if m:
            s_pkg = (round(int(m.group(1)) - 1 + 0.01, 2), round(int(m.group(2)) + 0.01, 2))
            s_stp = (round(int(m.group(3)) - 1 + 0.01, 2), round(int(m.group(4)) + 0.01, 2))
    if s_pkg and not s_stp and not stp:
        s_stp = s_pkg
    if s_stp and not s_pkg and not pkg:
        s_pkg = None
    out["pkg"], out["stp"] = s_pkg, s_stp
    return out


# ---- the UW REMARKS / REMARKS 1 columns: rules that turn a phrase into an effect on the rows
class Spec:
    """What the remarks of one grid row ask for.  Every phrase a rule understands is used up; what is left is flagged, never guessed at."""

    def __init__(self):
        self.mahindra_split = False        # 'Except New Mahindra': an all-makes row + a Mahindra row for old vehicles
        self.exclude = set()               # makes (TATA / ASHOK / MAHINDRA) left out of the all-makes group
        self.include = None                # makes the payout is for
        self.makes_override = None         # a make group of the portal named by the phrase
        self.ncb = None                    # 'YES' / 'NO' (package rows)
        self.tnc = []                      # T&C texts of the add_tnc column
        self.classes = None                # 'tanker' / 'nontanker'
        self.fuels = None
        self.part_include = []             # master RTO groups the payout is for (union)
        self.part_exclude = []             # master RTO groups taken out
        self.code_include = None           # RTO codes the payout is for
        self.code_exclude = set()          # RTO codes taken out
        self.skip = set()                  # sub-products not allowed ('saod')
        self.flags = []                    # texts nothing could read
        self.old = False
        self.zd = "NA"                     # with / without zero (nil) depreciation
        self.make_key = None               # a make group named by the phrase (MAKE_TABLE)
        self.make_text = None
        self.hazard = False                # the row carries the hazardous-category note
        self.cpa = "NA"                    # 'With CPA policy'
        self.sc = None                     # seating limit named in the remarks ('SC upto (3+1)')
        self.new_or_ncb = False            # 'New & With NCB cases only': new vehicles of any make, and used vehicles with NCB
        self.class_only = None             # vehicle classes the payout is for ('Truck', 'Goods Carrying Tractor')
        self.tnc_text = None               # a T&C text that replaces the kind's own
        self.taxi = None                   # 'ex_kp' (other than kaali peeli) / 'kp' (only kaali peeli taxi)
        self.misc = None                   # MISC-D 'others' wording
        self.bolero_ex = False             # 'Except (New Mahindra &) Bolero Model': the Mahindra row leaves the Bolero models out
        self.zd_pay = None                 # 'for NIL dep cases payout is 40%': the payin of the zero-dep rows (the cell's payout is for the others)
        self.cc_excl = None                # 'EXCLUDING 1001 CC TO 1500 CC': the cc range left out (lo, hi)
        self.mm_gt = None                  # 'M & M (All CC) & Others makes - Greater than 1500 CC (EXCEPT MARUTI)': the cc limit
        self.no_fuels = set()              # fuels the row declines ('OTHER THAN DIESEL')


STOP_WORDS = set("years year and only cases case make makes manf manuf manufacture manufactures the all for of in is are with a rto rtos code codes upto to by be will "
                 "payout po only not allowed under private cars car also".split())


def _lead(m):
    return m.group(0)


def _r(pattern):
    return re.compile(pattern, re.I)


def _codes_after(prefix, tail=r""):
    """regex: <prefix> followed by a list of RTO codes ('JK-01,04,06', 'UK 08/UK 07', 'WB-02 & 06', 'RJ04, RJ06')"""
    # a code is one or two digits and nothing else: '1001 CC' (the cc range of 'EXCLUDING 1001 CC TO 1500 CC') used to be read as RTO code 10, and '10 years' as code 10
    item = r"(?:[A-Za-z]{2}\s*-?\s*\d{1,2}(?!\d)|(?<![\d.])\d{1,2}(?!\d|\.\d))"
    return _r(prefix + r"[\s:(\-]*(?P<codes>" + item + r"(?:\s*(?:,|/|&|\band\b)\s*" + item + r")*)(?!\s*(?:cc\b|years?\b|yrs?\b|lacs?\b|%))" + tail + r"\s*\)?")


def _rule_list():
    R = []

    def add(pattern, fn):
        R.append((pattern if hasattr(pattern, "search") else _r(pattern), fn))

    def flag(msg):
        def f(s, m, kind, row):
            s.flags.append(msg)
        return f

    # -- hazardous category (cannot be seen in the MIS)
    add(r"for\s+hazardous\s+category\s+po\s+will\s+be\s+(\d+(?:\.\d+)?)\s*%\s+less",
        lambda s, m, k, row: (s.flags.append("For Hazardous category PO will be 5% less - not applied (the hazardous category is not in the MIS)") if HAZARDOUS_MODE == "flag" else None,
                              s.tnc.append(f"Hazardous category PO {float(m.group(1)):g}% less") if HAZARDOUS_MODE == "tnc" else None,
                              setattr(s, "hazard", True)))
    add(r"new\s*&\s*with\s+ncb\s+cases\s+only", lambda s, m, k, row: setattr(s, "new_or_ncb", True))
    # 'NCB Cases and New vehicles excluding New Mahindra' (Gujarat): NCB yes, an all-makes row and a Mahindra row for old vehicles - how the October and November uploads wrote it
    add(r"ncb\s+cases?\s+and\s+new\s+vehicles?\s+(?:excluding|except)\s+new\s+mahindra", lambda s, m, k, row: (setattr(s, "ncb", "YES"), setattr(s, "mahindra_split", True)))
    # -- Mahindra / Tata / Ashok Leyland
    add(r"other\s+than\s+tata\s*&\s*ashok\s+leyland(?:\s+make)?", lambda s, m, k, row: s.exclude.update({"TATA", "ASHOK"}))
    add(r"other\s+than\s+tata\s*&\s*new\s+mahindra", lambda s, m, k, row: (s.exclude.add("TATA"), setattr(s, "mahindra_split", True)))
    add(r"other\s+than\s+tata\b", lambda s, m, k, row: s.exclude.add("TATA"))
    add(r"except\s+new\s+mahindra\s*&\s*ashok\s+leyland", lambda s, m, k, row: (s.exclude.add("ASHOK"), setattr(s, "mahindra_split", True)))
    # Bolero: the portal has a group of the Bolero models and one of Mahindra without them.  'Bolero Model only' is the first (the November 2026 upload of the user: GCV_4W_BOLERO);
    # 'Except (New Mahindra &) Bolero Model' leaves them out of the Mahindra row (Mahindra_ex_Bolero); the October upload ignored the Bolero wording, the November one did not
    add(r"bolero\s+models?\s+only", lambda s, m, k, row: setattr(s, "makes_override", MAKES_BOLERO))
    add(r"except\s+new\s+mahindra\s*&\s*bolero\s+models?\s*\(dl\s+rto\s+only\)", lambda s, m, k, row: (setattr(s, "mahindra_split", True), setattr(s, "bolero_ex", True), s.part_include.append("DL")))
    add(r"except\s+(?:new\s+mahindra\s*&\s*bolero\s+models?|bolero\s+models?\s*&\s*new\s+mahindra)", lambda s, m, k, row: (setattr(s, "mahindra_split", True), setattr(s, "bolero_ex", True)))
    add(r"except\s+ashok\s+leyland\s*&\s*m\s*&\s*m\s+manufactures", lambda s, m, k, row: s.exclude.update({"ASHOK", "MAHINDRA"}))
    add(r"except\s+ashok\s+leyland", lambda s, m, k, row: s.exclude.add("ASHOK"))
    add(r"except\s+tata\b", lambda s, m, k, row: s.exclude.add("TATA"))
    add(r"except\s+m\s*&\s*m\b", lambda s, m, k, row: s.exclude.add("MAHINDRA"))
    add(r"excluded\s+ashok\s+leyland", lambda s, m, k, row: s.exclude.add("ASHOK"))
    add(r"(?:except|excluding)\s+new\s+mahindra|except\s+new\b|all\s+cases\s*,\s*except\s+new\s+mahindra", lambda s, m, k, row: setattr(s, "mahindra_split", True))
    add(r"tata\s*&\s*ashok\s+leyland\s+make\s+only", lambda s, m, k, row: setattr(s, "include", ["TATA", "ASHOK"]))
    add(r"tata\s*&\s*sml\s+isuzu(?=\s*\(cng)", lambda s, m, k, row: setattr(s, "include", ["SML ISUZU", "TATA"]))
    add(r"only\s+tata\s+make|\(\s*tata\s+make\s+only\s*\)", lambda s, m, k, row: setattr(s, "include", ["TATA"]))
    add(r"\(\s*ashok\s+leyland\s*\)", lambda s, m, k, row: setattr(s, "include", ["ASHOK"]))
    add(r"bajaj\s*(?:manufacturer|make)\s+only|bajaj\s+and\s+tvs\s+make\s+only", lambda s, m, k, row: setattr(s, "include", ["BAJAJ", "TVS"] if "tvs" in m.group(0).lower() else ["BAJAJ"]))
    add(r"other\s+than\s+bajaj\s+manufacturer", lambda s, m, k, row: s.exclude.add("BAJAJ"))
    # -- NCB
    add(r"ncb\s*=\s*[<>]\s*=?\s*\d+\s*%", lambda s, m, k, row: (setattr(s, "ncb", "YES"), s.tnc.append(
        re.sub(r"\s+", " ", m.group(0)).upper() if k.startswith("pc") else re.sub(r"ncb\s*=\s*([<>])\s*=?\s*(\d+\s*%)", r"\1=\2", m.group(0), flags=re.I))))
    # 'NCB Cases 20% and Above' = the 'NCB =>20%' of the car rows: NCB yes and the condition as T&C (the user's November 2026 upload: 'NCB >=20%'; October wrote '>=20%')
    add(r"ncb\s+cases?\s+(\d+(?:\.\d+)?)\s*%\s+and\s+(above|more|below|less)",
        lambda s, m, k, row: (setattr(s, "ncb", "YES"), s.tnc.append(f"NCB {'>=' if m.group(2).lower() in ('above', 'more') else '<='}{float(m.group(1)):g}%")))
    add(r"(?:with)?out\s+ncb|non[\s-]*ncb", lambda s, m, k, row: setattr(s, "ncb", "NO"))
    add(r"(?:with\s+)?ncb\s+cases?(?:\s+only)?|with\s+ncb(?:\s+only)?|only\s+ncb\s+cases?|ncb\s+case(?:s)?\b", lambda s, m, k, row: setattr(s, "ncb", "YES"))
    # -- SA-OD, IDV, add-ons
    add(r"\(?\s*sa\s*-?\s*od\s+(?:is\s+)?not\s+allowed(?:\s+under\s+private\s+cars)?\.?\s*\)?", lambda s, m, k, row: s.skip.add("saod"))      # 'SA- OD not allowed' (a space after the hyphen) too
    add(r"\(?\s*except\s+sa\s*-?\s*od\s*\)?", lambda s, m, k, row: s.skip.add("saod"))
    add(r"idv\s+upto\s+10\s+lacs(?:\s+only)?\.?", lambda s, m, k, row: s.tnc.append("IDV UPTO 10 LACS"))
    add(r"without\s+smp\s+add[\s\-]?on(?:\s+compulsory)?", lambda s, m, k, row: s.tnc.append("Without SMP Addon Compulsory"))
    add(r"smp\s+add[\s\-]?on\s+compulsory", lambda s, m, k, row: s.tnc.append("SMP Addon Compulsory"))
    add(r"body\s+type\s+buker\s+truck\s+only", lambda s, m, k, row: (s.tnc.append("Buker Truck"), setattr(s, "class_only", ["Truck"])))
    add(r"gccv\s+lcv\s+upto\s+2800\s+gvw\s*-\s*tractor\s+only", lambda s, m, k, row: setattr(s, "class_only", ["Goods Carrying Tractor"]))
    add(r"3\s+add\s+on\s+cover\s+compulsory", lambda s, m, k, row: s.tnc.append("3 Add on cover compulsory"))
    add(r"with\s+cpa\s+policy", lambda s, m, k, row: setattr(s, "cpa", "YES"))
    add(r"sc\s+upto\s*\(\s*(\d+)\s*\+\s*(\d+)\s*\)", lambda s, m, k, row: setattr(s, "sc", (0, round(int(m.group(1)) + int(m.group(2)) + 0.01, 2))))
    # -- fuel
    add(r"\(?\s*cng\s+only\s*\)?", lambda s, m, k, row: setattr(s, "fuels", ["CNG"]))
    add(r"\(?\s*diesel\s+only\s*\)?", lambda s, m, k, row: setattr(s, "fuels", ["Diesel"]))
    add(r"except\s+cng\b", lambda s, m, k, row: setattr(s, "fuels", ["Petrol", "Diesel", "LPG", "Electric"]))
    add(r"electric\s+vehicles?\s+only", lambda s, m, k, row: setattr(s, "fuels", ["Electric"]))
    # 'GCCV 3W EXCEPT E-CART OTHER THAN DIESEL' (MP, RJ): no Diesel rows - the October upload had none for these two states either (the product words in front are the row's own label)
    add(r"(?:gccv\s+3w\s+except\s+e-?cart\s+)?(?:other\s+than|except|excluding)\s+diesel\b", lambda s, m, k, row: s.no_fuels.add("Diesel"))
    # -- tankers
    add(r"(?:excluding|other\s+than)\s+tankers?|tankers?\s+excluded", lambda s, m, k, row: setattr(s, "classes", "nontanker"))
    add(r"(?:all\s+)?tankers?(?:\s*\(new\s*&\s*claim\s+free\s+tankers\))?", lambda s, m, k, row: setattr(s, "classes", "tanker"))
    # -- Private Car make groups
    mk = lambda key: (lambda s, m, k, row: (setattr(s, "make_key", key), setattr(s, "make_text", re.sub(r"\s+", " ", m.group(0)).strip())))
    first_codes = lambda m, row: parse_code_list(m.group("codes"), _state_letters(row["state"]))
    # taxis: models the portal has groups for (the user's November 2026 upload: Dzire, Ambasador, Mahindra left out)
    add(r"(?:maruti\s+suzuki\s*-?\s*)?swift\s+dzire\s+models?\s+(?:is\s+)?(?:declined|excluded)(?:\s+for\s+(?P<codes>[A-Za-z]{2}\s*-?\s*\d{1,2}))?",
        lambda s, m, k, row: (mk("dzire_ex")(s, m, k, row), s.code_exclude.update(first_codes(m, row)) if m.group("codes") else None))
    dzire_only = lambda s, m, k, row: (mk("dzire_only")(s, m, k, row), setattr(s, "code_include", (s.code_include or set()) | first_codes(m, row)))
    add(r"for\s+(?P<codes>[A-Za-z]{2}\s*-?\s*\d{1,2})\s+and\s+for\s+maruti\s+suzuki\s*-?\s*swift\s+dzire", dzire_only)               # November: 'For RJ-14 and for Maruti Suzuki-Swift Dzire'
    add(r"for\s+maruti\s+suzuki\s*-?\s*swift\s+dzire\s+of\s+(?P<codes>[A-Za-z]{2}\s*-?\s*\d{1,2})", dzire_only)                        # October: 'For Maruti Suzuki-Swift Dzire of RJ-14'
    add(r"(?:6\s*\+\s*1\s+and\s+)?including\s+kaali\s+peeli\s+taxi\s+ambass?ador\s+models?\s+only", mk("ambasador"))
    add(r"excluding\s+m\s*&\s*m(?:\s+make)?\b(?!\s+bolero)", lambda s, m, k, row: s.exclude.add("MAHINDRA") if k == "gcv4w" else mk("mm_ex")(s, m, k, row))
    # Private Car: 'M & M (All CC) & Others makes - Greater than 1500 CC (EXCEPT MARUTI make)' = Mahindra at any cc + every other make but Maruti above the limit; the row 'OTHER THAN M &M'
    # next to it then stops at the limit (the user's November 2026 upload for Bihar)
    add(r"m\s*&\s*m\s*\(\s*all\s+cc\s*\)\s*&\s*others?\s+makes?\s*-?\s*greater\s+than\s+(\d+)\s*cc\s*\(\s*except\s+maruti\s+make\s*\)\.?", lambda s, m, k, row: setattr(s, "mm_gt", int(m.group(1))))
    # a cc range that is left out ('EXCLUDING 1001 CC TO 1500 CC'): the cc band is written in two pieces, below and above it
    add(r"excluding\s+(\d{3,5})\s*cc\s+to\s+(\d{3,5})\s*cc\b\.?", lambda s, m, k, row: setattr(s, "cc_excl", (int(m.group(1)), int(m.group(2)))))
    add(r"only\s+honda\s*&\s*hyundai\s*&\s*kia\s*&\s*citroen\s+manufacture\s+only", mk("hhk_citroen"))
    add(r"only\s+honda\s*&\s*hyundai\s*&\s*kia\s+manufacture\s+only", mk("hhk"))
    add(r"citroen\s+manufacture\s+only", mk("citroen"))
    add(r"hyundai\s*&\s*maruti\s+only\s*\(\s*alto\s+declined\s*\)", mk("hyundai_maruti_ex_alto"))
    add(r"(?:upto|above)\s+1000\s+cc\s*-\s*hyundai\s*&\s*maruti\s*\(\s*except\s+alto\s*\)\.?", mk("hyundai_maruti_ex_alto"))      # the cc split is not written (as in the earlier uploads)
    add(r"hyundai\s*,\s*honda\s*,\s*m\s*&\s*m\s*,\s*tata\s*&\s*toyota\s+only", mk("hhtmt"))
    add(r"other\s+than\s+maruti\s+suzuki\s*&\s*m\s*&\s*m", mk("ex_maruti_mm"))
    add(r"except\s+maruti\s+alto\s*/\s*swift", mk("ex_alto_swift"))
    add(r"maruti\s+suzuki\s*\(\s*excluding\s+xl-?6\s*&\s*swift\s*\)", mk("maruti_ex_swift_xl6"))
    add(r"except\s+maruti\s*/\s*hyundai", mk("ex_hyundai_maruti"))
    add(r"alto\s+decline[d]?", mk("alto_declined"))
    add(r"(?:eecco|ecco|eeco)\s+(?:is\s+)?(?:declined|delcined|delined)|with\s+ncb\s*/\s*eeco\s+is\s+declined", mk("eeco_declined"))
    add(r"excluding\s+renault\s+manuf(?:acture|\.)?", mk("renault_ex"))
    add(r"other\s+than\s+hyundai\s*&\s*maruti\.?", mk("ex_hyundai_maruti"))
    add(r"(?:except|excluding)\s+maruti(?:\s+suzuki)?(?!\s*/)", mk("ex_maruti"))
    add(r"other\s+than\s+m\s*&\s*m\b", mk("ex_mm"))
    add(r"m\s*&\s*m\s+(?:manf|make)\s+only", mk("mm_only"))
    add(r"maruti\s+suzuki(?:\s+manf\s+only)?(?=\s*(?:$|\(|[.-]\s*$))", mk("maruti_only"))
    add(r"only\s+eeco\s*\(\s*sa\s*-?\s*od\s+and\s+stp\s+not\s+allowed\s*\)", lambda s, m, k, row: (setattr(s, "make_key", "only_eeco"), s.skip.update({"saod", "stp"})))
    add(r"excluding\s+m\s*&\s*m\s+bolero", mk("bolero_ex"))
    add(r"allowed\s+manufactures\s*-\s*tata\s+magic[^.]*\.", mk("allowed_list"))
    # -- taxis
    add(r"other\s+than\s+maruti\s+suzuki\s*,\s*hyundai\s+and\s+m\s*&\s*m\s+bolero\s+make\s+only\.?", mk("ex_mshb"))
    add(r"maruti\s+suzuki\s*,\s*hyundai\s+and\s+m\s*&\s*m\s+bolero\s+make\s+only\.?", mk("mshb"))
    add(r"other\s+than\s+kaali\s+peeli\s+taxi(?:\s+and\s+mumbai\s+rto\s+codes)?\.?", lambda s, m, k, row: setattr(s, "taxi", "ex_kp"))
    add(r"only\s+kaali\s+peeli\s+taxi\s+and\s+blue\s+cabs(?:\s+and\s+mumbai\s+rto\s+codes)?", lambda s, m, k, row: setattr(s, "taxi", "kp"))
    add(r"all\s+\(except\s*-\s*commander[^)]*(?:\)|$)", lambda s, m, k, row: None)
    # -- MISC-D
    add(r"jcb\s*&\s*excavator\s*\(\s*all\s+make\s*\)\s+and\s+except\s+cranes?,?\s*ambulance,?\s*tractor\.?", lambda s, m, k, row: setattr(s, "tnc_text", "JCB & Excavator /-"))
    add(r"jcb\s+manufacture\s+only\s*-\s*excluding\s+cranes?,?\s*tractor\s+and\s+ambulance|\bjcb\s+only\b", lambda s, m, k, row: setattr(s, "tnc_text", "JCB /-"))
    add(r"back\s*hoe\s+loader\s*only\s*-\s*excluding\s+cranes?,?\s*tractor\s+and\s+ambulance", lambda s, m, k, row: setattr(s, "tnc_text", "Backhoe loader /-"))
    add(r"excluding\s+crane\s+and\s+ambulance", lambda s, m, k, row: setattr(s, "tnc_text", "EX:Crane & Ambulance"))
    # crane / tractor / ambulance in any order ('Upto 10 years and except cranes, ambulance, tractor.' left ', tractor.' over and was flagged)
    veh = r"(?:cranes?|tractors?|ambulances?)"
    add(r"(?:\(age\s*>0-10\)\s*all\s+except|upto\s+10\s+years\s+and\s+except|excluding)\s+" + veh + r"(?:\s*[,/]\s*(?:and\s+)?" + veh + r"|\s+and\s+" + veh + r"){1,2}"
        r"(?:\s+and\s+other\s+than\s+combined\s+harvester(?:\s+and\s+harvester)?)?\.?",
        lambda s, m, k, row: (setattr(s, "misc", "ex_other" if "other than combined" in m.group(0).lower() else "ex")
                              if all(w in m.group(0).lower() for w in ("crane", "tractor", "ambulance")) else s.flags.append(m.group(0))))      # only the three together are the known exclusion
    add(r"for\s+combined\s+harvester\s+and\s+harvester\s+only", lambda s, m, k, row: setattr(s, "misc", "harvester"))
    add(r"agriculture\s+tractors?\s+only\s+without\s+trolly/trailer\.?", lambda s, m, k, row: setattr(s, "tnc_text", "Agriculture tractors only without trolly,trailer"))
    add(r"tractor\s+is\s+only\s+new(?:\s+and\s+without\s+trailer)?\.?", lambda s, m, k, row: None)
    add(r"^\s*old\s*$", lambda s, m, k, row: setattr(s, "old", True))
    # -- areas named in the remarks that the STATE column already says
    add(r"\b(?:ga|mumbai|rom)\s+rto(?:'?s)?(?:\s+codes?)?(?:\s+only)?\b|all\s+rom\s+rto'?s", lambda s, m, k, row: None)
    add(r"whole\s+ka\s+rto\s+codes", lambda s, m, k, row: None)
    # -- partitions: Bangalore, Rajasthan zones
    add(r"other\s+than\s+bangalore\s+rto\s+codes?", lambda s, m, k, row: s.part_exclude.append(BANGALORE_GROUP))
    add(r"bangalore\s+rto\s+codes?", lambda s, m, k, row: s.part_include.append(BANGALORE_GROUP))
    add(r"zone\s*([123])\s*(?:&|and)\s*(?:zone\s*)?([123])", lambda s, m, k, row: s.part_include.extend(RJ_ZONE_GROUPS[int(g)] for g in m.groups()))
    add(r"\bzone\s*([123])\b", lambda s, m, k, row: s.part_include.append(RJ_ZONE_GROUPS[int(m.group(1))]))
    letters = lambda row: _state_letters(row["state"])

    # -- Delhi / Tamil Nadu metro partitions
    add(r"\(\s*dl\s*(?:rto\s+only)?\s*\)", lambda s, m, k, row: s.part_include.append("DL"))
    add(r"non[\s-]*metro\s+rto(?:'?s|\s+codes?)(?:\s+only)?", lambda s, m, k, row: s.part_include.append(TN_NON_METRO_GROUP) if "TN" in letters(row) else s.flags.append(m.group(0)))
    add(r"\bmetro\s+rto(?:'?s|\s+codes?)(?:\s+only)?", lambda s, m, k, row: s.part_include.append(TN_METRO_GROUP) if "TN" in letters(row) else s.flags.append(m.group(0)))
    add(r"chennai\s+rto\s+codes?", lambda s, m, k, row: s.part_include.append(CHENNAI_GROUP))
    add(r"tn\s*&\s*py\s+rto\s+codes?", lambda s, m, k, row: None)
    # -- zero / nil depreciation (the user's rule of 2 Dec 2026, every insurer: ZD, Zero Dep, Zero Depth, Nil Dep, Nil Depth are one thing; read_remarks writes each as 'nil dep' first)
    add(ZD_BOTH_RX, lambda s, m, k, row: setattr(s, "zd", "BOTH"))                                                      # 'with and without ZD': one row with zero dep and one without
    # 'for NIL dep cases payout is 40%': the payout of the cell is for the cases without nil dep, the zero-dep rows get the 40
    add(r"for\s+nil\s*dep(?:\s+cases)?\s+(?:payout|po)\s+(?:is|will\s+be)\s+(\d+(?:\.\d+)?)\s*%?", lambda s, m, k, row: (setattr(s, "zd_pay", float(m.group(1))), setattr(s, "zd", "NO")))
    add(r"(?:without|except(?:ing)?|excluding|non)[\s\-]*nil\s*dep(?:\s+cases)?", lambda s, m, k, row: setattr(s, "zd", "NO"))      # 'Except NIL dep cases' is WITHOUT nil dep (it used to be read as with)
    add(r"(?:with\s+)?nil\s*dep(?:\s+cases)?", lambda s, m, k, row: setattr(s, "zd", "YES"))
    # 'UPTO 15 YEARS (DL)' says the age of the AGE column again: nothing to apply; a limit that differs from the AGE column is flagged, not dropped
    def age_again(s, m, k, row):
        a = parse_age(row["age"])
        if round(int(m.group(1)) + 0.01, 2) not in {x[1] for x in (a["pkg"], a["stp"]) if x}:
            s.flags.append(m.group(0))
    add(r"upto\s+(\d{1,2})\s+years?\b", age_again)
    # -- explicit RTO codes
    def codes_of(m, row):
        return parse_code_list(m.group("codes"), letters(row))
    add(_r(r"(?P<codes>[A-Za-z]{2}\s*-?\s*\d{1,2}(?:\s*,\s*(?:[A-Za-z]{2}\s*-?\s*)?\d{1,2})*)\s+(?:is\s+)?(?:excluded|declined)(?:\s*\(part of [^)]*\))?"),
        lambda s, m, k, row: s.code_exclude.update(codes_of(m, row)))
    add(r"\(\s*declined\s+rto(?:\s+code)?\s+is\s+[A-Za-z]{2}-?\d{1,2}\s*(?:only)?\s*\)", lambda s, m, k, row: None)
    # 'excluded / declined for RJ-14' takes the RTO OUT (it used to be read as 'for RJ-14', i.e. as the only RTO); 'EXL RTO codes 03, 06', 'excluding RTO (WB-04, ...)' too
    add(_codes_after(r"(?:excluded|declined|decline)\s+for\s*(?:rtos?(?:\s+codes?)?)?"), lambda s, m, k, row: s.code_exclude.update(codes_of(m, row)))
    add(_codes_after(r"(?:other\s+than|excluding|excl?|exl)\s+rtos?(?:\s+codes?)?\s*[-:]?"), lambda s, m, k, row: s.code_exclude.update(codes_of(m, row)))
    add(_codes_after(r"other\s+than"), lambda s, m, k, row: s.code_exclude.update(codes_of(m, row)))                  # 'other than JK- 01, 03, 04 ... 22 RTO'S'
    add(_codes_after(r"(?:except|allow\s+except|excluding)\s+(?:rto\s+codes?\s*(?:rtos:)?)?"), lambda s, m, k, row: s.code_exclude.update(codes_of(m, row)))
    add(_codes_after(r"(?:allowed\s+for|for(?:\s+for)?)\s+(?:rtos?(?:\s+codes?)?\s*[-:]?)?\s*\(?\s*(?=[A-Za-z]{2}\s*-?\s*\d)"), lambda s, m, k, row: s.__setattr__(
        "code_include", (s.code_include or set()) | codes_of(m, row)))
    add(_r(r"^\W*\(?\s*(?P<codes>[A-Za-z]{2}\s*-?\s*\d{1,2}(?:\s*[,/&]\s*(?:[A-Za-z]{2}\s*-?\s*)?\d{1,2})*)\s*\)?\s*(?=[,;(]|$)"),
        lambda s, m, k, row: s.__setattr__("code_include", (s.code_include or set()) | codes_of(m, row)))
    return R


RULES = _rule_list()

# the sheets name each state by its letters; the STATE column of the grid by words
def _state_letters(state):
    area = area_of(state)
    if area == ALL_INDIA:
        return ()
    out = []
    for kind, v in area:
        if kind == "codes":
            out.extend(v)
    return tuple(out)


def area_of(state):
    k = label_key(state)
    if k in ("panindia", "allindia"):
        return ALL_INDIA
    for name, pieces in STATE_AREAS.items():
        if label_key(name) == k:
            return pieces
    return None


def is_change_note(text):
    """A note that only says what changed since the last grid ('Disc by 5% & PO by 2% increased', 'PO redcued by 1%', 'Dic by 5% & PO increased by 7.5%', 'Age criteria improved', "UW's guideline
    changed", 'New Addition'): every word is one of CHANGE_WORDS / CHANGE_VERBS and one of them is a verb.  A state, an RTO, a make or a product word makes it a rule, not a change note.  The
    user cleared all of these without touching a row in the November 2026 upload (and each month the typo is different: 'redcued', 'Dic', 'Addtion')."""
    words = re.findall(r"[a-z]+", re.sub(r"['’`]s\b", "s", str(text).lower()))
    return bool(words) and all(w in CHANGE_WORDS or w in CHANGE_VERBS for w in words) and any(w in CHANGE_VERBS for w in words)


def is_standing(text):
    k = note_key(text)
    return any(note_key(s) in k for s in STANDING_NOTES) or bool(CHANGE_NOTE.match(text)) or is_change_note(text)


def read_remarks(kind, row):
    """Spec of one grid row from its UW REMARKS and REMARKS 1 cells."""
    spec = Spec()
    for original in (row["uw"], row["rem1"]):
        if not original:
            continue
        t = zd_plain(original)                                       # every spelling of zero dep as 'nil dep' (the text flagged below stays as written)
        for rx, fn in RULES:
            guard = 0
            while guard < 20:
                m = rx.search(t)
                if not m:
                    break
                fn(spec, m, kind, row)
                t = t[:m.start()] + " " + t[m.end():]
                guard += 1
        words = [w for w in re.findall(r"[A-Za-z]{3,}", t.lower()) if w not in STOP_WORDS]
        numbers = re.findall(r"\d+(?:\.\d+)?", t)            # a number no rule used up ('for NIL dep cases payout is 40%', '1001 CC TO 1500 CC') is a rule nobody read: flagged, never dropped
        if (words or numbers) and not is_standing(original):
            spec.flags.append(original)
    return spec


# ---- make groups of goods vehicles
def gcv_group(excluded):
    """new_vehicle_makes of 'every GCV make except these (TATA / ASHOK / MAHINDRA)': the portal's group, or a group plus the makes it must give back."""
    excluded = frozenset(excluded)
    if excluded in GCV_EXCLUSIONS:
        return GCV_EXCLUSIONS[excluded], []
    bigger = [e for e in GCV_EXCLUSIONS if excluded <= e]
    if not bigger:
        return None, [f"no make group excludes exactly {sorted(excluded)}"]
    e = min(bigger, key=len)
    back = sorted(e - excluded)
    return ",".join([GCV_EXCLUSIONS[e]] + [MAKE_TOKENS.get(b, b) for b in back]), []


def gcv_variants(spec, floor_lo=0, carve=False):
    """[(new_vehicle_makes, add_tnc prefix, minimum vehicle age)] of a goods-vehicle row.  The Mahindra row (old vehicles of a row that says 'Except New Mahindra') leaves the Bolero models out
    when the row says so itself ('Except Bolero Model & New Mahindra') or when another row of the state prices the Bolero models on their own (`carve`)."""
    out, problems = [], []
    if spec.makes_override:
        return [(spec.makes_override, "", 0)], problems
    mahindra = MAKES_MAHINDRA_EX_BOLERO if (spec.bolero_ex or carve) else MAKE_TOKENS["MAHINDRA"]
    if spec.include is not None:
        names = ",".join(MAKE_TOKENS.get(x, x) for x in spec.include)
        out.append((names, "", 0))
        if spec.mahindra_split and "MAHINDRA" in spec.include:
            out.append((mahindra, "Old", 1))
        return out, problems
    excl = set(spec.exclude) | ({"MAHINDRA"} if spec.mahindra_split else set())
    name, probs = gcv_group(excl)
    problems += probs
    out.append((name or GCV_BASE, "", 0))
    if spec.mahindra_split and "MAHINDRA" not in spec.exclude:
        out.append((mahindra, "Old", 1))
    return out, problems


# ---- one grid row -> upload rows
SUBS = {"pkg": ("1+1", "Renew"), "stp": ("STP", "Renew"), "saod": ("SAOD", "Renew"), "b13": ("1+3", "New")}


def rate_for(po, sub, kind):
    """(pi_type, od, tp, net) of a payout cell for a sub-product; None when the cell gives none."""
    typ, a, b = po
    pc = kind in ("pc_petrol", "pc_diesel")
    if sub == "stp":
        if typ == "irda":
            return None
        return "On TP", 0.0, (b if typ == "odtp" else a), 0.0
    if sub in ("saod", "b13"):
        return "On OD", a, 0.0, 0.0
    if typ == "odtp":
        return "On OD and TP", a, b, 0.0
    if typ in ("od", "irda") or (pc and typ in ("plain", "net")):
        return "On OD", a, 0.0, 0.0
    return "On Net", 0.0, 0.0, a


def make_row(g, sub, fuel, product, mmc, makes, rto, age, cc, sc, rate, tariff_hi, ncb, tnc, dates, flags, need):
    pi_type, od, tp, net = rate
    pi_od, pi_tp, pi_net = round_half_up(od), round_half_up(tp), round_half_up(net)
    cut = lambda x: round_half_up(max(x - PO_CUT, 0.0)) if x > 0 else 0.0
    policy_sub, policy = SUBS[sub]
    return dict(
        id=ROW_ID, insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=product, sub_product=policy_sub, policy_type=policy,
        fuel_type=fuel, make_model_class=mmc, new_vehicle_makes=makes, new_rto_list=rto_cell(rto), vehicle_age_min=age[0], vehicle_age_max=age[1],
        cc_min=cc[0], cc_max=cc[1], sc_min=sc[0], sc_max=sc[1], pi_od_rate=pi_od, pi_tp_rate=pi_tp, pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0,
        pi_net_rate=pi_net, pi_flat_amount=0, pi_vli=0, pi_type=pi_type, tariff_min=0, tariff_max=tariff_hi, is_ncb=ncb, is_cpa="NA", is_zd="NA",
        from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc=tnc, remarks="", po_type=pi_type,
        po_od_rate=cut(pi_od), po_tp_rate=cut(pi_tp), po_net_rate=cut(pi_net), po_flat_amount=0,
        _flags=tuple(flags), _need=need, _r=g["r"], _sub=sub,
    )


def tariff_hi(g, sub, warn):
    if sub == "stp":
        return TARIFF_STP[1]
    d = g["dis"]
    x = num(d)
    if x is None:
        if _text(d):
            warn(f"row {g['r']}: DIS % '{_text(d)}' is not a number - the row is written with no discount limit (tariff 0-100.01)")
        return TARIFF_STP[1]
    return TARIFF_STP[1] if x >= 99 else round(x + 0.01, 2)


def _old_tnc(tnc, keep):
    """'Old' / 'Old,SMP Addon Compulsory' lose their 'Old' when the age band already starts above new vehicles"""
    if keep or not tnc.startswith("Old"):
        return tnc
    return tnc[4:] if tnc.startswith("Old,") else ("" if tnc == "Old" else tnc)


def join_tnc(*parts):
    return ",".join(p for p in parts if p)


def hazard_variants(vs):
    """'For Hazardous category PO will be 5% less': the Tanker rows lose HAZARDOUS_CUT points of payin; in mode "tanker" a row for all classes becomes a Tanker row and the five other classes."""
    out = []
    for v in vs:
        if v["product"] != "GCV 4W" or v["mmc"] not in ("NA", "Tanker"):
            out.append(v)
        elif v["mmc"] == "Tanker":
            out.append(dict(v, cut=HAZARDOUS_CUT))
        elif HAZARDOUS_MODE != "tanker":
            out.append(v)
        else:
            out.append(dict(v, mmc="Tanker", cut=HAZARDOUS_CUT))
            out.extend(dict(v, mmc=c) for c in GCV_CLASSES_OTHER)
    return out


def cut_rate(rate, pts):
    """the payin of a (pi_type, od, tp, net) rate lowered by pts points on its main part (never below 0)"""
    typ, od, tp, net = rate
    if typ == "On Net":
        net = max(net - pts, 0.0)
    elif typ == "On TP":
        tp = max(tp - pts, 0.0)
    else:
        od = max(od - pts, 0.0)
    return typ, od, tp, net


def convert_row(g, ctx):
    """The upload rows of one grid row, or [] with a warning."""
    warn = ctx.warn
    kind, extra = classify(g["product"])
    if kind is None:
        ctx.skipped[f"product '{g['product']}'"] = ctx.skipped.get(f"product '{g['product']}'", 0) + 1
        return []
    work = g.get("rto", "")                                          # the person's working-list name: used as it is, instead of the lookup below
    area = area_of(g["state"])
    if area is None and not work:
        ctx.skipped[f"state '{g['state']}'"] = ctx.skipped.get(f"state '{g['state']}'", 0) + 1
        return []
    subs = policy_subs(g["ptype"])
    if subs is None:
        ctx.skipped[f"policy type '{g['ptype']}'"] = ctx.skipped.get(f"policy type '{g['ptype']}'", 0) + 1
        return []
    if kind in ("corp", "school"):
        return convert_bus(g, kind, subs, ctx)
    po = parse_po(g["po"])
    if po is None:
        ctx.skipped[f"payout '{_text(g['po'])}'"] = ctx.skipped.get(f"payout '{_text(g['po'])}'", 0) + 1
        return []
    age = parse_age(g["age"])
    spec = ctx.spec_for(g, kind)
    out = []
    labels = decline_labels(kind, extra)
    exempt = kind in EXEMPT_KINDS
    for sub in subs:
        if sub in spec.skip or sub in g.get("drop", ()):
            continue                                            # skipped by a rule, or replaced by an addendum row
        rate = rate_for(po, sub, kind)
        if rate is None:
            warn(f"row {g['r']}: an IRDA payout has no rate for {SUBS[sub][0]} - that part is not written")
            continue
        # 'for NIL dep cases payout is 40%': the cell's payout is for the cases without nil dep, the zero-dep rows get the 40 (on STP both meet on one key and the lowest wins)
        rates = [(spec.zd, rate)]
        if spec.zd_pay is not None:
            alt = with_main(rate, spec.zd_pay)
            if alt is None:
                spec.flags.append(f"payout for NIL dep cases {spec.zd_pay:g}% - the cell has two parts (OD and TP), not applied")
            else:
                rates = [("NO", rate), ("YES", alt)]
        a = age["stp"] if sub == "stp" else age["pkg"]
        variants = split_cc(kind_variants(g, kind, extra, spec, age, sub, ctx), spec.cc_excl)
        if spec.hazard and HAZARDOUS_MODE in ("tanker", "tanker_rows"):
            variants = hazard_variants(variants)
            if HAZARDOUS_MODE == "tanker_rows" and spec.classes is None:
                ctx.hazard_unsplit.add(g["r"])
        for v in variants:
            lo_floor = v.get("floor", 0)
            rng = v.get("age") or a
            if rng is None:
                rng = (0, AGE_OPEN_END) if sub == "b13" else (0, AGE_OPEN_END)
            old_ok = rng[0] == 0 and rng[1] >= 15                          # the 'Old' T&C only where the band starts at new vehicles
            rng = (max(rng[0], lo_floor), rng[1])
            if work:
                rto, missing = RtoScope(working_rto(work)), []
            else:
                rto, missing = ctx.rtos.resolve(area, ctx.declines, labels if not v.get("labels") else v["labels"], exempt,
                                                include=_include(spec, ctx), exclude=_exclude(spec, ctx), extra=frozenset(spec.code_exclude),
                                                include_names=tuple(spec.part_include), sheet=g["sheet"])
            need = tuple(f"No RTO group in the master for {m} - written for the whole area" for m in missing)
            for fuel in [f for f in v["fuels"] if f not in spec.no_fuels]:
                for zd, rt in rates:
                    row = make_row(g, sub, fuel, v["product"], v["mmc"], v["makes"], rto, rng, v["cc"], v["sc"], cut_rate(rt, v["cut"]) if v.get("cut") else rt, tariff_hi(g, sub, warn),
                                   (v.get("ncb") or spec.ncb or "NA") if sub in ("pkg", "saod") else "NA", _old_tnc(v["tnc"], old_ok), ctx.dates, spec.flags + v.get("flags", []) + g.get("flags", []), need)
                    row["is_cpa"] = spec.cpa if sub in ("pkg", "saod") else "NA"
                    row["is_zd"] = zd if sub != "stp" else "NA"      # STP has no OD cover: no NCB, no zero dep (the user, 27 Oct 2026) - the 'NCB cases' / 'Without NCB' pair of a P & L row then meets on one STP key and the lowest rate wins
                    out.append(row)
    return out


def with_main(rate, value):
    """the (pi_type, od, tp, net) rate with the payin of its main part replaced; None for 'On OD and TP', which has two parts"""
    typ, od, tp, net = rate
    if typ == "On Net":
        return typ, od, tp, value
    if typ == "On TP":
        return typ, od, value, net
    if typ == "On OD":
        return typ, value, tp, net
    return None


def split_cc(variants, excl):
    """'EXCLUDING 1001 CC TO 1500 CC': every variant's cc band becomes the piece below the range and the piece above it (0-1000.01 and 1500.01-99999); a band that does not reach the range stays as it is"""
    if not excl:
        return variants
    below, above = round(excl[0] - 1 + 0.01, 2), round(excl[1] + 0.01, 2)
    out = []
    for v in variants:
        lo, hi = v["cc"]
        if lo < below:
            out.append(dict(v, cc=(lo, min(hi, below))))
        if hi > above:
            out.append(dict(v, cc=(max(lo, above), hi)))
    return out


def _include(spec, ctx):
    inc = None
    if spec.part_include:
        inc = set()
        for n in spec.part_include:
            inc |= ctx.masters.codes(n)
    if spec.code_include:
        inc = set(spec.code_include) if inc is None else inc & set(spec.code_include)
    return inc


def _exclude(spec, ctx):
    exc = set()
    for n in spec.part_exclude:
        exc |= ctx.masters.codes(n)
    return exc or None


MAKE_TABLE = {            # (product kind or family, phrase key) -> make group of the portal
    ("pc", "hhk"): MAKES_PC_BUNDLE, ("pc", "hhk_citroen"): "HONDA,Hyundai,KIA,CITROEN", ("pc", "citroen"): "CITROEN",
    ("pc", "hyundai_maruti_ex_alto"): "Hyundai,Maruti_EX_ALTO", ("pc", "alto_declined"): "SHRIRAM_PC_EX_DECLINE_ALTO",
    ("pc", "eeco_declined"): "SHRIRAM_PC_EX_DECLINE_EECO", ("pc", "renault_ex"): "SHRIRAM_PC_EX_DECLINE_RENAULT",
    ("pc", "ex_hyundai_maruti"): "SHRIRAM_PC_EX_DECLINE_MARUTI_HYUNDAI", ("pc", "ex_maruti"): "SHRIRAM_PC_EX_DECLINE_MARUTI",
    ("pc", "mm_only"): "Mahindra", ("pc", "only_eeco"): "EECO", ("pc", "ex_alto_swift"): "SHRIRAM_PC_EX_DECLINE_ALTO_SWIFT",
    ("pc", "hhtmt"): "Hyundai,HONDA,TATA,Mahindra,Toyota", ("pc", "ex_maruti_mm"): "SHRIRAM_PC_EX_DECLINE_MAHINDRA_MARUTI",
    ("pc", "ex_mm"): "SHRIRAM_PC_EX_DECLINE_MAHINDRA", ("pc", "maruti_only"): "Maruti", ("pc", "maruti_ex_swift_xl6"): "MARUTI_EX_SWIFT_XL6",
    ("taxi", "mshb"): MAKES_TAXI_MSHB, ("taxi", "ex_mshb"): MAKES_TAXI_EX_MSHB,
    ("taxi06", "eeco_declined"): "SHRIRAM_PCV_4W_0-7_JUNE26_EX_EECO", ("taxi06", "bolero_ex"): "SHRIRAM_PCV_4W_0-7_JUNE26_EX_BOLERO",
    ("taxi710", "allowed_list"): "Magic_Maximo_Dost_Bolero_Ertiga_Innova_Supro_Carens_Marrazo_Invicto",
    # the groups the user chose by hand in the November 2026 upload (flagged rows of the first build)
    ("taxi06", "mm_ex"): "SHRIRAM_PCV_4W_0-7_EX_MAHINDRA_JUNE26", ("taxi06", "dzire_ex"): "SHRIRAM_PCV_4W_0-7_JUNE26_EX_DZIRE",
    ("taxi", "dzire_only"): "SWIFT_DZIRE", ("taxi", "ambasador"): "Ambasador",
    ("pc", "mm_ex"): "SHRIRAM_PC_EX_DECLINE_MAHINDRA",
}
MAKES_PC_EX_MARUTI_MAHINDRA = "SHRIRAM_PC_EX_DECLINE_MARUTI_MAHINDRA"       # 'Others makes (EXCEPT MARUTI make)' next to Mahindra's own row (the user's group; the master's older one holds 226 entries, this one every make but the two)


def table_makes(kind, spec, flags):
    """The make group a phrase of the remarks names for this product, or None (a phrase with no group is flagged)."""
    if not spec.make_key:
        return None
    fam = "pc" if kind.startswith("pc") else "taxi" if kind.startswith("taxi") else kind
    got = MAKE_TABLE.get((kind, spec.make_key)) or MAKE_TABLE.get((fam, spec.make_key))
    if not got:
        flags.append(f"{spec.make_text or spec.make_key} - no make group for it in this script, so it is not applied")
    return got


def kind_variants(g, kind, band, spec, age, sub, ctx):
    """The (makes, class, T&C, fuels, cc, sc ...) variants a grid row stands for."""
    flags = []
    tnc_extra = list(spec.tnc)
    if kind in ("pc_petrol", "pc_diesel"):
        fuels = ["Diesel"] if kind == "pc_diesel" else (FUELS_NON_DIESEL if ctx.write_ev else [f for f in FUELS_NON_DIESEL if f != "Electric"])
        if kind == "pc_diesel" and spec.fuels:
            fuels = spec.fuels
        car = dict(product="Private Car", mmc="Car", tnc=join_tnc(*tnc_extra), fuels=fuels, cc=(0, CC_OPEN_END), sc=(0, 999), age=(0, AGE_OPEN_END) if sub == "b13" else None, flags=flags)
        if spec.mm_gt:                                    # Mahindra at any cc, every other make but Maruti above the limit (the row 'OTHER THAN M &M' next to it stops at the limit)
            return [dict(car, makes=MAKE_TOKENS["MAHINDRA"]), dict(car, makes=MAKES_PC_EX_MARUTI_MAHINDRA, cc=(round(spec.mm_gt + 0.01, 2), CC_OPEN_END))]
        makes = table_makes(kind, spec, flags) or (MAKES_PC_BUNDLE if sub == "b13" else MAKES_PC)
        if spec.make_key == "ex_mm" and ctx.mm_limit(g, kind):
            car["cc"] = (0, round(ctx.mm_limit(g, kind) + 0.01, 2))
        makes = ctx.carve_pc(g, kind, sub, makes)         # a row of the state that prices EECO alone: this row leaves it out
        return [dict(car, makes=makes)]
    if kind in ("taxi06", "taxi710"):
        makes = table_makes(kind, spec, flags) or (MAKES_TAXI_06 if kind == "taxi06" else MAKES_TAXI_710)
        tnc_parts = []
        if spec.taxi == "ex_kp":
            tnc_parts.append("EX:KALLI PEELI")
        elif spec.taxi == "kp":
            tnc_parts.append("KALLI PEELI & Blue Cab")
        tnc_parts += tnc_extra
        tnc_parts.append(TAXI_TNC)
        fuels = spec.fuels or (FUELS_ALL5 if ctx.write_ev else FUELS_NO_EV)
        sc = (0, 7.01) if kind == "taxi06" else (7.01, 10.01)
        return [dict(product="PCV 4W", mmc="Taxi", makes=makes, tnc=", ".join(tnc_parts), fuels=fuels, cc=(0, CC_OPEN_END), sc=sc, flags=flags)]
    if kind == "erick":
        return [dict(product="PCV 3W", mmc="Passenger Carrying Rickshaw", makes=MAKES_3W_BOTH, tnc=join_tnc(*tnc_extra), fuels=["Electric"], cc=(0, CC_OPEN_END), sc=(0, 999)),
                dict(product="GCV 3W", mmc="Goods Carrying Rickshaw", makes=MAKES_3W_GCV, tnc=join_tnc(*tnc_extra), fuels=["Electric"], cc=(0, CC_OPEN_END), sc=(0, 999))]
    if kind in ("p3w_diesel", "p3w_other"):
        fuels = ["Diesel"] if kind == "p3w_diesel" else ["Petrol", "CNG", "LPG"]
        if spec.include:
            makes = ",".join(MAKE_TOKENS.get(x, x) for x in spec.include)
        elif "BAJAJ" in spec.exclude:
            makes = "PCV_3W_ALL_EX_BAJAJ"
        else:
            makes = MAKES_3W_PCV
        return [dict(product="PCV 3W", mmc="Passenger Carrying Rickshaw", makes=makes, tnc=join_tnc(*tnc_extra), fuels=spec.fuels or fuels,
                     cc=(0, CC_OPEN_END), sc=spec.sc or (0, 999))]
    if kind == "g3w":
        return [dict(product="GCV 3W", mmc="Goods Carrying Rickshaw", makes=MAKES_3W_GCV, tnc=join_tnc(*tnc_extra), fuels=spec.fuels or ["Petrol", "Diesel", "CNG", "LPG"],
                     cc=(0, CC_OPEN_END), sc=(0, 999))]
    if kind == "tractor":
        new = age["new"]
        tnc = spec.tnc_text or ("NEW" if new else ("Old" if spec.old else ""))
        rng = (0, 1) if new else ((1, (age["pkg"] or (0, 15.01))[1]) if spec.old else None)
        return [dict(product="MISCD", mmc="MISCD-Tractor", makes=MAKES_MISCD, tnc=join_tnc(tnc, *tnc_extra), fuels=spec.fuels or FUELS_ALL5,
                     cc=(0, CC_OPEN_END), sc=(0, 999), age=rng)]
    if kind == "miscd_others":
        tnc = spec.tnc_text or {"ex": "EX:Crane,Tractor,Ambulance", "ex_other": "EX:Crane,Tractor, Ambulance & other than Combined Harvester",
                                "harvester": "Combined Harvester /-"}.get(spec.misc, "")
        tnc = add_declined_bodies(tnc, ctx.declined_bodies.get("miscd_others", []))                # the body types the sheet 'Declined vehicle' declines for MISC-D others
        return [dict(product="MISCD", mmc="MISCD-Others", makes=MAKES_MISCD, tnc=join_tnc(tnc, *tnc_extra), fuels=spec.fuels or FUELS_ALL5, cc=(0, CC_OPEN_END), sc=(0, 999))]
    if kind == "newmah":
        return [dict(product="GCV 4W", mmc="NA", makes=MAKE_TOKENS["MAHINDRA"], tnc="New", fuels=FUELS_ALL5, cc=(0, CC_OPEN_END), sc=(0, 999), age=(0, 1))]
    if kind == "gcv4w":
        carve = "BOLERO" in ctx.alone(g, kind, sub, band)                    # a row of the state that prices the Bolero models alone: the Mahindra row leaves them out
        vs, problems = gcv_variants(spec, carve=carve)
        if carve and spec.mahindra_split and not spec.bolero_ex and not spec.makes_override and any(v[0] == MAKES_MAHINDRA_EX_BOLERO for v in vs):
            ctx.carved.setdefault("BOLERO", set()).add(g["r"])
        for p in problems:
            ctx.warn(f"row {g['r']}: {p} - written with the base group")
        classes = ["NA"]
        if spec.class_only:
            classes = list(spec.class_only)
        elif spec.classes == "tanker":
            classes = ["Tanker"]
        elif spec.classes == "nontanker":
            classes = list(GCV_CLASSES_OTHER)
        out = []
        for makes, prefix, floor in vs:
            for mmc in classes:
                if spec.new_or_ncb:                      # new vehicles (any make but new Mahindra) + used vehicles with NCB
                    if not prefix:
                        out.append(dict(product="GCV 4W", mmc=mmc, makes=makes, tnc=join_tnc("New", *tnc_extra), fuels=spec.fuels or FUELS_ALL5, cc=band,
                                        sc=(0, 999), age=(0, 1), ncb="NA"))
                    out.append(dict(product="GCV 4W", mmc=mmc, makes=makes, tnc=join_tnc("Old", *tnc_extra), fuels=spec.fuels or FUELS_ALL5, cc=band,
                                    sc=(0, 999), floor=1, ncb="YES"))
                    continue
                out.append(dict(product="GCV 4W", mmc=mmc, makes=makes, tnc=join_tnc(prefix, *tnc_extra), fuels=spec.fuels or FUELS_ALL5, cc=band, sc=(0, 999),
                                floor=floor))
        if age["new"]:
            for o in out:
                o["age"] = (0, 1)
                o["tnc"] = join_tnc("New", o["tnc"])
        return out
    return []


def convert_bus(g, kind, subs, ctx):
    """Pan-India school bus / corporate bus: the payout depends on the seating capacity (and, for corporate buses, on metro / non-metro RTOs)."""
    t = norm(g["po"])
    out = []
    age = parse_age(g["age"])
    if kind == "school":
        m = re.search(r"SC\s*>\s*15\s*PO\s*(\d+(?:\.\d+)?)\s*%\s*&\s*<\s*15\s*(\d+(?:\.\d+)?)\s*%", t, re.I)
        plan = [(ALL_INDIA, "School Bus", float(m.group(1)), float(m.group(2)))] if m else None
    else:
        m = re.search(r"metro\s*-\s*(\d+(?:\.\d+)?)\s*%\s*SC\s*>=\s*15\s*,\s*(\d+(?:\.\d+)?)\s*%\s*SC\s*<\s*15\s*:\s*non\s*metro\s*-\s*(\d+(?:\.\d+)?)\s*%\s*SC\s*>=\s*15\s*,\s*(\d+(?:\.\d+)?)\s*%\s*SC\s*<\s*15", t, re.I)
        plan = ([(METRO_GROUP, "Other Bus", float(m.group(1)), float(m.group(2))), (NON_METRO_GROUP, "Other Bus", float(m.group(3)), float(m.group(4)))] if m else None)
    if not plan:
        ctx.skipped[f"bus payout '{t[:40]}'"] = ctx.skipped.get(f"bus payout '{t[:40]}'", 0) + 1
        return []
    spec = read_remarks(kind, g)
    work = g.get("rto", "")
    if work and len(plan) > 1:                                       # metro and non-metro pay differently: one name cannot say both, the master groups stay
        working_unused(g["sheet"], g["r"], "corporate bus: two RTO scopes, metro and non-metro, with different payouts")
        work = ""
    for rto, mmc, hi, lo in plan:
        if work:
            rto = RtoScope(working_rto(work))
        for sub in subs:
            if sub not in ("pkg", "stp"):
                continue
            a = (age["stp"] if sub == "stp" else age["pkg"]) or (0, AGE_OPEN_END)
            for sc, rate_value in (((0, 15.01), lo), ((15.01, 999), hi)):
                rate = rate_for(("plain", rate_value, None), sub, kind)
                for fuel in FUELS_NO_EV:
                    out.append(make_row(g, sub, fuel, "PCV 4W", mmc, MAKES_BUS, rto, a, (0, CC_OPEN_END), sc, rate, tariff_hi(g, sub, ctx.warn), "NA", "",
                                        ctx.dates, spec.flags, ()))
    return out


# %% ---------------------------------------------------------------- BUILD
# Electric vehicles: the sheet 'Conditions' says "EV PRIVATE CAR / EV 4W PCV DECLINED - PAN INDIA".  False = follow the document: no Electric rows for
# Private Car and for taxis (the grid's own 'Electric Vehicles only' STP row is written).  True = write Electric with the other non-diesel fuels, as the
# earlier uploads did.  --write-ev switches it on for one run.
WRITE_DECLINED_EV = False
LAST_GAPS = {}            # RTO groups the master lacks for this run: message -> the RTO codes the group would hold (a sheet of the review workbook, see collect_gaps)


class Ctx:
    """What convert_row needs to know about this run."""

    def __init__(self, warnings, dates, declines, masters, write_ev):
        self.warn = warnings.append
        self.warnings = warnings
        self.skipped = {}
        self.dates = dates
        self.declines = declines
        self.masters = masters
        self.rtos = Rtos(masters)
        self.write_ev = write_ev
        self.hazard_unsplit = set()                       # grid rows that mention the hazardous reduction but do not separate tankers
        self.specs = {}                                   # grid row -> what its remarks ask for (read once, by prepare)
        self.only = {}                                    # (state, kind, make) -> [(sub-products, weight band)] of the rows that price that make on its own
        self.mm_limits = {}                               # (state, kind) -> the cc limit of Mahindra's own car row
        self.carved = {}                                  # make -> the grid rows that took it out of their make group (said in a warning)
        self.declined_bodies = {}                         # kind -> the body types the sheet 'Declined vehicle' declines for that product (written into the exclusion T&C)

    def prepare(self, grid):
        """Read the remarks of every row once and note what the rows of a state say about each other: a row that prices ONE make alone ('Only EECO', 'Bolero Model only') and the cc limit of
        'M & M (All CC) & Others makes - Greater than 1500 CC' (the user did both by hand in the November 2026 upload)."""
        for g in grid:
            kind, band = classify(g["product"])
            if kind is None or kind in ("corp", "school"):
                continue
            spec = self.specs[g["r"]] = read_remarks(kind, g)
            subs = {s for s in (policy_subs(g["ptype"]) or []) if s not in spec.skip and s not in g.get("drop", ())}
            area = label_key(g["state"])
            if kind.startswith("pc") and spec.make_key == "only_eeco":
                self.only.setdefault((area, kind, "EECO"), []).append((subs, None))
            if kind == "gcv4w" and spec.makes_override == MAKES_BOLERO:
                self.only.setdefault((area, kind, "BOLERO"), []).append((subs, band))
            if spec.mm_gt:
                self.mm_limits[(area, kind)] = spec.mm_gt

    def spec_for(self, g, kind):
        spec = self.specs.get(g["r"])
        if spec is None:
            spec = self.specs[g["r"]] = read_remarks(kind, g)
        return spec

    def alone(self, g, kind, sub, band):
        """the makes ('EECO', 'BOLERO') that another row of this state and product prices on its own for this sub-product (and a weight band that overlaps this one)"""
        out = set()
        for (area, k, make), entries in self.only.items():
            if area == label_key(g["state"]) and k == kind:
                for subs, b in entries:
                    if sub in subs and (b is None or band is None or (b[0] < band[1] and band[0] < b[1])):
                        out.add(make)
        return out

    def carve_pc(self, g, kind, sub, makes):
        """the make group of a car row without the make another row of the state prices on its own (CARVE_GROUPS); the group itself when there is no such make or no group for it"""
        for make in sorted(self.alone(g, kind, sub, None)):
            group = CARVE_GROUPS.get(("pc", make), {}).get(makes)
            if group:
                self.carved.setdefault(make, set()).add(g["r"])
                return group
        return makes

    def mm_limit(self, g, kind):
        return self.mm_limits.get((label_key(g["state"]), kind))


MONTHS = {m: i for i, m in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"), 1)}


def check_effective(grid, from_date, warnings):
    """The EFFECTIVE DATE column says 'w.e.f 1st Oct': say so if from_date is in another month (P-12)."""
    months = {}
    for g in grid:
        for m in re.findall(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", g["eff"].lower()):
            months[MONTHS[m]] = months.get(MONTHS[m], 0) + 1
    for mon, n in sorted(months.items()):
        if mon != from_date.month:
            warnings.append(f"{n} grid row(s) say 'w.e.f' month {mon} but from_date is {from_date:%d/%m/%Y} - check the dates")


def build(grid_path, from_date, to_date, log=say, ask=None, wb=None, write_ev=None, addendum_path=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the grid itself is missing something. The remarks are never asked about: what they say is applied, and
    what cannot be applied is flagged in the remarks column (see ManualReview)."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    working_reset()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if wb is None:
        log(f"Reading {os.path.basename(str(grid_path))}...")
        grid_path, wb = open_file(ask, grid_path, "the Shriram workbook", read_workbook, EXCEL_EXTS)
    log(f"Sheets in the workbook: {wb.sheetnames}")
    TWIN_ENTRIES.clear()
    grid, warnings = read_grid(wb, ask, log)
    if not grid:
        raise GridError("the rate sheet has no rate rows")
    if addendum_path:
        add_rows, add_warnings = read_addendum(addendum_path, ask, log)
        warnings.extend(add_warnings)
        grid = apply_addendum(grid, add_rows, warnings, log)
        log(f"  (row numbers above {ADDENDUM_ROW_BASE} are rows of the addendum: number - {ADDENDUM_ROW_BASE})")
    else:
        log("No addendum given (--addendum <file>): if Shriram sent one for this month, its rows override grid rows.")
    declines = Declines()
    declines.read(wb, warnings, ask, log)
    masters = load_masters(ask)
    ctx = Ctx(warnings, dates, declines, masters, WRITE_DECLINED_EV if write_ev is None else write_ev)
    ctx.prepare(grid)
    decline_notes = decline_product_notes(wb)
    for text, label, bodies in decline_notes:                                  # 'Decline Product [MISC.D - OTHERS (BODY TYPE GARBAGE CARRIER OR GARBAGE COMPACTOR)]'
        kind = classify(label.replace(".", ""))[0]
        if kind in DECLINE_PRODUCT_ROWS and bodies:
            known = ctx.declined_bodies.setdefault(kind, [])
            known.extend(b for b in bodies if b not in known)
    review = ManualReview()
    if TWIN_ENTRIES:
        add_sheet("Twin columns", pd.DataFrame(TWIN_ENTRIES))
    check_effective(grid, from_date, warnings)
    haz = sum(1 for g in grid if re.search(r"hazardous\s+category", g["uw"] + " " + g["rem1"], re.I))
    if haz and HAZARDOUS_MODE == "tanker":
        warnings.append(f"{haz} grid rows say 'For Hazardous category PO will be 5% less': applied to the Tanker class (payin {HAZARDOUS_CUT:g} points lower; a row for all classes is "
                        f"split into Tanker and the other classes) because the hazardous category of a policy is not in the MIS - check the Tanker rows")
    elif haz and HAZARDOUS_MODE == "tanker_rows":
        pass                                            # the count of the rows left as listed is added after the rows are built
    elif haz and HAZARDOUS_MODE == "flag":
        warnings.append(f"{haz} grid rows say 'For Hazardous category PO will be 5% less': payouts are written as listed and those rows carry the note in the remarks column "
                        f"(the hazardous category of a policy is not in the MIS; HAZARDOUS_MODE = 'tanker_rows' / 'tanker' reduce the Tanker class by {HAZARDOUS_CUT:g} points)")
    elif haz and HAZARDOUS_MODE == "tnc":
        warnings.append(f"{haz} grid rows say 'For Hazardous category PO will be N% less': the text 'Hazardous category PO N% less' is written in add_tnc of those rows (payouts as listed, no flag; "
                        f"the hazardous category of a policy is not in the MIS)")
    elif haz and HAZARDOUS_MODE == "off":
        warnings.append(f"{haz} grid rows say 'For Hazardous category PO will be 5% less': not applied (HAZARDOUS_MODE = 'off')")
    log(f"Declined RTOs: {len(declines.entries)} entries in '{DECLINED_SHEET}'; pan-India: "
        + ", ".join(f"{k} {len(v)}" for k, v in sorted(declines.pan.items())) + f"; whole states declined: {sorted(declines.whole)}")

    rows = []
    for g in grid:
        rows.extend(convert_row(g, ctx))
    if HAZARDOUS_MODE == "tanker_rows" and haz:
        warnings.append(f"{haz} grid rows say 'For Hazardous category PO will be 5% less': the Tanker rows of the rows that name tankers are {HAZARDOUS_CUT:g} points lower; "
                        f"{len(ctx.hazard_unsplit)} rows mention it without naming tankers and are written as listed (the hazardous category is not in the MIS; "
                        f"HAZARDOUS_MODE = 'tanker' would split them into Tanker and the other classes)")
    for what, n in sorted(ctx.skipped.items()):
        warnings.append(f"{n} rate row(s) with {what}: not written (this script does not know it)")
    for make, rows_ in sorted(ctx.carved.items()):
        warnings.append(f"{len(rows_)} grid row(s) ({', '.join(str(r) for r in sorted(rows_)[:8])}{' ...' if len(rows_) > 8 else ''}) leave {make} out of their make group because another row of the same "
                        f"state prices {make} on its own - the way the November 2026 upload was corrected by hand (CARVE_GROUPS)")
    note = working_note()
    if note:
        warnings.append(note)
        log(note)
    if label_key(SHORT_TERM_SHEET) in {label_key(n) for n in wb.sheetnames}:
        warnings.append(f"the sheet '{SHORT_TERM_SHEET}' is not converted: the portal has no short-term sub_product")
    known = {x for k in ("pc_petrol", "pc_diesel", "taxi06", "taxi710", "g3w", "p3w_diesel", "p3w_other", "tractor") for x in decline_labels(k)}
    known |= {x for b in ((0, 2800.01), (2800.01, 3500.01), (3500.01, 7500.01), (7500.01, 12000.01), (12000.01, 20000.01), (50000.01, CC_OPEN_END)) for x in decline_labels("gcv4w", b)}
    for lab, text in sorted(declines.labels.items()):
        if lab not in known:
            warnings.append(f"the declined list for '{text}' is not used by any product of this script")
    mc = metro_codes(wb)
    if mc and masters.codes(METRO_GROUP):
        have = masters.codes(METRO_GROUP)
        if mc - have:
            warnings.append(f"the sheet '{METRO_SHEET}' lists {len(mc - have)} RTO(s) that the master group {METRO_GROUP} lacks (e.g. {_codes_text(sorted(mc - have)[:6])})")
        extra = {c for c in have - mc if c[:2] != "DL"}                    # the sheet says 'DL RTO codes' without listing them
        if extra:
            warnings.append(f"the master group {METRO_GROUP} holds {len(extra)} RTO(s) that the sheet '{METRO_SHEET}' does not list (e.g. {_codes_text(sorted(extra)[:6])})")
    if not rows:
        raise GridError("nothing to write - no grid row could be converted")

    df = pd.DataFrame(rows)
    for c in ("_flags", "_need"):
        df[c] = df[c].map(tuple)
    keys = [c for c in KEY_COLUMNS if c not in ("tariff_min", "tariff_max")]
    df["tariff_min"] = df["tariff_min"].astype(float)
    df["tariff_max"] = df["tariff_max"].astype(float)
    df = split_zd_both(df)                                             # 'with and without ZD' = one row with zero dep and one without (the user, 2 Dec 2026)
    df = settle_duplicates(df, keys + ["tariff_max"], warnings)        # one grid row twice: once; two grid rows, one key, two payouts: the lowest
    pk = df["sub_product"] != "STP"
    ck = [c for c in keys if c != "add_tnc"]
    slabs = df.loc[pk, ck + ["tariff_max"]].drop_duplicates().sort_values(ck + ["tariff_max"], kind="stable")
    slabs["tariff_min"] = slabs.groupby(ck, sort=False)["tariff_max"].shift(1).fillna(0.0)    # a higher discount slab starts where the lower one ends
    df = df.drop(columns=["tariff_min"]).merge(
        pd.concat([slabs, df.loc[~pk, ck + ["tariff_max"]].drop_duplicates().assign(tariff_min=0.0)]), on=ck + ["tariff_max"], how="left")
    df = df.reset_index(drop=True)
    floors = set_discount_floors(df, grid)                                # slabs that collide with a lower one start at its limit (the user, 2 Dec 2026)
    if floors:
        add_sheet("Discount floors set", pd.DataFrame(floors))
        warnings.append(f"{sum(f['rows'] for f in floors)} row(s) of {len(floors)} segment(s): a discount slab collides with a lower slab of its segment, so its band starts (tariff_min) at the highest "
                        f"lower limit (the user's rule of 2 Dec 2026; listed in the review sheet 'Discount floors set')")

    flag_texts = {}
    for i, t in enumerate(zip(df["_flags"], df["_need"])):
        for text in t[0] + t[1]:
            flag_texts.setdefault(text, []).append(i)
    for text, label, bodies in decline_notes:                             # the line is written into the exclusion T&C (above); one this script cannot write that way is flagged
        rows_of = DECLINE_PRODUCT_ROWS.get(classify(label.replace(".", ""))[0])
        if rows_of is None:
            warnings.append(f"the sheet 'Declined vehicle' says '{text}' - this script does not know that product, so no row carries the line")
            continue
        hit = df.index[(df["product"] == rows_of[0]) & (df["make_model_class"] == rows_of[1])].tolist()
        if bodies:
            n = int(df.loc[hit, "add_tnc"].str.contains(bodies[0], regex=False).sum())
            warnings.append(f"'Declined vehicle' says '{text}': {', '.join(bodies)} written into the exclusion T&C (EX:...) of {n} of the {len(hit)} {label.title()} rows; the {len(hit) - n} rows for one body type only are left as they are")
        elif hit:
            flag_texts.setdefault(f"{text} - a declined body type is not applied by this script", []).extend(hit)
    for text, idx in sorted(flag_texts.items(), key=lambda kv: -len(kv[1])):
        mask = np.zeros(len(df), dtype=bool)
        mask[idx] = True
        review.flag(_short(text), mask)
    df = df.drop(columns=["_flags", "_need", "_r", "_sub"])
    global LAST_GAPS
    LAST_GAPS = dict(ctx.rtos.gaps)
    globals()["MASTER_SHEET"] = " + ".join(sorted({g["sheet"] for g in grid if g.get("sheet")})) or "the grid"          # the sheet the make conditions come from, for the new-mapping text
    check_names(df, review, masters, log)                                # every RTO / make group written must be in the master lists
    review.report(df, log)                                               # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


def set_discount_floors(df, grid):
    """Discount slabs that collide (the user, 2 Dec 2026): a slab written from 0 - a broad weight band, an 'Additional Slab', an NCB row - whose discount range overlaps a LOWER slab of the same
    segment would hold two payouts for one policy.  Its band starts at the highest of those lower limits, so it keeps only the discount above them (the user's example: 'GCCV LCV up to 3500' at
    90% over sub-slabs of 80 / 75 -> 80 to 90).  Same segment: the same product, sub-product, fuel, RTO cell (the person's own RTO name) and vehicle class with overlapping age, cc and seats, and
    the same make group - or, for a row that says 'Additional Slab', a make group that prices every make.  Two rows whose NCB, zero-dep or CPA values are both set and differ never meet; STP has
    no discount.  Sets df['tariff_min'] in place and returns the rows of the review sheet 'Discount floors set'."""
    add_on = {g["r"] for g in grid if ADD_ON_SLAB.search(f"{g['uw']} {g['rem1']}")}
    state_of = {g["r"]: g["state"] for g in grid}
    bands = (("vehicle_age_min", "vehicle_age_max"), ("cc_min", "cc_max"), ("sc_min", "sc_max"))
    apart = lambda a, b: any(a[c] != b[c] and "NA" not in (a[c], b[c]) for c in ("is_ncb", "is_zd", "is_cpa"))
    done = {}
    package = df[df["sub_product"] != "STP"]
    for _, idx in package.groupby(["product", "sub_product", "policy_type", "fuel_type", "new_rto_list", "make_model_class"], sort=False).groups.items():
        rows = {i: df.loc[i] for i in idx}
        for i, a in rows.items():
            under = [b for j, b in rows.items()
                     if j != i and b["tariff_max"] < a["tariff_max"] - 0.001 and not apart(a, b)
                     and (b["new_vehicle_makes"] == a["new_vehicle_makes"]
                          or (a["_r"] in add_on and (a["new_vehicle_makes"] in GENERAL_MAKES or b["new_vehicle_makes"] in GENERAL_MAKES)))
                     and all(a[lo] < b[hi] and b[lo] < a[hi] for lo, hi in bands)]
            if not under:
                continue
            floor = max(b["tariff_max"] for b in under)
            if floor > a["tariff_min"] + 0.001:
                df.at[i, "tariff_min"] = floor
                key = (state_of.get(a["_r"], ""), a["product"], a["sub_product"], a["new_rto_list"], a["new_vehicle_makes"], f"{a['cc_min']:g}-{a['cc_max']:g}", a["tariff_max"], floor)
                done.setdefault(key, []).append(a["fuel_type"])
    return [dict(state=k[0], product=k[1], sub_product=k[2], rto=k[3], makes=k[4], cc=k[5], tariff_max=k[6], tariff_min_was_0_now=k[7], fuels=", ".join(sorted(set(v))), rows=len(v))
            for k, v in done.items()]


def settle_duplicates(df, key_cols, warnings):
    """Rows with the same key: identical payouts are one row; if two grid rows give one entry different payins the LOWEST payin is written (the user's rule, 27 Oct 2026: "if the rate grid
    contains two different rates for the same entry, always select the lower rate").  The rows that lost are dropped and listed in LAST_LOWEST (the shared write_csv writes the list next to the CSV)."""
    global LAST_LOWEST
    LAST_LOWEST = []
    value = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate", "pi_flat_amount"]].astype(float).sum(axis=1)       # 'On OD and TP' adds its two parts; a flat card is its amount
    rate = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate", "pi_flat_amount"]].astype(float).apply(lambda r: "/".join(fmt(x) for x in r if x), axis=1) + "|" + df["pi_type"]
    dup = df.duplicated(key_cols, keep=False)
    if not dup.any():
        return df
    drop = []
    for _, idx in df[dup].groupby(key_cols, sort=False).groups.items():
        idx = list(idx)
        seen = {}
        for i in idx:
            seen.setdefault(rate[i], []).append(i)
        for ids in seen.values():
            drop.extend(ids[1:])                                         # the same payout twice
        if len(seen) > 1:
            firsts = [ids[0] for ids in seen.values()]
            best = min(firsts, key=lambda i: (value[i], idx.index(i)))
            drop.extend(i for i in firsts if i != best)
            row = df.loc[best]
            LAST_LOWEST.append(dict(sub_product=row["sub_product"], rto=row["new_rto_list"], makes=row["new_vehicle_makes"], fuel=row["fuel_type"], make_model_class=row["make_model_class"],
                                    age=f"{fmt(row['vehicle_age_min'])}-{fmt(row['vehicle_age_max'])}", cc=f"{fmt(row['cc_min'])}-{fmt(row['cc_max'])}", tariff_max=fmt(row["tariff_max"]),
                                    grid_rows=", ".join(str(r) for r in sorted({df.at[i, "_r"] for i in idx})), rates_found=" / ".join(f"{fmt(value[ids[0]])}" for ids in seen.values()),
                                    written=fmt(value[best])))
    if LAST_LOWEST:
        warnings.append(f"{len(LAST_LOWEST)} combinations got two different payins from different grid rows: the LOWEST is written (listed in the review workbook next to the upload)")
    return df.drop(index=drop)


def _short(text):
    t = re.sub(r"\s+", " ", str(text)).strip()
    return t if len(t) <= MAX_NOTE_CHARS else t[:MAX_NOTE_CHARS - 3] + "..."


# %% ---------------------------------------------------------------- OUTPUT AND CHECKS
def fmt(x):
    x = round(float(x), 4)
    return str(int(x)) if x == int(x) else repr(x)


def to_csv_frame(df):
    out = df.copy()
    for c in NUMERIC_COLUMNS:
        out[c] = out[c].map(fmt)
    return out


def key_of(d, cols=None):
    """the comparison key of a frame of upload rows: numbers to 4 decimals, make and RTO names without regard to capitals ('MAHINDRA' of an old upload = 'Mahindra' of the master)"""
    d = d.copy()
    for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max"):
        d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
    for c in ("new_vehicle_makes", "new_rto_list"):
        d[c] = d[c].astype(str).str.lower()
    d["new_rto_list"] = d["new_rto_list"].str.replace(r" - condition: .*$", "", regex=True)      # the comparison is on the cluster name: an earlier upload has no condition text
    return d[cols or KEY_COLUMNS].astype(str).agg("|".join, axis=1)


def keep_ref_dates(df, ref_path, log=say):
    """A row that is the same (key and payin) as a row of the earlier upload keeps that row's from_date: the grid has not changed for it since then."""
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    need = KEY_COLUMNS + ["pi_type", "pi_od_rate", "pi_tp_rate", "pi_net_rate", "from_date"]
    if any(c not in ref.columns for c in need):
        return df
    mine = to_csv_frame(df)
    cols = KEY_COLUMNS + ["pi_type", "pi_od_rate", "pi_tp_rate", "pi_net_rate"]
    for d in (mine, ref):
        for c in ("pi_od_rate", "pi_tp_rate", "pi_net_rate"):
            d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
    mine["_k"], ref["_k"] = key_of(mine, cols), key_of(ref, cols)
    their = ref.drop_duplicates("_k").set_index("_k")["from_date"].astype(str).str.replace("-", "/")
    old = mine["_k"].map(their)
    new_from = dt.datetime.strptime(df["from_date"].iloc[0], "%d/%m/%Y").date()

    def earlier(x):
        try:
            return dt.datetime.strptime(x, "%d/%m/%Y").date() < new_from
        except (TypeError, ValueError):
            return False
    use = old.map(earlier)
    if use.any():
        df = df.copy()
        df.loc[use.values, "from_date"] = old[use].values
        log(f"{int(use.sum()):,} rows are the same as in {os.path.basename(ref_path)} and keep its earlier from_date "
            f"({', '.join(f'{k}: {v}' for k, v in old[use].value_counts().items())})")
    return df


def diff_against_reference(df, ref_path, log=say):
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")

    mine["_k"], ref["_k"] = key_of(mine), key_of(ref)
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
        by = only_ref.groupby(["product_ref" if "product_ref" in only_ref else "product",
                               "sub_product_ref" if "sub_product_ref" in only_ref else "sub_product"]).size()
        log("    removed rows are: " + "; ".join(f"{n} x {p} {s}" for (p, s), n in by.head(8).items()))
    heads = lambda s: {x.split(" - Condition: ")[0] for x in s}               # the cluster name without its condition text
    cl_new = sorted(heads(mine["new_rto_list"]) - heads(ref["new_rto_list"]))
    cl_old = sorted(heads(ref["new_rto_list"]) - heads(mine["new_rto_list"]))
    if cl_new:
        log(f"    RTO lists not in the earlier upload ({len(cl_new)}): {cl_new[:6]}{' ...' if len(cl_new) > 6 else ''} - their RTO groups must exist in the portal")
    if cl_old:
        log(f"    RTO lists in the earlier upload but not in this grid ({len(cl_old)}): {cl_old[:6]}{' ...' if len(cl_old) > 6 else ''}")
    return len(only_new), len(only_ref), int(changed.sum())


def collect_gaps(df):
    """For the review workbook: the RTO groups that have to be created in the portal's master (one row each, with the RTO codes to put in them)."""
    if not LAST_GAPS or RTO_NAMES in ("cluster", "master"):         # cluster mode: the condition is written in the RTO cell itself, there is no group to create
        return
    rows = []
    for text, codes in LAST_GAPS.items():
        full = f"No RTO group in the master for {text} - written for the whole area"
        rows.append(dict(group_needed=text, rows_flagged=int(df["remarks"].str.contains(full, regex=False).sum()), items=",".join(codes)))
    add_sheet("RTO groups to create", pd.DataFrame(rows).sort_values("rows_flagged", ascending=False))


def unique_warnings(warnings):
    """each warning once, with how many times it came up"""
    seen, order = {}, []
    for w in warnings:
        if w not in seen:
            order.append(w)
        seen[w] = seen.get(w, 0) + 1
    return [w if seen[w] == 1 else f"{w} (x{seen[w]})" for w in order]


def report(df, warnings, log=say, ask=None):
    """Print what is about to be written. Rows that repeat a key were settled in build (settle_duplicates). Returns the frame to write."""
    ask = ask or Asker()
    log(f"\nRows to write: {len(df):,}   ({df['new_rto_list'].nunique()} RTO lists)")
    counts = df.groupby(["product", "sub_product"]).size()
    for (prod, sub), n in counts.items():
        log(f"  {prod:<12} {sub:<5} {n:>7,}")
    log(f"Rows that repeat a key (two grid rows, two payouts: only the lowest is written): {int(df.duplicated(KEY_COLUMNS).sum())}")
    pi = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate"]].max(axis=1)
    po = df[["po_od_rate", "po_tp_rate", "po_net_rate"]].max(axis=1)
    log(f"PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {int(((pi > 0) & (po == 0)).sum())}")
    for w in unique_warnings(warnings):
        log(f"WARNING: {w}")
        RUN_WARNINGS.append(w)
    return df


def main(grid_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None, write_ev=None, addendum_path=None):
    ask = ask or Asker()
    df, warnings = build(grid_path, from_date, to_date, log, ask, write_ev=write_ev, addendum_path=addendum_path)
    df = report(df, warnings, log, ask)
    if ref_path and KEEP_REF_DATES:
        try:
            df = keep_ref_dates(df, ref_path, log)
        except Exception as e:                                       # the comparison below reports an unreadable earlier upload
            log(f"from_date of unchanged rows not carried over: {type(e).__name__}: {e}")
    diff = compare_safely(ask, diff_against_reference, df, ref_path, log)
    ask.summary(log)
    if ask.interactive:
        notes = []
        if warnings:
            notes.append("some rows or sheets are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    collect_gaps(df)
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"SHRIRAM_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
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
    def looks_like_grid(path):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True)
            try:
                return any(label_key(s).startswith("grid") or label_key(s) in ("declinedexcluded", "panindia") for s in wb.sheetnames)
            finally:
                wb.close()
        except Exception:
            return False
    mains = [b for b in books if looks_like_grid(b)] or books
    grid = mains[0] if len(mains) == 1 else ask.choose(
        "more than one workbook was uploaded", [(n, n) for n in mains],
        question="You uploaded more than one workbook. Which one is the Shriram broker grid?", short="workbook")
    others = [b for b in books if b != grid]
    addendum = others[0] if others else None                      # a second workbook is the addendum (its rows override grid rows)
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, addendum, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the Shriram broker grid (.xlsx), the month's addendum (.xlsx) if Shriram sent one, and, optionally, an earlier upload (.csv) to compare with")
    try:
        grid, addendum, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", addendum = {addendum}" if addendum else "") + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask, addendum_path=addendum)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("shriram_broker_grid_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="Shriram broker grid -> Shriram upload CSV")
    ap.add_argument("--grid", help="Shriram workbook (.xlsx) - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--addendum", help="Shriram's addendum workbook for the month (the same columns as the rate sheet): its rows override grid rows")
    ap.add_argument("--write-ev", action="store_true", help="also write Electric rows for Private Car and taxis (the grid's Conditions sheet says EV is declined)")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xlsx>",
                                  "Path of the Shriram broker grid (.xlsx) - you can drag the file into this window:", exts=EXCEL_EXTS)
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
        addendum = clean_path(a.addendum) if a.addendum else None
        if addendum and not os.path.isfile(addendum):
            raise GridError(f"addendum not found: {addendum}")
        main(grid, from_date, to_date, a.out, ref, ask=ask, write_ev=True if a.write_ev else None, addendum_path=addendum)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("shriram_broker_grid_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
