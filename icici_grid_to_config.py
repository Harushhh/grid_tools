"""
ICICI Lombard rate grids (CV, Private Car, Two-Wheeler) -> ICICI upload CSV
============================================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (NN).csv") from the workbooks ICICI Lombard circulates every month.  Rates come only from those workbooks.
Give it any of the four workbooks (`--cv-grid`, `--pc-grid`, `--tw-grid`, `--tw-new-grid`, or `--grid` once per file: each workbook is recognised by what its sheets SAY, not by its name):

* CV grid  ("CV Grid <month> v2")      sheets: the comprehensive matrix (COMP / CV_Comp / ' COMP'), the third-party matrix (AOTP / CV_AOTP / TP), the Council Call list (CC / COUNCIL CALL),
                                       the RTO sub-cluster list (RTO MASTER / CV RTO), the Negative RTO list, CV NOTES.  One row per RTO cluster, one column per segment (GCV 3W, SCV < / >= 2450 kg,
                                       LCV, MHCV by tonnage and body, MISCD CE, tractor, PCV 3W, school / staff bus by capacity, taxi, PCV 2W).  Comprehensive = 1+1 / On Net, AOTP = STP / On TP.
* Private Car grid ("Pvt Car Grid")   one sheet, one row per cluster: New (1+3, 3+3) | SAOD with NCB | Comprehensive with NCB (Petrol, CNG, Diesel, Electric each) | Act only (Net GWP) |
                                       SAOD and Comprehensive without NCB | Used car (not converted).  All payouts are on OD except the Act-only column (On TP).
* Two-Wheeler grid ("TW Grid")        sheet 'TW Old': Bike / Scooter x Comprehensive (1+1; the same grid serves 2+2 and 3+3), SAOD, AOTP.
* New two-wheeler grid ("NEW 15 ...") one sheet per OEM (HMC = Hero, HMSI = Honda, TVS, Suzuki, Yamaha, RE = Royal Enfield, EV): cluster x Bike / Scooter, the payout of a new two-wheeler (1+5).

What a cell becomes (checked against the user's October 2026 CV upload, 20,112 rows, and their November 2026 Private Car + Two-Wheeler upload, 3,318 rows)
--------------------------------------------------------------------------------------------------------------------------------------------------------------
* A plain percentage is one rate card per fuel; `No Biz`, `0%` and a blank are ZERO cards (the user's uploads have one for every cluster).  Fuels: goods and bus segments carry all five,
  `GCV 3W Electric` / `PCV 3W Electric` / `PCVTAXI_ELECTRIC` carry Electric only, Non-Diesel carries Petrol / CNG / LPG, Diesel carries Diesel, taxi carries the four non-electric fuels.
* The text inside a CV cell ("OLD:10%,NEW:0%", "TATA|M&M:45%,OTHERS:35%", "OLD|1-3 yrs:40%,OLD|>=4 yrs:50%,NEW:0%", "COMP:40%,AOTP:30%", "COMP|NEW|NZD:25%,COMP|NEW|ZD:20%") is read by a small
  grammar (`parse_cell`): clauses are separated by commas, the words of a clause by `|`, the rate follows `:`.  A word is a policy (COMP / AOTP), a transaction (NEW = age 0-1, tag `New`;
  OLD = age 1-99, tag `Old`), an age band, a zero-dep mark (ZD = YES, NZD = NO), a make, a vehicle type that no make group can carry (CRANES, ACE, ESCORTS, Fuel Tanker ... go to add_tnc),
  a place (a sub-cluster code such as HP1, a district) or OTHERS = everything that no other clause of the cell covers.  A clause is a box in (policy, zero-dep, place, body, make, age);
  OTHERS is the box minus the others (`regions`).  Age labels follow the convention of the Shriram scripts: 'a-b yrs' = (a-1)+0.01 .. b+0.01, '10+ yrs' = 10.01 .. 99, '>=4 yrs' = 3.01 .. 99.
  A make set is written as the master's group (`BUS_MAGIC_FORCE_SUMO`), as a list of the master's single-make groups (`TATA,Mahindra,Maruti`) or - for 'everything but' - as the master's
  `..._EX_...` group plus the makes it has to give back (`GCV_4W_ALL_EX_BHARAT_BENZ_TATA_ASHOK_MAHINDRA,Ashok`).  A word the script does not know, a set no master group can express and Excel
  errors are NEVER guessed: the part is listed in the sheet 'Not written' of the review workbook and in the warnings.  The one ICICI group the master export may still lack, ICICI_CV_TATAACE, is written
  and flagged.
* Council Call (`CC` in a cell): the Active entries of the Council Call list that name the cell's cluster / state, weight band, vehicle type and policy are written as their own rows, each flagged
  (the user, 30 Nov 2026), and the cell's OTHERS rows leave out what they take.  Of two entries naming one vehicle the more specific wins; a remark limiting the use travels in add_tnc; an entry (or a
  place) that cannot be read is listed with the reason in the sheet 'Council calls', never guessed.  Only cells that say CC take entries.
* STP rows: a segment the AOTP matrix lists (LCV, MHCV) takes its STP payout from there; every other segment takes the comprehensive payout, unless its cell says AOTP:n% (CV NOTES, note 9).
* Default make groups leave out Bharat Benz (CV NOTES: 'BHARAT BENZ is declined across the system', read from the note).
* Private Car: Comprehensive and SAOD with NCB are the Petrol / CNG / Diesel / Electric columns (LPG takes the CNG column); without NCB one payout for all fuels; 1+3 is the 'New' column for all fuels
  (add_tnc 'Applicable for 3+3'); STP is the Act-only column on TP.  Two-Wheeler: Bike / Scooter x Petrol / Electric, 1+1 (add_tnc 'Applicable for 2+2,3+3', read from the column title), SAOD, STP;
  the TW note 'Scooter discount upto N%' gives the scooter 1+1 / SAOD rows the discount band 0 .. N+0.01;
  the new-two-wheeler grid is 1+5 by OEM (Electric = all makes, class NA).  po = pi - 7 (never below 0).

RTO names: new_rto_list carries only the cluster name as the grid writes it (the user's rule of 30 Oct 2026); a part of a cluster ('BIHAR except PURNIA', 'HP1') carries its condition in plain English.
GRID_RTO_NAMES=group writes the portal's group names (ICICI_SEPT26_CV_<cluster>, ICICI-RB_PC_JUL26_<cluster>, ICICI-RB_JUL26_<cluster>) - the comparison with an earlier upload uses them.

Interactive
-----------
The script checks the workbooks while it reads them.  Whenever something about the GRID it needs is missing, unclear or odd - a sheet or header that is not where it should be, a note it relies on that
has gone, dates that look wrong - it stops, asks you a specific question (type the number of an option, or q to stop, or ? for the details), remembers the answer and carries on.  Every answer is listed
at the end of the run, and you confirm before the file is written.  It never asks you for a rate.  With --no-prompt (or when there is no keyboard) it asks nothing and stops with the question as the
error message instead.  If something goes wrong that it did not foresee it says so in one line and saves the technical details to a *_error_*.txt file.

Command line
------------
    python icici_grid_to_config.py --cv-grid <CV.xlsx> --pc-grid <PC.xlsx> --tw-grid <TW.xlsx> --tw-new-grid <NEW.xlsx> [--from-date 01/11/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
(anything left out - the dates, the earlier upload - is asked for; at least one workbook is needed; `--cv-from-date` etc. give one workbook its own start date; `--vertical` overrides insurer_vertical)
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
INSURANCE_COMPANY = "ICICI LOMBARD GENERAL INSURANCE CO LTD"
USER_ID = 2966
ROW_ID = 1                                       # the portal's export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 8                                # the user's Private Car upload keeps the grid's value to 8 decimals (0.19910490492 -> 19.91049049, po 12.91049049); rounded once, half up
CC_OPEN_END = 99999
AGE_OPEN_END = 99
SC_RANGE = (0, 999)
TARIFF_FULL = 100.01                             # no discount band: every row is 0-100.01
MAX_NOTE_CHARS = 500
MIN_NOTE_CHARS = 8                               # a WHOLE text that no rule read is a rule until a standing note says otherwise (SBI lesson F-39: a short note can decide which rows exist)
HEADER_SCAN_ROWS = 12

# insurer_vertical: ICICI-RB-Offline on EVERY row, Private Car and Two-Wheeler included (the user, 4 Nov 2026).  Their CV uploads of September and October carry it, their August and November Private Car /
# Two-Wheeler uploads carried Not Applicable; the user settled it.  The dict stays per product so a change is one line; --vertical overrides it for every row.
INSURER_VERTICAL = {"cv": "ICICI-RB-Offline", "pc": "ICICI-RB-Offline", "tw": "ICICI-RB-Offline"}

# the portal's RTO groups of the user's uploads (only for GRID_RTO_NAMES=group and for the comparison with an earlier upload; the month in a prefix is the month the group was created)
GROUP_PREFIX = {"cv": "ICICI_SEPT26_CV_", "pc": "ICICI-RB_PC_JUL26_", "tw": "ICICI-RB_JUL26_", "tw15": "ICICI-RB_JUL26_"}
UP_TWO = "UP-WEST,{p}UP-EAST"                    # the user maps the single 'Uttar Pradesh' row of the Private Car grid and of the new two-wheeler grid to these two groups ...
UP_ALL = "UP-WEST,{p}UP-EAST,{p}LUCKNOW,{p}KANPUR,{p}VARANASI,{p}ALLAHABAD"      # ... and the one of the two-wheeler 1+1 / SAOD / STP grid to these six
_TW_NAMES = {"andamannicobar": "ANDAMAN&NICOBAR", "bhubaneshwarcuttack": "BHUBANESHWAR_&_CUTTAK", "chhattisgarh": "CHATTISGARH", "nashik": "Nashik", "vapi": "Vapi", "vishakapattnam": "VISAKHAPATNAM"}
GROUP_NAME_EXCEPTIONS = {                        # label_key of the grid's cluster -> the portal's group name after the prefix (everything else: capitals, spaces -> '_')
    "cv": {"andhrapradesh": "ANDHRA_PRADESH", "arunachalpradesh": "ARUNACHAL_PRADESH", "bhubaneshwar": "BHUBANESWAR", "chhattisgarh": "CHATTISGARH", "himachalpradesh": "HIMACHAL_PRADESH",
           "jammuandkashmir": "JAMMU_AND_KASHMIR", "madhyapradesh": "MADHYA_PRADESH", "nashik": "Nashik", "tamilnadu": "TAMIL_NADU", "vapi": "Vapi", "vishakapattnam": "VISAKHAPATNAM",
           "westbengal": "WEST_BENGAL"},
    "pc": {"chhattisgarh": "CHATTISGARH", "nasik": "Nashik", "vishakapattnam": "VISAKHAPATNAM", "vapi": "Vapi", "uttarpradesh": UP_TWO},
    "tw": dict(_TW_NAMES, uttarpradesh=UP_ALL),
    "tw15": dict(_TW_NAMES, uttarpradesh=UP_TWO),
}

FUELS_ALL = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]
FUELS_NON_EV = ["Petrol", "Diesel", "CNG", "LPG"]
FUELS_NON_DIESEL = ["Petrol", "CNG", "LPG"]
FUELS_TW = ["Petrol", "Electric"]

# fixed T&C texts of the user's uploads (add_tnc is part of the key; the portal matches on them).  They are the user's wording of CV NOTES 4, 13 and 14; the run warns when the note is gone.
TNC_HAZARD = "Hazardous segment - such as milk tanker, water tanker, chemical tanker is declined"
TNC_BUS = "Contractor owned buses not to source. Also <=12 Seater vehicle will be consider in School Cab /Van NILL PO"
TNC_STAFF = "Staff Bus"
TNC_TAXI = "OLA & UBER/ TOURIST TAXI, Self driven Rental vehicles is declined in Taxi"
TNC_MISCD = "EX CRANES"                          # the segment 'MIsc D CE (Excluding CRANES)'
TAXI_SEATS = 7                                   # CV NOTES 13: 'PCV TAXI refers to upto 7 seater'
TNC_MULTI_YEAR = "Applicable for {}"             # 'Bike Comp (1+1)/(2+2)/(3+3)' -> sub_product 1+1, add_tnc 'Applicable for 2+2,3+3'

# the make master's single-make names for the makes a CV cell can name (the master's spelling; check_names flags a name it lacks)
MAKE_NAME = {"TATA": "TATA", "MAHINDRA": "Mahindra", "MARUTI": "Maruti", "ASHOK": "Ashok", "EICHER": "EICHER", "BAJAJ": "BAJAJ", "PIAGGIO": "PIAGGIO", "TVS": "TVS", "CITROEN": "CITROEN",
             "HYUNDAI": "Hyundai", "TATAACE": "ICICI_CV_TATAACE"}
# the user's own ICICI groups: written even while the make master export in master\ does not have them (check_names flags them until a newer export or the master API brings them in)
OWN_MAKE_GROUPS = frozenset({"TATAACE"})
TW_MAKES = {"hmc": ("HERO", "Hero MotoCorp"), "hmsi": ("HONDA", "Honda"), "tvs": ("TVS", "TVS"), "suzuki": ("SUZUKI", "Suzuki"), "yamaha": ("YAMAHA", "Yamaha"), "re": ("ROYAL", "Royal Enfield")}
TW_EV_SHEET = "ev"                               # the EV sheet: Electric, all makes (TW_ALL), class NA
TW_ALL = "TW_ALL"

# Standing notes: texts that need no action (the rule is inside the grid's cells, the portal's groups handle it, or it is information for the sales team).  Matching ignores capitals and punctuation;
# a changed NUMBER or word makes the note new and it is flagged.
STANDING_NOTES = [
    # CV NOTES
    "Wherever the commission is mentioned as 0%/Decline, there would be no amount released",
    "Short period tractor policy will be at 0% commission",
    "Any segment not mentioned in the grid will be at 0% commission",
    "Any segment not mentioned in the grid will be evaluated separately for specific locations",
    "Strategic Fleet calls to be taken on case to case basis",
    "For Payout applicable for AOTP policies, please refer to sheet",
    "For Broking channel, if segment level call is in RTO mapped to EMG location",
    "Current PO is analyzed and approved basis running(Current) discount, any change in discount will lead to change in PO",
    "School Bus and Staff Bus refers to carrying capacity not seating capacity",       # note 4: the whole note (staff bus under 18, contractor owned buses, 12 seaters) is the T&C text of the bus rows
    "Hazardous segment - such as milk tanker, water tanker, chemical tanker is declined",      # note 14: the T&C text of the Tanker rows
    "Notes.", "Description", "Applied filters",       # the footer of a Power BI export in the November CV notes sheet
    # TW NOTES
    "New TW grid represents the maximum permissible levels",
    "Grid is evaluated basis current system discount",
    "Min expceted CPA attachment",
    "TW Grid for 1+1,2+2,3+3, SAOD, AOTP is applicable for all makes and all fuel types",
    "Team needs to exercise caution for cohorts wherein doability is linked to only certain district /RTOs",
    "For EV New (1+5) grid, there is no differentiation in bikes and scooters",
    "Bike OD discount to be zero, for deviation, please check with RUW",
    "Min expceted CPA attachment is 80%",
    "IMID level deviation call will be considered with business commitment",
    "For multi year TW Comprehensive, same grid will be applicable as single year TW Comprehensive",
    "For multi year TW SAOD, same grid will be applicable as single year TW SAOD",
    "For 1+5 & 5+5 TW, New TW grid will be applicable",
]
# why a standing note that states a number or a limit needs no action (shown in the review sheet 'Notes read'; tests/icici_tests.py refuses such a phrase without a reason here).  'Scooter discount
# upto 30%' used to sit in the list above while the user applied it as a discount band by hand: it is a rule now (apply_scooter_discount).
STANDING_WHY = {
    "Wherever the commission is mentioned as 0%/Decline, there would be no amount released": "the cells carry the 0% itself",
    "Short period tractor policy will be at 0% commission": "short-period tractor policies have no card of their own",
    "Any segment not mentioned in the grid will be at 0% commission": "no row is written for a segment the grid does not list",
    "Bike OD discount to be zero, for deviation, please check with RUW": "the user, 30 Nov 2026: bikes keep the full discount band",
    "Min expceted CPA attachment is 80%": "a business target: no upload column holds a CPA attachment",
    "TW Grid for 1+1,2+2,3+3, SAOD, AOTP is applicable for all makes and all fuel types": "carried by sub_product and the T&C of the column; all makes and both fuels are written",
    "For EV New (1+5) grid, there is no differentiation in bikes and scooters": "the EV rows are all makes with class NA",
    "For 1+5 & 5+5 TW, New TW grid will be applicable": "the new Two-Wheeler grid is the source of the 1+5 rows",
}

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

# 'OTHERS:0%' means everything the cell's other clauses leave out is declined.  The user's October upload has NO zero card for it (a decline by absence; a Council Call row the user adds by hand
# for that scope would collide with one), while a plain 'No Biz' / '0%' cell and a named 'NEW:0%' do have one.  False = leave the OTHERS:0% cards out (they are listed in the sheet 'Not written');
# True = write them.
WRITE_OTHERS_ZERO = False

# The Council Call entries of the CV grid are written into the upload, every such row flagged (the user, 30 Nov 2026; it replaces the choice of 4 Nov 2026, "listed only").  False = list them only.
WRITE_COUNCIL_CALLS = True

# every row takes the from_date typed for the run (the user's uploads carry one date)
KEEP_REF_DATES = False

OUTPUT_FOLDER = "icici"              # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="icici", script="icici")


# %% ---------------------------------------------------------------- READING THE WORKBOOKS
def _text(v):
    return "" if v is None else str(v).replace("\xa0", " ").replace("​", "").strip()


def norm(v):
    """A cell as one line of text: no line breaks, no double spaces, no non-breaking spaces."""
    return re.sub(r"\s+", " ", _text(v)).strip()


def label_key(s):
    """A label without spaces, punctuation and capitals: 'NCB Status' and 'ncb  status' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def hkey(s):
    """A header without spaces and capitals but WITH its signs ('MHCV >40T Tipper/ Dumper' -> 'mhcv>40ttipper/dumper'): the signs say which band a column is."""
    return re.sub(r"\s+", "", _text(s).lower())


def num(v):
    """A cell as a float, or None when it is not a plain number (blank, 'No Biz', text)."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*%?\s*", _text(v))
    return float(m.group(1)) if m else None


def round_half_up(x, places=RATE_DECIMALS):
    q = 10 ** places
    return math.floor(float(x) * q + 0.5 + 1e-9) / q


def read_workbook(path):
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def hidden_sheets(wb):
    return {ws.title for ws in wb.worksheets if ws.sheet_state != "visible"}


def col_letter(c):
    from openpyxl.utils import get_column_letter
    return get_column_letter(c)


def twin_groups(columns):
    """`columns` = [(0-based column, the key that says what the column holds)].  Columns that hold the same thing (the SAME heading twice: a new column beside the old one) -> {column: the columns
    of its group} for every column that has a twin.  Which twin is this month's is not in the grid; the user's answer (12 Nov 2026) is the LOWEST payin of them: the rows of every twin are written
    and settle_duplicates keeps the lowest of each entry and lists it in 'Lowest rate chosen'."""
    by = {}
    for j, key in columns:
        by.setdefault(key, []).append(j)
    return {j: tuple(js) for js in by.values() if len(js) > 1 for j in js}


def blank_cell(v):
    return v is None or (isinstance(v, str) and not v.strip())


def twin_blank(vals, twins, c):
    """True when the cell of column c is blank and another column of its twin group has something in this row: a blank is no payin, so it must not become a zero card that wins as the lowest"""
    group = twins.get(c)
    return bool(group) and blank_cell(vals.get(c)) and any(not blank_cell(vals.get(o)) for o in group if o != c)


def sheet_values(wb, name):
    """the rows of a sheet as lists of values (a chart sheet or an unreadable sheet has none)"""
    try:
        return [list(r) for r in wb[name].iter_rows(values_only=True)]
    except Exception:
        return []


def clean_cluster(v):
    """a cluster name as the grid writes it, without the footnote stars ('Himachal Pradesh**')"""
    return norm(re.sub(r"\*+", "", _text(v)))


def group_name(family, cluster):
    """The portal's RTO group of a cluster in the user's uploads (family cv / pc / tw): prefix + the name in capitals with '_' for spaces, a few spelled as the user's groups are
    (GROUP_NAME_EXCEPTIONS).  Used for GRID_RTO_NAMES=group and for the comparison with an earlier upload; the CSV itself carries the cluster name."""
    prefix = GROUP_PREFIX[family]
    c = norm(re.sub(r"\(.*?\)", "", clean_cluster(cluster)))          # 'VAPI( Incl Diu, Daman, silvassa & Valsad)' is the group Vapi
    special = GROUP_NAME_EXCEPTIONS[family].get(label_key(c))
    if special:
        return prefix + special.replace("{p}", prefix)
    return prefix + re.sub(r"\s+", "_", c.upper())


# ---------------------------------------------------------------------------------------------------------------------------------- the CV segments
def _kg(t):
    return round(float(t) * 1000 + 0.01, 2)


def _seg(key, product, cls, family, cc=(0, CC_OPEN_END), sc=SC_RANGE, fuels=None, age=None, tag="", text="", split=True, tag_always=False):
    """tag_always: the segment's New / Old tag stays on every row of the segment, also on a row with an age band (the user's SCV rows: 'Old' with 1-3.01); for the other segments the tag is
    written only when the row's age is exactly the new (0-1) or the old (1-99) range"""
    return dict(key=key, product=product, cls=cls, family=family, cc=cc, sc=sc, fuels=list(fuels or FUELS_ALL), age=age, tag=tag, text=text, split=split, tag_always=tag_always)


GCV_CLASS = {"tanker": "Tanker", "tipper": "Dumper Tipper", "tipper/dumper": "Dumper Tipper", "dumper": "Dumper Tipper", "truck": "Truck", "trailer": "Trailer"}


def classify_segment(header):
    """The CV segment a matrix column stands for (None for a column this script does not know).  Found by the WORDS and signs of the header, tonnages and seat bands are read from it, so a
    renamed band ('MHCV 12-18T') or a new spelling ('PCV 3W Petrol/CNG New' for 'Non-Diesel New') still lands in the right segment.  `split` = the cell may be split NEW / OLD."""
    h = hkey(header)
    if not h:
        return None
    m = re.match(r"^gcv3w(new|old)$", h)
    if m:
        new = m.group(1) == "new"
        return _seg(f"gcv3w_{m.group(1)}", "GCV 3W", "Goods Carrying Rickshaw", "gcv3w", fuels=FUELS_NON_EV, age=(0, 1) if new else (1, AGE_OPEN_END), tag="New" if new else "Old", split=False)
    if re.match(r"^gcv3w(electric|ev)$", h):
        return _seg("gcv3w_ev", "GCV 3W", "Goods Carrying Rickshaw", "gcv3w", fuels=["Electric"])
    m = re.match(r"^scv(<|>=|>)(\d+)gvw(new|old)$", h)
    if m:
        n, new = float(m.group(2)), m.group(3) == "new"
        cc = (0, n) if m.group(1) == "<" else (n, _kg(3.5))
        return _seg(f"scv{m.group(1)}{m.group(2)}_{m.group(3)}", "GCV 4W", "NA", "gcv4w", cc=cc, age=(0, 1) if new else (1, AGE_OPEN_END), tag="New" if new else "Old", split=False, tag_always=True)
    m = re.match(r"^lcv(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)t$", h)
    if m:
        return _seg(f"lcv{m.group(1)}-{m.group(2)}", "GCV 4W", "NA", "gcv4w", cc=(_kg(m.group(1)), _kg(m.group(2))))
    m = re.match(r"^mhcv(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)t(tanker|tipper/?dumper|tipper|dumper|truck|trailer)$", h)
    if m:
        cls = GCV_CLASS[m.group(3)]
        return _seg(f"mhcv{m.group(1)}-{m.group(2)}_{cls}", "GCV 4W", cls, "gcv4w", cc=(_kg(m.group(1)), _kg(m.group(2))), text=TNC_HAZARD if cls == "Tanker" else "")
    m = re.match(r"^mhcv>(\d+(?:\.\d+)?)t(tanker|tipper/?dumper|tipper|dumper|truck|trailer)$", h)
    if m:
        cls = GCV_CLASS[m.group(2)]
        return _seg(f"mhcv>{m.group(1)}_{cls}", "GCV 4W", cls, "gcv4w", cc=(_kg(m.group(1)), CC_OPEN_END), text=TNC_HAZARD if cls == "Tanker" else "")
    if re.match(r"^misc-?dce", h):
        return _seg("miscd_ce", "MISCD", "MISCD-Others", "miscd", text=TNC_MISCD)
    m = re.match(r"^tractor(new|old)$", h)
    if m:
        new = m.group(1) == "new"
        return _seg(f"tractor_{m.group(1)}", "MISCD", "MISCD-Tractor", "miscd", age=(0, 1) if new else (1, AGE_OPEN_END), tag="New" if new else "Old", split=False)
    m = re.match(r"^pcv3w(?:non-diesel|petrol/cng|nondiesel)(new|old)$", h)
    if m:
        new = m.group(1) == "new"
        return _seg(f"pcv3w_nd_{m.group(1)}", "PCV 3W", "Passenger Carrying Rickshaw", "pcv3w", fuels=FUELS_NON_DIESEL, age=(0, 1) if new else (1, AGE_OPEN_END), tag="New" if new else "Old", split=False)
    if re.match(r"^pcv3wothers\(diesel\)$|^pcv3wdiesel$", h):
        return _seg("pcv3w_diesel", "PCV 3W", "Passenger Carrying Rickshaw", "pcv3w", fuels=["Diesel"])
    if re.match(r"^pcv3w(electric|ev)$", h):
        return _seg("pcv3w_ev", "PCV 3W", "Passenger Carrying Rickshaw", "pcv3w", fuels=["Electric"])
    m = re.match(r"^(school|staff)bus(<18|18-36|>36|>18)$", h)
    if m:
        school = m.group(1) == "school"
        sc = {"<18": (0, 18.01), "18-36": (18.01, 36.01), ">36": (36.01, SC_RANGE[1]), ">18": (18.01, SC_RANGE[1])}[m.group(2)]
        return _seg(f"{m.group(1)}bus{m.group(2)}", "PCV 4W", "School Bus" if school else "Other Bus", "bus", sc=sc, text=TNC_BUS if school else f"{TNC_STAFF},{TNC_BUS}")
    if re.match(r"^pcvtaxi_?(electric|ev)$", h):
        return _seg("taxi_ev", "PCV 4W", "Taxi", "taxi", sc=(0, TAXI_SEATS), fuels=["Electric"], text=TNC_TAXI)
    m = re.match(r"^pcvtaxi(<=|>)(\d+)cc$", h)
    if m:
        cc = (0, float(m.group(2)) + 0.01) if m.group(1) == "<=" else (float(m.group(2)) + 0.01, CC_OPEN_END)
        return _seg(f"taxi{m.group(1)}{m.group(2)}", "PCV 4W", "Taxi", "taxi", cc=cc, sc=(0, TAXI_SEATS), fuels=FUELS_NON_EV, text=TNC_TAXI)
    if re.match(r"^pcv\(?2w\)?$", h):
        return _seg("pcv2w", "PCV 2W", "PCV 2W", "pcv2w")
    return None


# ---------------------------------------------------------------------------------------------------------------------------------- the cell grammar
AGE_RX = re.compile(r"(?P<op>>=|<=|>|<)?\s*(?P<a>\d+(?:\.\d+)?)\s*(?:(?P<plus>\+)|\s*(?:-|to)\s*(?P<b>\d+(?:\.\d+)?))?\s*(?:yrs?|years?)\b", re.I)
MAKE_ALIASES = {      # label of a make word in a cell (letters, digits and & only) -> the token it stands for
    "tata": "TATA", "tatamotors": "TATA", "m&m": "MAHINDRA", "mm": "MAHINDRA", "mahindra": "MAHINDRA", "maruti": "MARUTI", "marutisuzuki": "MARUTI",
    "al": "ASHOK", "ashok": "ASHOK", "ashokleyland": "ASHOK", "eicher": "EICHER", "bajaj": "BAJAJ", "piaggio": "PIAGGIO", "piaggao": "PIAGGIO", "tvs": "TVS",
    "citroen": "CITROEN", "hyundai": "HYUNDAI", "omni": "OMNI", "magic": "MAGIC", "eeco": "EECO", "ecco": "EECO", "force": "FORCE", "sumo": "SUMO", "tataace": "TATAACE",
}
BODY_WORDS = {        # vehicle-type words that no make group can carry: they travel in add_tnc ('CRANES,ACE,ESCORTS' / 'EX:CRANES,ACE,ESCORTS')
    "ace": "ACE", "escorts": "ESCORTS", "cranes": "CRANES", "crane": "CRANES", "jcb": "JCB", "fueltanker": "Fuel Tanker", "bulker": "Bulker", "backhoeloader": "Backhoe Loader",
    "drillingrig": "Drilling Rig", "mobileplant": "Mobile Plant", "transitmixer": "Transit Mixer", "concretemixer": "Concrete Mixer",
}
REGION_WORDS = {"kashmir": "KASHMIR", "jammu": "JAMMU", "delhi": "DELHI", "ncr": "NCR"}      # parts of a cluster that no RTO list names as a district
POLICY_WORDS = {"comp": "COMP", "aotp": "AOTP"}
ZD_WORDS = {"zd": "YES", "nzd": "NO"}
SUBCLUSTER_RX = re.compile(r"[a-z]{2,3}\d(?:-[a-z]+)?")      # HP1, HR2, GJ1, WB2, JK1, UP1-WEST


def wlabel(s):
    """a word of a cell: letters, digits and & only, lower case"""
    return re.sub(r"[^a-z0-9&]+", "", _text(s).lower())


def age_interval(op, a, plus, b):
    """The portal band of a grid age label (the convention of the Shriram scripts, found again in the user's ICICI upload): 'a-b yrs' = the a-th to the b-th year of life = (a-1)+0.01 .. b+0.01
    (year 1 starts at 1: a new vehicle, age 0-1, is the NEW case), 'a+ yrs' = a+0.01 .. 99, '>=n yrs' = (n-1)+0.01 .. 99, '<=n yrs' = 0 .. n+0.01."""
    a = float(a)
    lo_of = lambda n: 0.0 if n <= 0 else (1.0 if n <= 1 else round(n - 1 + 0.01, 2))
    if b is not None:
        return lo_of(a), round(float(b) + 0.01, 2)
    if plus:
        return round(a + 0.01, 2), float(AGE_OPEN_END)
    if op == ">=":
        return lo_of(a), float(AGE_OPEN_END)
    if op == "<=":
        return 0.0, round(a + 0.01, 2)
    if op == ">":
        return round(a + 0.01, 2), float(AGE_OPEN_END)
    if op == "<":
        return 0.0, a
    return lo_of(a), round(a + 0.01, 2)


def split_clauses(text):
    """a cell's text -> clause strings.  Commas separate clauses; a '%' followed by '|' is a typo for a comma ('JK1|<=10 yrs:28% |OTHERS:0%')."""
    t = re.sub(r"\s+", " ", _text(text))
    t = re.sub(r"%\s*\|", "%,", t)
    return [c.strip() for c in t.split(",") if c.strip()]


RATE_END = re.compile(r"^(?P<head>.*?)\s*(?:[:\-]\s*|\s+)?(?P<rate>\d+(?:\.\d+)?)\s*%\s*$")


def parse_clause(c):
    """'OLD|TATA|AL:12%' -> (['OLD', 'TATA', 'AL'], 12.0); 'CC' -> (['CC'], None); 'AOTP15%' -> (['AOTP'], 15.0); 'COMP|NEW|ZD-20%' -> (['COMP', 'NEW', 'ZD'], 20.0)"""
    m = RATE_END.match(c)
    if not m:
        return [t.strip() for t in re.split(r"[|:]", c) if t.strip()], None
    head = m.group("head").strip(" :|-")
    return [t.strip() for t in re.split(r"[|:]", head) if t.strip()], float(m.group("rate"))


def split_glued(tok):
    """'M&M>=4 yrs' -> ['M&M', '>=4 yrs'] (a make glued to an age)"""
    m = AGE_RX.search(tok)
    if not m or (m.start() == 0 and m.end() == len(tok.strip())):
        return [tok]
    out = [x for x in (tok[:m.start()].strip(), tok[m.start():m.end()].strip(), tok[m.end():].strip()) if x]
    return out


def classify_word(tok, places):
    """(kind, value) of one word of a cell; kind in policy / txn / age / zd / cc / others / make / body / loc / unknown.  `places` = the place vocabulary {wlabel: NAME} of the workbook."""
    k = wlabel(tok)
    if k in POLICY_WORDS:
        return "policy", POLICY_WORDS[k]
    if k in ("new", "old"):
        return "txn", k.upper()
    if k in ("newold", "oldnew"):
        return "txn", "ALL"
    if k in ZD_WORDS:
        return "zd", ZD_WORDS[k]
    plain = zd_plain(tok).strip().lower()                                         # every spelling of zero dep (the user, 2 Dec 2026): 'with ZD', 'Without Zero Dep', 'Nil Depth' ...
    if ZD_BOTH_RX.fullmatch(plain):
        return "zd", "BOTH"                                                       # 'with and without ZD': one row each
    m = re.fullmatch(r"(?:(?:(without|non)[\s\-]*)|with\s+|only\s+)?nil\s*dep(?:\s+cases)?(?:\s+only)?", plain)
    if m:
        return "zd", ("NO" if m.group(1) else "YES")
    if k == "cc":
        return "cc", None
    if k in ("others", "other"):
        return "others", None
    m = AGE_RX.fullmatch(tok.strip())
    if m:
        return "age", age_interval(m.group("op"), m.group("a"), m.group("plus"), m.group("b"))
    if k in MAKE_ALIASES:
        return "make", MAKE_ALIASES[k]
    if k in BODY_WORDS:
        return "body", BODY_WORDS[k]
    if k in places:
        return "loc", places[k]
    if k in REGION_WORDS:
        return "loc", REGION_WORDS[k]
    if SUBCLUSTER_RX.fullmatch(re.sub(r"[^a-z0-9-]+", "", tok.lower())):
        return "loc", re.sub(r"\s+", "", tok).upper()
    return "unknown", tok.strip()


# ---- sets over a discrete dimension (makes, places, body words, zero dep, policy): ALL, ("in", {...}) or ("not", {...})
ALL = ("all", frozenset())


def s_in(items):
    return ("in", frozenset(items))


def s_and(a, b):
    if a == ALL:
        return b
    if b == ALL:
        return a
    (ka, sa), (kb, sb) = a, b
    if ka == "in" and kb == "in":
        return ("in", sa & sb)
    if ka == "in":
        return ("in", sa - sb)
    if kb == "in":
        return ("in", sb - sa)
    return ("not", sa | sb)


def s_neg(a):
    if a == ALL:
        return ("in", frozenset())
    k, s = a
    return ("not", s) if k == "in" else ("in", s)


def s_empty(a):
    return a[0] == "in" and not a[1]


# ---- age: a list of disjoint [lo, hi) intervals
def a_and(a, b):
    out = []
    for lo1, hi1 in a:
        for lo2, hi2 in b:
            lo, hi = max(lo1, lo2), min(hi1, hi2)
            if hi > lo + 1e-9:
                out.append((lo, hi))
    return sorted(out)


def a_union(items):
    """the union of age bands as disjoint, sorted intervals"""
    out = []
    for lo, hi in sorted(items):
        if out and lo <= out[-1][1] + 1e-9:
            out[-1] = (out[-1][0], max(out[-1][1], hi))
        else:
            out.append((lo, hi))
    return out


def a_neg(a, universe=((0.0, float(AGE_OPEN_END)),)):
    cur = list(universe)
    for lo2, hi2 in sorted(a):
        nxt = []
        for lo, hi in cur:
            if hi2 <= lo or lo2 >= hi:
                nxt.append((lo, hi))
                continue
            if lo2 > lo:
                nxt.append((lo, lo2))
            if hi2 < hi:
                nxt.append((hi2, hi))
        cur = nxt
    return [(lo, hi) for lo, hi in cur if hi > lo + 1e-9]


# ---- boxes: the conditions of a clause in (policy, zero dep, place, body, make, age).  Subtracting goes through the dimensions in this order, age LAST, so that a make set keeps one row per age band
# (the user's own partition: 'everything but CRANES / ACE / ESCORTS' for all ages + 'CRANES / ACE / ESCORTS' above 10 years).
DIMS = ("pol", "zd", "locs", "body", "makes", "age")


def full_box():
    return {"pol": ALL, "zd": ALL, "locs": ALL, "body": ALL, "makes": ALL, "age": [(0.0, float(AGE_OPEN_END))]}


def b_and(a, b):
    return {d: (a_and(a[d], b[d]) if d == "age" else s_and(a[d], b[d])) for d in DIMS}


def b_empty(b):
    return not b["age"] or any(s_empty(b[d]) for d in DIMS if d != "age")


def b_sub(a, b):
    """a minus b, as disjoint boxes (a itself, whole, when they do not overlap)"""
    if b_empty(b_and(a, b)):
        return [a]
    pieces, prefix = [], dict(a)
    for d in DIMS:
        if d == "age":
            rest, inter = a_and(prefix["age"], a_neg(b["age"])), a_and(prefix["age"], b["age"])
            keep = bool(rest)
        else:
            rest, inter = s_and(prefix[d], s_neg(b[d])), s_and(prefix[d], b[d])
            keep = not s_empty(rest)
        if keep:
            piece = dict(prefix)
            piece[d] = rest
            if not b_empty(piece):
                pieces.append(piece)
        prefix = dict(prefix)
        prefix[d] = inter
        if b_empty(prefix):
            break
    return pieces


def parse_cell(text, places):
    """-> dict(clauses = [dict(box, rate, others, raw)], unknown = [words nobody knows], cc = True when the cell names the council call, order = {word: position})
    A clause's box takes every dimension its words name; OTHERS is resolved by `regions`."""
    clauses, unknown, cc, order = [], [], False, {}
    for raw in split_clauses(text):
        toks, rate = parse_clause(raw)
        toks = [x for t in toks for x in split_glued(t)]
        box, others, is_cc = full_box(), False, False
        found = {"policy": [], "zd": [], "make": [], "body": [], "loc": [], "txn": [], "age": []}
        for t in toks:
            kind, val = classify_word(t, places)
            if kind in found:
                found[kind].append(val)
            elif kind == "cc":
                is_cc = True
            elif kind == "others":
                others = True
            else:
                unknown.append(val)
            if kind in ("make", "body", "loc"):
                order.setdefault(val, len(order))
        # words of one kind inside a clause are alternatives (TATA|M&M, 1-3 years|6-10 years); the kinds are conditions that all hold (OLD|TATA|1-3 yrs)
        txns = [v for v in found["txn"] if v != "ALL"]
        if txns and len(set(txns)) == 1:
            box["age"] = a_and(box["age"], [(0.0, 1.0)] if txns[0] == "NEW" else [(1.0, float(AGE_OPEN_END))])
        if found["age"]:
            box["age"] = a_and(box["age"], a_union(found["age"]))
        for dim, kind in (("pol", "policy"), ("zd", "zd"), ("makes", "make"), ("body", "body"), ("locs", "loc")):
            if found[kind]:
                box[dim] = s_in(found[kind])
        cc = cc or is_cc
        if rate is None:
            if not is_cc:
                unknown.append(raw)
            continue
        clauses.append(dict(box=box, rate=rate, others=others, raw=raw))
    return dict(clauses=clauses, unknown=unknown, cc=cc, order=order)


def regions(parsed, base, pol, skipped=None, minus=()):
    """The regions (box, rate, clause text) one policy ('COMP' / 'AOTP') gets from a parsed cell inside the segment's base box.  A clause tagged with the other policy does not apply; for AOTP,
    when no clause is tagged AOTP the comprehensive clauses are used (the STP payout of a segment the AOTP matrix does not list is the comprehensive payout - CV NOTES, note 9).
    OTHERS = the clause's own conditions inside the base box minus every named clause of the cell and minus the boxes of `minus` (what the Council Call entries written for the cell take).
    `skipped` collects the OTHERS:0% regions that are not written (WRITE_OTHERS_ZERO)."""
    skipped = skipped if skipped is not None else []
    tag = lambda c: c["box"]["pol"]
    if pol == "AOTP" and not any(tag(c) == s_in(["AOTP"]) for c in parsed["clauses"]):
        use = list(parsed["clauses"])
    else:
        use = [c for c in parsed["clauses"] if tag(c) in (ALL, s_in([pol]))]
    use = [dict(c, box=dict(c["box"], pol=ALL)) for c in use]
    named = [c for c in use if not c["others"]]
    declines = [c for c in named if c["rate"] == 0]
    out = []
    for c in use:
        region = [b_and(c["box"], base)]
        if c["others"]:
            for taken in [n["box"] for n in named] + list(minus):
                region = [p for r in region for p in b_sub(r, taken)]
            if c["rate"] == 0 and not WRITE_OTHERS_ZERO:
                skipped.extend((r, c["raw"]) for r in region if not b_empty(r))
                continue
        elif c["rate"] != 0:
            # a 0% clause is a decline: what it declines is taken out of the other clauses too ('Omni|Magic|Eeco:0%' -> the other rows are 'all taxi makes except Omni, Magic, Eeco')
            cut = region
            for d in declines:
                cut = [p for r in cut for p in b_sub(r, d["box"])]
            region = cut or region                       # a rate inside a wider 0% clause stays: the clause that names it is the more specific one
        out.extend((r, c["rate"], c["raw"]) for r in region if not b_empty(r))
    # a region that lies wholly inside another region of the same rate is a duplicate ('OLD|TATA|>=6 yrs:20%' inside 'OLD|1-3yrs|>=6 yrs:20%' for all makes)
    keep = []
    for i, (r, rate, raw) in enumerate(out):
        if any(j != i and rate == out[j][1] and not b_sub(r, out[j][0]) and (b_sub(out[j][0], r) or j < i) for j in range(len(out))):
            continue
        keep.append((r, rate, raw))
    return keep


EXCEL_ERROR = re.compile(r"#(?:REF!|N/A|VALUE!|NAME\?|DIV/0!|NULL!|NUM!)", re.I)


def cell_value(v, unit="percent"):
    """(kind, payload) of a CV matrix cell: ('num', percent) / ('zero', 0) for No Biz or a blank / ('text', str) / ('error', str) for an Excel error.
    `unit` is the unit of the matrix's plain numbers ('fraction': 0.6 means 60%; a text with a % sign always means percent)."""
    if v is None or (isinstance(v, str) and not v.replace(" ", " ").strip()):
        return "zero", 0.0
    if isinstance(v, bool):
        return "error", str(v)
    if isinstance(v, (int, float)):
        return "num", float(v) * (100 if unit == "fraction" else 1)
    s = _text(v)
    if EXCEL_ERROR.fullmatch(s):
        return "error", s
    if label_key(s) in ("nobiz", "nobusiness", "decline", "declined", "na", "nil", "d"):
        return "zero", 0.0
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(%?)", s)
    if m:
        return "num", float(m.group(1)) * (100 if unit == "fraction" and not m.group(2) else 1)
    return "text", s


# ---------------------------------------------------------------------------------------------------------------------------------- the CV workbook
class CvMatrix:
    """One matrix sheet of the CV grid: the header row, the cluster column, the segment columns (found by `classify_segment`), the columns it did not know and the cluster rows.
    `unit` = 'fraction' when every plain number of the matrix is at most 1 (0.6 = 60%), else 'percent'; a text such as '60.0%' says its unit itself."""

    twins = {}                                           # column -> the columns that carry the SAME heading (twin_groups), set by find_cv_matrices

    def __init__(self, name, rows, hdr, cluster_col, cols, unknown, kind, ignored=()):
        self.name, self.hdr, self.cluster_col, self.cols, self.unknown_cols, self.kind = name, hdr, cluster_col, cols, unknown, kind   # cols = [(column index, header text, segment)]
        self.ignored = list(ignored)                         # labelled columns that are no segment and are not used (the person's own RTO column)
        self.rows, self.bad = [], []                         # rows = (excel row, cluster, {column index: raw value}); bad = Excel rows whose cluster cell is an Excel error
        for i in range(hdr + 1, len(rows)):
            r = rows[i]
            raw = r[cluster_col] if cluster_col < len(r) else None
            cl = "" if isinstance(raw, str) and EXCEL_ERROR.fullmatch(raw.strip()) else clean_cluster(raw)
            has_values = any((c < len(r) and r[c] is not None) for c, _, _ in cols)
            if not cl:
                if isinstance(raw, str) and EXCEL_ERROR.fullmatch(raw.strip()) and has_values:
                    self.bad.append(i + 1)
                continue                                     # a blank row inside the matrix does not end it: the text row under the table does
            if not has_values:
                if self.rows:
                    break                                    # the first text row under the table
                continue
            self.rows.append((i + 1, cl, {c: r[c] for c, _, _ in cols if c < len(r)}))
        nums = [float(v) for _, _, vals in self.rows for v in vals.values() if isinstance(v, (int, float)) and not isinstance(v, bool)]
        self.unit = "fraction" if nums and max(nums) <= 1.0 + 1e-9 else "percent"


def pick_cluster_column(rows, hdr, first, name_hint=""):
    """The column that holds the cluster names: of the labelled header cells left of the first segment, the one whose header says cluster / segment and whose values are text - not an 'RTO'
    column (the person's own RTO group names) and not a column of numbers.  -> (column, [labelled columns that are not used])"""
    cands = [j for j, h in enumerate(rows[hdr][:first]) if isinstance(h, str) and h.strip()]
    if not cands:
        return 0, []

    def score(j):
        h = hkey(rows[hdr][j])
        vals = [r[j] for r in rows[hdr + 1:hdr + 40] if j < len(r) and r[j] is not None]
        text = sum(1 for v in vals if isinstance(v, str) and not re.fullmatch(r"[\d.\s]+", v)) / max(len(vals), 1)
        sc = (3 if "cluster" in h else 0) + (2 if "segment" in h else 0) + (-6 if working_header(rows[hdr][j]) else 0) + (-5 if text < 0.5 else 0)
        return (sc, -j)
    best = max(cands, key=score)
    return best, [(j, norm(rows[hdr][j])) for j in cands if j != best]


def find_cv_matrices(wb, skip=()):
    """Every visible sheet that holds a CV segment matrix, best first: a header row with at least six cells that are known segments.  -> [CvMatrix]"""
    found = []
    for name in wb.sheetnames:
        if name in skip or wb[name].sheet_state != "visible":
            continue
        rows = sheet_values(wb, name)
        best = None
        for i, r in enumerate(rows[:HEADER_SCAN_ROWS]):
            hits = [(j, norm(h), classify_segment(h)) for j, h in enumerate(r) if isinstance(h, str) and h.strip()]
            hits = [x for x in hits if x[2]]
            if len(hits) >= 6 and (best is None or len(hits) > len(best[1])):
                best = (i, hits)
        if not best:
            continue
        i, hits = best
        twins = twin_groups([(j, " ".join(h.lower().split())) for j, h, _ in hits])
        first = hits[0][0]
        cluster_col, ignored = pick_cluster_column(rows, i, first)
        taken = {j for j, _, _ in hits} | {j for j, _ in ignored}
        unknown = [(j, norm(h)) for j, h in enumerate(rows[i]) if j != cluster_col and j not in taken and isinstance(h, str) and h.strip()]
        low = label_key(name)
        kind = "aotp" if ("aotp" in low or re.search(r"(^|[^a-z])tp$", name.strip().lower()) or low == "tp") and "comp" not in low else "comp"
        matrix = CvMatrix(name, rows, i, cluster_col, hits, unknown, kind, ignored)
        matrix.twins = twins
        found.append(matrix)
    found.sort(key=lambda m: (-len(m.cols), m.name))
    return found


def pick_cv_matrices(wb, ask, warnings, log=say):
    """(comprehensive matrix, third-party matrix or None).  The comprehensive one is the sheet that lists the most segments; the third-party one is the other sheet (its name says AOTP / TP)."""
    found = find_cv_matrices(wb)
    if not found:
        return None, None
    comp = next((m for m in found if m.kind == "comp"), found[0])
    others = [m for m in found if m is not comp]
    aotp = next((m for m in others if m.kind == "aotp"), others[0] if others else None)
    if len(others) > 1:
        warnings.append(f"more than one sheet holds a third-party (AOTP) matrix ({', '.join(repr(m.name) for m in others)}): '{aotp.name}' is used")
    for m in (comp, aotp):
        if m is not None:
            log(f"  CV matrix '{m.name}' ({m.kind.upper()}): {len(m.rows)} clusters x {len(m.cols)} segments, header on row {m.hdr + 1}")
    return comp, aotp


class CcEntry(dict):
    """one Council Call entry (a row of the CC sheet)"""


def read_council_calls(wb, skip=()):
    """The Council Call list (CC / COUNCIL CALL / CC Call): state, tonnage, age, transaction, make, location, policy, COA %, status, ID.  The *_raw texts keep their line breaks (one band, age or place
    per line): parse_cc_rule reads them."""
    found = find_tables(wb, {"state": ["state"], "tonnage": ["tonnage"], "age": ["age"], "txn": ["transaction"], "make": ["manufacturer"], "model": ["model"], "loc": ["rto location"],
                             "pol": ["comp tp", "comp/ tp"], "coa": ["coa", "coa %"], "status": ["council call status", "status"], "fuel": ["fuel type"], "id": ["council call id"],
                             "remark": ["remark", "remarks"]}, ("state", "tonnage", "coa"), exclude=set(skip) | hidden_sheets(wb))
    if not found:
        return None, []
    name, hdr, cols, body = found[0]
    head = sheet_values(wb, name)[hdr]
    rate_cols = [j for j, h in enumerate(head) if label_key(h) and label_key(h) == label_key(head[cols["coa"]])] or [cols["coa"]]      # the COA % heading twice: the lowest (the user's twin-column rule)
    out = []
    for k, r in enumerate(body):
        g = lambda f: norm(r[cols[f]]) if f in cols and cols[f] < len(r) and r[cols[f]] is not None else ""
        raw = lambda f: _text(r[cols[f]]) if f in cols and cols[f] < len(r) and r[cols[f]] is not None else ""
        if not g("state") and not g("tonnage"):
            continue
        rates = [round_half_up(float(r[j]) * 100 if r[j] <= 1 else float(r[j])) for j in rate_cols if j < len(r) and isinstance(r[j], (int, float)) and not isinstance(r[j], bool)]
        out.append(CcEntry(row=hdr + 2 + k, id=g("id"), state=g("state"), tonnage=g("tonnage"), age=g("age"), txn=g("txn"), make=g("make"), model=g("model"), loc=g("loc"), pol=g("pol"),
                           coa=min(rates) if rates else None, twin_rates=len(set(rates)) > 1,
                           status=g("status"), fuel=g("fuel"), remark=g("remark"), tonnage_raw=raw("tonnage"), age_raw=raw("age"), make_raw=raw("make"), loc_raw=raw("loc")))
    return name, out


def read_places(wb):
    """The place vocabulary of the CV workbook {wlabel: NAME}: the districts and sub-cluster codes of its own reference sheets (the RTO sub-cluster list, the Negative RTO list, the RTO code list and the
    Council Call locations).  A word of a cell that is none of these and no make / age / policy word is NOT a place - the cell is listed, never guessed."""
    places, subs = {}, {}

    def add(x):
        x = norm(x)
        k = wlabel(x)
        if x and len(k) > 1 and k not in ("all", "na", "other", "others", "none"):
            places.setdefault(k, x.upper())
    sources = 0
    for name in wb.sheetnames:
        if wb[name].sheet_state != "visible":
            continue
        rows = sheet_values(wb, name)[:9000]
        if not rows:
            continue
        hit = locate_table(rows, {"loc": ["rto location", "rto_city", "city"], "district": ["district"], "sub": ["rto sub cluster"], "cluster": ["rto cluster", "rto_cluster"], "seg": ["segment"],
                                  "mm": ["make model hp"]}, (), scan=25)
        if hit and len(hit[1]) >= 2 and ({"loc", "district", "sub"} & set(hit[1])):
            sources += 1
            h, cols = hit
            for r in rows[h + 1:]:
                for f in ("loc", "district", "sub"):
                    if f in cols and cols[f] < len(r) and r[cols[f]]:
                        add(r[cols[f]])
                if {"sub", "loc", "cluster"} <= set(cols) and max(cols.values()) < len(r) and r[cols["sub"]] and r[cols["loc"]]:
                    subs.setdefault((label_key(r[cols["cluster"]]), norm(r[cols["sub"]]).upper()), set()).add(norm(r[cols["loc"]]).title())
        hit = locate_table(rows, {"loc": ["rto location"], "status": ["council call status"]}, ("loc", "status"), scan=25)
        if hit:
            h, cols = hit
            for r in rows[h + 1:]:
                if cols["loc"] < len(r) and r[cols["loc"]]:
                    for part in re.split(r"[,/;]|\s{2,}", str(r[cols["loc"]])):
                        add(part)
                    for part in re.split(r"[,\s/;]+", str(r[cols["loc"]])):
                        add(part)
    return places, subs, sources


def read_negative_list(wb):
    """The Negative RTO list: rows of (segment, state, cluster, district, RTO, status).  Only rows whose current status is still negative are kept."""
    found = find_tables(wb, {"segment": ["segment"], "state": ["rto state"], "cluster": ["rto cluster"], "district": ["district"], "loc": ["rto location"], "old": ["old status", "old_status"],
                             "cur": ["current status", "current_status"]}, ("segment", "state"), exclude=hidden_sheets(wb))
    if not found:
        return None, []
    name, hdr, cols, body = found[0]
    out = []
    for r in body:
        g = lambda f: norm(r[cols[f]]) if f in cols and cols[f] < len(r) and r[cols[f]] is not None else ""
        if not g("segment") or not g("state"):
            continue
        status = g("cur") or g("old")
        if status and re.search(r"okay\s*to\s*open|open", status, re.I) and not re.search(r"negative", status, re.I):
            continue
        out.append(dict(segment=g("segment"), state=g("state"), cluster=g("cluster"), district=g("district"), rto=g("loc"), status=status))
    return name, out


def read_notes(wb, skip=()):
    """The notes of the workbook: [(sheet, row, text)].  A sheet whose name says 'notes' gives every text of it (one note per cell)."""
    out = []
    for name in wb.sheetnames:
        if name in skip or wb[name].sheet_state != "visible" or "note" not in label_key(name):
            continue
        for i, r in enumerate(sheet_values(wb, name)):
            for c in r:
                if isinstance(c, str) and len(norm(c)) >= MIN_NOTE_CHARS and label_key(c) not in ("notes", "description", "note"):
                    out.append((name, i + 1, norm(c)))
    return out


# the clusters of each state (label_key): a Council Call entry or a Negative RTO list entry names a STATE, the matrices name clusters (a city or a whole state)
STATE_CLUSTERS = {
    "gujarat": ["gujarat", "ahmedabadgandhinagar", "baroda", "rajkot", "surat", "vapi"], "maharashtra": ["maharashtra", "mumbai", "pune", "nagpur", "nashik"],
    "karnataka": ["karnataka", "bangalore", "mysore", "mangalore"], "tamilnadu": ["tamilnadu", "chennai", "coimbatore"], "andhrapradesh": ["andhrapradesh", "vijaywada", "vishakapattnam"],
    "telangana": ["telangana", "hyderabad"], "odisha": ["odisha", "bhubaneshwar", "cuttack"], "westbengal": ["westbengal", "kolkata"], "rajasthan": ["rajasthan", "jaipur"],
    "madhyapradesh": ["madhyapradesh", "indore"], "kerala": ["kerala", "cochin"], "punjab": ["punjab", "ludhiana"], "bihar": ["bihar", "patna"], "jharkhand": ["jharkhand", "ranchi"],
    "assam": ["assam", "guwahati"], "uttarakhand": ["uttarakhand", "dehradun"], "uttarpradesh": ["upeast", "upwest", "allahabad", "kanpur", "lucknow", "varanasi", "uttarpradesh"],
    "delhi": ["ncr"], "ncr": ["ncr"], "chandigarh": ["chandigarh"], "haryana": ["haryana"],
}


def cluster_in_state(cluster, state):
    """True when a matrix cluster belongs to the state a Council Call / Negative RTO entry names (spelling, spaces and the 'AND' of 'JAMMU AND KASHMIR' do not matter)"""
    c, s = label_key(cluster), label_key(state)
    if not c or not s:
        return False
    if c == s or c in STATE_CLUSTERS.get(s, ()):
        return True
    return len(s) >= 6 and (c.startswith(s[:7]) or s.startswith(c[:7]))


# ---------------------------------------------------------------------------------------------------------------------------------- the Private Car grid
PC_KINDS = [      # (kind, regex on the group title, what it is)
    ("noncb", r"non-?ncb", "SAOD and comprehensive without NCB"),
    ("used", r"usedcar", "Used car"),
    ("new", r"new.*1\+3|new\(1\+3|^new", "New (1+3, 3+3)"),
    ("saod_ncb", r"saod", "SAOD with NCB"),
    ("comp_ncb", r"comp", "Comprehensive with NCB"),
    ("stp", r"actonly|netgwp|thirdparty|tponly|^act", "Act only (STP)"),
]
FUEL_WORDS = {"petrol": "Petrol", "cng": "CNG", "diesel": "Diesel", "electric": "Electric", "ev": "Electric", "lpg": "LPG"}


class PcTable:
    twins = {}                                           # column -> the columns of the same (group, fuel) under the SAME heading (twin_groups), set by find_pc_grid

    def __init__(self, name, hdr, cluster_col, cat_col, cols, extra, rows):
        self.name, self.hdr, self.cluster_col, self.cat_col, self.cols, self.extra, self.rows = name, hdr, cluster_col, cat_col, cols, extra, rows   # cols = [(column, kind, fuel, title)]


def find_pc_grid(wb, ask, warnings, log=say):
    """The Private Car sheet: a two-row header whose lower row names fuels (Petrol / CNG / Diesel / Electric) and whose upper row holds the group titles (New (1+3, 3+3), SAOD with NCB ...).
    Returns a PcTable or None."""
    for name in wb.sheetnames:
        if wb[name].sheet_state != "visible":
            continue
        rows = sheet_values(wb, name)
        for i, r in enumerate(rows[:HEADER_SCAN_ROWS]):
            fuels = [j for j, c in enumerate(r) if isinstance(c, str) and label_key(c) in FUEL_WORDS]
            if len(fuels) < 3:
                continue
            titles = rows[i - 1] if i > 0 else r
            carried, last = {}, ""
            for j in range(len(r)):
                t = norm(titles[j]) if j < len(titles) else ""
                last = t or last
                carried[j] = last
            lab = [j for j, c in enumerate(r) if isinstance(c, str) and re.search(r"rto", c, re.I) and re.search(r"state|city|location|cluster", c, re.I)]
            cluster_col = lab[0] if lab else 1
            cat_col = next((j for j, c in enumerate(r) if isinstance(c, str) and re.search(r"categor", c, re.I)), None)
            cols, extra = [], []
            for j in range(len(r)):
                if j in (cluster_col, cat_col) or not carried[j]:
                    continue
                sub = norm(r[j]) if j < len(r) else ""
                if not sub and not any(isinstance(row[j], (int, float)) for row in rows[i + 1:i + 20] if j < len(row)):
                    continue
                title = hkey(carried[j])
                kind = next((k for k, rx, _ in PC_KINDS if re.search(rx, title)), None)
                fuel = FUEL_WORDS.get(label_key(sub), "all" if re.search(r"all", sub, re.I) else None)
                if kind and fuel:
                    cols.append((j, kind, fuel, carried[j]))
                elif sub or carried[j]:
                    extra.append((j, f"{carried[j]} / {sub}".strip(" /")))
            data = []
            for k in range(i + 1, len(rows)):
                row = rows[k]
                if not any(v not in (None, "") for v in row):
                    continue                                 # a blank row inside the table does not end it
                cl = clean_cluster(row[cluster_col]) if cluster_col < len(row) else ""
                if not cl:
                    if data:
                        break
                    continue
                if not any(isinstance(row[c], (int, float)) for c, _, _, _ in cols if c < len(row)):
                    if data:
                        break
                    continue
                data.append((k + 1, cl, norm(row[cat_col]) if cat_col is not None and cat_col < len(row) else "", {c: row[c] for c, _, _, _ in cols if c < len(row)},
                             {c: row[c] for c, _ in extra if c < len(row)}))
            if data and any(kd == "comp_ncb" for _, kd, _, _ in cols):
                log(f"  Private Car sheet '{name}': {len(data)} clusters, header on rows {i}-{i + 1}")
                table = PcTable(name, i, cluster_col, cat_col, cols, extra, data)
                table.twins = twin_groups([(j, (kd, fu)) for j, kd, fu, _ in cols])
                return table
    return None


# ---------------------------------------------------------------------------------------------------------------------------------- the Two-Wheeler grids
TW_OLD_KINDS = [("comp", r"comp"), ("saod", r"saod"), ("aotp", r"aotp|\btp\b")]


class TwOld:
    twins = {}                                           # column -> the columns under the SAME heading (twin_groups), set by find_tw_old

    def __init__(self, name, hdr, cluster_col, cols, rows):
        self.name, self.hdr, self.cluster_col, self.cols, self.rows = name, hdr, cluster_col, cols, rows       # cols = [(column, body 'BIKE' / 'SCOOTER', kind, title)]


def find_tw_old(wb, ask, warnings, log=say):
    """The two-wheeler sheet: a header row with 'Bike ...' and 'Scooter ...' columns (Comp, SAOD, AOTP) and the RTO category / location columns."""
    for name in wb.sheetnames:
        if wb[name].sheet_state != "visible":
            continue
        rows = sheet_values(wb, name)
        for i, r in enumerate(rows[:HEADER_SCAN_ROWS]):
            cols = []
            for j, c in enumerate(r):
                if not isinstance(c, str):
                    continue
                h = hkey(c)
                body = "BIKE" if h.startswith("bike") else "SCOOTER" if h.startswith("scooter") else None
                kind = next((k for k, rx in TW_OLD_KINDS if re.search(rx, h)), None)
                if body and kind:
                    cols.append((j, body, kind, norm(c)))
            if len({b for _, b, _, _ in cols}) < 2 or len(cols) < 4:
                continue
            lab = [j for j, c in enumerate(r) if isinstance(c, str) and re.search(r"rto", c, re.I) and re.search(r"location|state|cluster", c, re.I)]
            cluster_col = lab[0] if lab else 1
            data = []
            for k in range(i + 1, len(rows)):
                row = rows[k]
                if not any(v not in (None, "") for v in row):
                    continue                                 # a blank row inside the table does not end it
                cl = clean_cluster(row[cluster_col]) if cluster_col < len(row) else ""
                if not cl or not any(isinstance(row[c], (int, float)) for c, _, _, _ in cols if c < len(row)):
                    if data:
                        break
                    continue
                data.append((k + 1, cl, {c: row[c] for c, _, _, _ in cols if c < len(row)}))
            if data:
                log(f"  Two-Wheeler sheet '{name}': {len(data)} clusters x {len(cols)} columns, header on row {i + 1}")
                table = TwOld(name, i, cluster_col, cols, data)
                table.twins = twin_groups([(j, " ".join(ti.lower().split())) for j, _, _, ti in cols])
                return table
    return None


def find_tw_new(wb, ask, warnings, log=say):
    """The new two-wheeler sheets (one per OEM): every sheet with the header RTO Cluster | RTO State | Zone | Bike / Scooter | <payout column, titled with the month>.  -> [(sheet, rows, payout column header)]"""
    found = find_tables(wb, {"cluster": ["rto cluster"], "state": ["rto state"], "zone": ["zone"], "body": ["bike scooter", "bike / scooter", "bike"]}, ("cluster", "body"), exclude=hidden_sheets(wb))
    out = []
    for name, hdr, cols, body in found:
        last = max(cols.values())
        cand = [j for j in range(last + 1, last + 6) if sum(1 for r in body if j < len(r) and isinstance(r[j], (int, float))) >= max(3, len(body) // 3)]
        if not cand:
            warnings.append(f"sheet '{name}' has the new two-wheeler header but no payout column to the right of it: not read")
            continue
        if len(cand) > 1:                                  # two numeric columns right of 'Bike / Scooter'
            heads = sheet_values(wb, name)[hdr]
            texts = [" ".join(norm(heads[j] if j < len(heads) else "").lower().split()) for j in cand]
            if len(set(texts)) > 1:                        # different headings (last month's and this month's?): which one is the payout is not in the sheet
                raise GridError(f"new Two-Wheeler sheet '{name}': expected ONE payout column to the right of 'Bike / Scooter'; found {len(cand)}: "
                                f"{', '.join(col_letter(j + 1) + ' ' + repr(norm(heads[j]) if j < len(heads) else '') for j in cand)} - which of them is this month's is not in the sheet, so nothing is written")
            warnings.append(f"new Two-Wheeler sheet '{name}': the payout column '{norm(heads[cand[0]])}' is there {len(cand)} times (columns {', '.join(col_letter(j + 1) for j in cand)}): "
                            f"the LOWEST payin of them is written for each entry (listed in the sheet 'Lowest rate chosen')")
        rows = []
        for k, r in enumerate(body):
            if cols["cluster"] < len(r) and clean_cluster(r[cols["cluster"]]):
                vals = [(j, r[j] if j < len(r) else None) for j in cand]
                if len(cand) > 1 and any(not blank_cell(v) for _, v in vals):
                    vals = [(j, v) for j, v in vals if not blank_cell(v)]                   # a blank twin cell is no payin
                for j, v in vals:
                    rows.append((hdr + 2 + k, clean_cluster(r[cols["cluster"]]), norm(r[cols["body"]]), v, j))
        title = norm(sheet_values(wb, name)[hdr][cand[0]])
        out.append((name, rows, title, cand[0]))
    if out:
        log(f"  New two-wheeler sheets: {', '.join(x[0] for x in out)}")
    return out


def classify_workbook(wb):
    """What a workbook holds, by what its sheets say: a set of 'cv' / 'pc' / 'tw' / 'tw_new'"""
    roles = set()
    if find_cv_matrices(wb):
        roles.add("cv")
    sink = []
    if find_pc_grid(wb, None, sink, lambda *a, **k: None):
        roles.add("pc")
    if find_tw_old(wb, None, sink, lambda *a, **k: None):
        roles.add("tw")
    if find_tw_new(wb, None, sink, lambda *a, **k: None):
        roles.add("tw_new")
    return roles


# %% ---------------------------------------------------------------- BUILD
# the make groups of the portal's make / model master (the master's spelling; check_names flags a name it lacks)
MK_BIKE, MK_SCOOTER = "BIKEALL", "SCOOTERALL"
MK_PC = "Private_Car_ALL"
GROUP_TOKENS = {"BHARAT_BENZ": "BHARAT_BENZ", "TATA": "TATA", "ASHOK": "ASHOK", "MAHINDRA": "MAHINDRA", "EICHER": "EICHER", "MARUTI": "MARUTI", "HYUNDAI": "HYUNDAI", "CITROEN": "CITROEN",
                "PIAGGAO": "PIAGGIO", "PIAGGIO": "PIAGGIO", "BAJAJ": "BAJAJ", "TVS": "TVS", "EECO": "EECO", "OMNI": "OMNI", "MAGIC": "MAGIC", "FORCE": "FORCE", "SUMO": "SUMO"}
# family -> (the master's 'all makes' group, the pattern of its 'all makes except ...' groups, whether the makes the notes decline are left out of the default)
MAKE_FAMILIES = {
    "gcv4w": ("GCV_4W_ALL", r"GCV_4W_ALL_EX", True),
    "gcv3w": ("GCV_3W_ALL", r"GCV_3W_ALL_EX", False),
    "miscd": ("MISCD_ALL", r"MISCD_ALL_EX", True),
    "pcv3w": ("PCV_3W_ALL", r"PCV_3W_ALL_EX", False),
    "bus": ("BUS_ALL", r"BUS_ALL_EX", True),
    "taxi": ("TAXI_ALL", r"TAXI_?ALL_EX", False),
    "pcv2w": ("PCV_2W_ALL", r"PCV_2W_ALL_EX", False),
}
POSITIVE_GROUPS = {("bus", frozenset({"MAGIC", "FORCE", "SUMO"})): "BUS_MAGIC_FORCE_SUMO"}      # a make set the master has a group for
LAST_KNOWN = {"declined_makes": ("BHARAT_BENZ",), "aotp_copy": True}      # a rule whose note has gone from the grid is ASKED about, with last month's value as the first option


def group_token_set(suffix):
    """'TATA_ASHOK_BHARAT_BENZ' -> {TATA, ASHOK, BHARAT_BENZ}; None when a word of the group's name is not a make this script knows"""
    out = []
    for t in suffix.upper().replace("BHARAT_BENZ", "BHARATBENZ").split("_"):
        t = t.replace("BHARATBENZ", "BHARAT_BENZ")
        if t not in GROUP_TOKENS:
            return None
        out.append(GROUP_TOKENS[t])
    return frozenset(out)


class MakeNames:
    """Turns the makes of a CV cell into the master's names.  A set of makes -> the master's group for exactly that set, or the master's single-make names joined by commas; 'everything but these' ->
    the master's  <family>_EX_<makes>  group (found by its NAME's words, the smallest one that leaves out at least those makes and the declined ones) plus the makes it would leave out too many,
    written as extra names (the user's own form: GCV_4W_ALL_EX_BHARAT_BENZ_TATA_ASHOK_MAHINDRA,Ashok).  What the master cannot express is reported, never replaced by a lookalike."""

    def __init__(self, masters, declined):
        self.masters, self.declined = masters, frozenset(declined)
        self.lower = {k.lower(): k for k in masters.makes}
        self._ex = {}

    def single(self, token):
        n = MAKE_NAME.get(token)
        if not n:
            return None
        return self.lower.get(n.lower()) or (n if token in OWN_MAKE_GROUPS else None)

    def default(self, family):
        base, pattern, uses = MAKE_FAMILIES[family]
        if uses and self.declined:
            name = f"{base}_EX_{'_'.join(sorted(self.declined))}"
            return self.lower.get(name.lower(), name)
        return self.lower.get(base.lower(), base)

    def exclusions(self, family):
        if family in self._ex:
            return self._ex[family]
        base, pattern, uses = MAKE_FAMILIES[family]
        out = []
        for name in self.masters.makes:
            m = re.match(rf"^{pattern}(?:_(.+))?$", name, re.I)
            m2 = re.match(r"^BUS_EX_(.+)_BHARAT_BENZ$", name, re.I) if family == "bus" else None
            if m2:
                toks = group_token_set(m2.group(1))
                if toks is not None:
                    out.append((name, toks | {"BHARAT_BENZ"}))
                continue
            if not m or not m.group(1):
                continue
            toks = group_token_set(m.group(1))
            if toks is not None:
                out.append((name, toks))
        self._ex[family] = out
        return out

    def text(self, family, dom, order):
        """-> (the new_vehicle_makes text, '') or (None, why it cannot be expressed)"""
        if dom == ALL:
            return self.default(family), ""
        kind, toks = dom
        if kind == "in":
            g = POSITIVE_GROUPS.get((family, frozenset(toks)))
            if g and g.lower() in self.lower:
                return self.lower[g.lower()], ""
            names = []
            for t in sorted(toks, key=lambda x: (order.get(x, 99), x)):
                n = self.single(t)
                if not n:
                    return None, f"the make master has no group for {', '.join(sorted(toks))}"
                names.append(n)
            return ",".join(names), ""
        base, pattern, uses = MAKE_FAMILIES[family]
        want = frozenset(toks) | (self.declined if uses else frozenset())
        best = None
        for name, ex in self.exclusions(family):
            if ex >= want and (best is None or len(ex) < len(best[1])):
                best = (name, ex)
        if not best:
            return None, f"the make master has no group for all makes except {', '.join(sorted(toks))}"
        names = []
        for t in sorted(best[1] - want, key=lambda x: (order.get(x, 99), x)):
            n = self.single(t)
            if not n:
                return None, f"the master group {best[0]} also leaves out {t}, which has no group of its own to give back"
            names.append(n)
        return ",".join([best[0]] + names), ""


# ---------------------------------------------------------------------------------------------------------------------------------- the rows
def fmt_age(x):
    return f"{x:g}"


class Ctx:
    """What the emitters share: the rows, the things not written, the council-call cells, the warnings."""

    def __init__(self, masters, warnings, ask, dates):
        self.masters, self.warnings, self.ask, self.dates = masters, warnings, ask, dates
        self.rows, self.not_written, self.cc_cells = [], [], []
        self.makes = None
        self.places, self.subs = {}, {}
        self.cc_entries = []
        self.cc_rules, self.cc_refused, self.cc_log, self.cc_places = [], {}, {}, {}
        self.unknown_cols = []
        self.zero_skipped = 0
        self.copy_off = False
        self.negative = []

    def add(self, role, **kw):
        row = dict(role=role, policy_type=kw.pop("policy_type", "Renew"), is_ncb=kw.pop("is_ncb", "NA"), is_cpa="NA", is_zd=kw.pop("is_zd", "NA"), tariff_min=0.0, tariff_max=TARIFF_FULL,
                   sc_min=SC_RANGE[0], sc_max=SC_RANGE[1], cc_min=0, cc_max=CC_OPEN_END, vehicle_age_min=0, vehicle_age_max=AGE_OPEN_END, add_tnc="", _flags=(), _fuels=list(FUELS_ALL))
        row.update(kw)
        self.rows.append(row)
        return row

    def skip(self, role, sheet, where, what, text, reason):
        self.not_written.append(dict(workbook=role, sheet=sheet, where=where, what=what, cell=text, reason=reason))


PI_TYPE = {"1+1": "On Net", "1+3": "On OD", "1+5": "On Net", "SAOD": "On OD", "STP": "On TP"}
PI_TYPE_PC = dict(PI_TYPE, **{"1+1": "On OD"})      # the Private Car grid's payouts are OD % (the column titles say so), also the comprehensive ones; only the Act-only column is on TP
CC_FLAG = "Council call: the grid cell says CC - the Council Call entries written for it are separate rows; check this row against the sheet 'Council calls' of the review workbook"


def set_rate(row, rate):
    """the payin lands in the one rate column the pi_type names"""
    pt = row["pi_type"]
    for c in ("pi_od_rate", "pi_tp_rate", "pi_net_rate"):
        row[c] = 0.0
    row[{"On OD": "pi_od_rate", "On TP": "pi_tp_rate", "On Net": "pi_net_rate"}[pt]] = round_half_up(rate)


# ---------------------------------------------------------------------------------------------------------------------------------- Private Car
def percent_of(ask, addr, v, unit):
    """a payout cell -> percent (a blank or a word such as 'No Biz' is a zero card)"""
    kind, x = read_number(ask, addr, v, unit, "a fraction such as 0.25" if unit == "fraction" else "a percent such as 25",
                          zero_words=("NA", "N/A", "-", "NO BIZ", "NO BUSINESS", "DECLINE", "DECLINED", "NIL", "D"), blank_zero=True)
    return 0.0 if kind != "num" else (x * 100 if unit == "fraction" else x)


def table_unit(values):
    nums = [float(v) for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
    return "fraction" if nums and max(nums) <= 1.0 + 1e-9 else "percent"


def tenures(title):
    """'Bike Comp (1+1)/(2+2)/(3+3)' -> ('1+1', ['2+2', '3+3']);  'New (1+3,3+3)' -> ('1+3', ['3+3'])"""
    found = re.findall(r"\d\s*\+\s*\d", title)
    found = [re.sub(r"\s+", "", f) for f in found]
    return (found[0], found[1:]) if found else (None, [])


def emit_pc(ctx, t, ask):
    """Private Car: see the module docstring.  Comprehensive and SAOD with NCB have a column per fuel (LPG takes the CNG column); the others are one column for every fuel."""
    unit = table_unit([v for _, _, _, vals, _ in t.rows for v in vals.values()])
    col = {}
    for c, kind, fuel, _ in t.cols:
        col.setdefault((kind, fuel), []).append(c)               # a twin column (the same heading twice) is a second column of the same entry: its rows are written too, the lowest payin stays
    titles = {kind: title for _, kind, _, title in t.cols}
    for _, kind, _, title in t.cols:
        if kind == "used":
            ctx.warnings.append(f"Private Car column '{title}' (Used car) is not converted: it has no portal sub_product (listed in the sheet 'Not written')")
            ctx.skip("pc", t.name, "all clusters", "Used car", "", "no portal sub_product for a used-car payout")
    for extra_col, label in t.extra:
        ctx.skip("pc", t.name, f"column {col_letter(extra_col + 1)}", label, "", "column not read by this script")
    if t.extra or any(kind == "used" for _, kind, _, _ in t.cols):
        ask.decide("Private Car: " + "; ".join([f"the '{title}' column has no portal sub_product and is not converted" for _, kind, _, title in t.cols if kind == "used"]
                                               + [f"column '{label}' is not read (every cluster is written, as in your uploads)" for _, label in t.extra]))
    for row, cluster, cat, vals, extra in t.rows:
        grp = group_name("pc", cluster)
        rto = rto_cluster(grp, cluster)
        def get(kind, fuel):
            """the payins of one entry: one per column that holds it (a blank twin cell is no payin)"""
            return [percent_of(ask, f"{t.name}!{col_letter(c + 1)}{row}", vals[c], unit) for c in col.get((kind, fuel), []) if not twin_blank(vals, t.twins, c)]

        def put(sub, rate, fuels, ncb, tnc=""):
            r = ctx.add("pc", product="Private Car", sub_product=sub, policy_type="New" if sub == "1+3" else "Renew", make_model_class="Car", new_vehicle_makes=MK_PC, new_rto_list=rto,
                        is_ncb=ncb, add_tnc=tnc, pi_type=PI_TYPE_PC[sub], _fuels=fuels, _cl=cluster, _seg=f"pc_{sub}", _fam="pc")
            set_rate(r, rate)
        for a in get("new", "all"):
            sub, rest = tenures(titles.get("new", ""))
            put(sub or "1+3", a, FUELS_ALL, "NA", TNC_MULTI_YEAR.format(",".join(rest)) if rest else "")
        for kind, sub in (("saod_ncb", "SAOD"), ("comp_ncb", "1+1")):
            per = {f: get(kind, f) for f in ("Petrol", "CNG", "Diesel", "Electric")}
            if per["CNG"]:
                per["LPG"] = per["CNG"]
            for f, rates in per.items():
                for rate in rates:
                    put(sub, rate, [f], "Yes")
        for n in get("noncb", "all"):
            for sub in ("SAOD", "1+1"):
                put(sub, n, FUELS_ALL, "No")
        for s in get("stp", "all"):
            put("STP", s, FUELS_ALL, "NA")


# ---------------------------------------------------------------------------------------------------------------------------------- Two-Wheeler
# 'Scooter discount upto 30%' (the Two-Wheeler notes): the scooter rows of that sheet with an own-damage part carry the discount band 0 .. N + 0.01 (the user's November 2026 upload).  The bike
# note ('Bike OD discount to be zero') stays a standing note: the user keeps the full band on bikes (30 Nov 2026).
SCOOTER_DISCOUNT_RX = re.compile(r"scooter\s+(?:od\s+)?discount\s+(?:up\s*to|upto|max(?:imum)?(?:\s+of)?)\s*(\d+(?:\.\d+)?)\s*%", re.I)
DEVIATION_RX = re.compile(r"(?:for\s+(?:any\s+)?deviations?\s*,?\s*)?please\s+check\s+with\s+ruw[^.]*\.?", re.I)
OD_SUB_PRODUCTS = ("1+1", "SAOD")


def apply_scooter_discount(ctx, wb, notes, warnings, ask):
    """the cap is found by its words on any visible sheet of the workbook (a renamed notes sheet must not lose it); `notes` are marked used when the cap is all they say"""
    texts = [norm(c) for name in wb.sheetnames if name not in hidden_sheets(wb) for r in sheet_values(wb, name) for c in r if isinstance(c, str)]
    caps = sorted({float(m.group(1)) for t in texts for m in [SCOOTER_DISCOUNT_RX.search(t)] if m})
    if not caps:
        warnings.append("the Two-Wheeler notes no longer cap the scooter discount: every two-wheeler row carries the full discount band")
        return
    if len(caps) > 1:
        warnings.append(f"the Two-Wheeler notes give two scooter discount caps ({', '.join(fmt(c) + '%' for c in caps)}): neither is applied (flagged)")
        return
    cap = caps[0]
    rows = [r for r in ctx.rows if r["role"] == "tw" and r["make_model_class"] == "SCOOTER" and r["sub_product"] in OD_SUB_PRODUCTS]
    for r in rows:
        r["tariff_max"] = round(cap + 0.01, 2)
    for n in notes:
        m = SCOOTER_DISCOUNT_RX.search(n.text)
        if m and len(label_key(DEVIATION_RX.sub(" ", n.text[:m.start()] + " " + n.text[m.end():]))) < 4:
            n.used = True                                     # nothing but the cap and the request to check a deviation: anything more stays flagged
    ask.decide(f"Two-Wheeler: the note 'Scooter discount upto {fmt(cap)}%' gives the scooter 1+1 and SAOD rows the discount band 0 - {fmt(cap + 0.01)} ({len(rows)} entries before the fuel split)")


def emit_tw_old(ctx, t, ask):
    unit = table_unit([v for _, _, vals in t.rows for v in vals.values()])
    for row, cluster, vals in t.rows:
        grp = group_name("tw", cluster)
        rto = rto_cluster(grp, cluster)
        for c, body, kind, title in t.cols:
            if c not in vals or twin_blank(vals, t.twins, c):
                continue
            rate = percent_of(ask, f"{t.name}!{col_letter(c + 1)}{row}", vals[c], unit)
            main, rest = tenures(title)
            sub = {"comp": main or "1+1", "saod": "SAOD", "aotp": "STP"}[kind]
            tnc = TNC_MULTI_YEAR.format(",".join(rest)) if kind == "comp" and rest else ""
            r = ctx.add("tw", product="TW", sub_product=sub, make_model_class=body, new_vehicle_makes=MK_BIKE if body == "BIKE" else MK_SCOOTER, new_rto_list=rto, add_tnc=tnc,
                        pi_type=PI_TYPE[sub], _fuels=FUELS_TW, _cl=cluster, _seg=f"tw_{kind}_{body}", _fam="tw")
            set_rate(r, rate)


TW_OEM_WORDS = {"hmc": "hmc", "hero": "hmc", "heromotocorp": "hmc", "hmsi": "hmsi", "honda": "hmsi", "tvs": "tvs", "suzuki": "suzuki", "yamaha": "yamaha", "re": "re", "royal": "re", "enfield": "re",
                "royalenfield": "re", "ev": "ev", "electric": "ev"}


def tw_oem_key(name):
    """The OEM key of a new Two-Wheeler sheet: its name as it is ('HMC', 'EV'), else the ONE OEM word the name contains ('HMC v2', 'Hero (Sept)', 'Royal Enfield'); '' when it holds none or two"""
    key = label_key(name)
    if key == TW_EV_SHEET or key in TW_MAKES:
        return key
    found = {TW_OEM_WORDS[w] for w in re.findall(r"[a-z]+", str(name).lower()) if w in TW_OEM_WORDS} | ({TW_OEM_WORDS[key]} if key in TW_OEM_WORDS else set())
    return found.pop() if len(found) == 1 else ""


def one_sheet_per_oem(ctx, sheets):
    """Two sheets that say the same OEM (this month's and a copy left in): the one called exactly the OEM's name is used; if none is, the run stops - which one is current is not for a script to guess"""
    by_key = {}
    for item in sheets:
        by_key.setdefault(tw_oem_key(item[0]), []).append(item)
    drop = []
    for k, items in by_key.items():
        if k and len(items) > 1:
            exact = [it for it in items if label_key(it[0]) == k]
            if len(exact) != 1:
                raise GridError(f"the sheets {[i[0] for i in items]} all say {k.upper()} - expected one sheet per OEM; hide or delete the one that is not this month's grid")
            ctx.warnings.append(f"the sheets {[i[0] for i in items]} all say {k.upper()}: only the sheet called exactly '{exact[0][0]}' is used")
            drop += [it for it in items if it is not exact[0]]
    return [it for it in sheets if not any(it is d for d in drop)]


def emit_tw_new(ctx, sheets, ask):
    """One sheet per OEM: HMC = Hero, HMSI = Honda, TVS, Suzuki, Yamaha, RE = Royal Enfield (Petrol, bike and scooter), EV = Electric for all makes (class NA).  A sheet of another name is reported."""
    if sheets:
        ask.decide("new Two-Wheeler (1+5) sheets " + ", ".join(x[0] for x in sheets) + ": payout column '" + "' / '".join(dict.fromkeys(x[2] for x in sheets)) + "'; their rows start on "
                   + FROM_DATE_ARG.get("tw_new", ctx.dates[0]) + " (--tw-new-from-date gives them another start date when ICICI's differs)")
    sheets = one_sheet_per_oem(ctx, sheets)
    converted = 0
    for name, rows, title, pay_col in sheets:
        key = tw_oem_key(name)
        ev = key == TW_EV_SHEET
        if not ev and key not in TW_MAKES:
            ctx.warnings.append(f"sheet '{name}' has the new two-wheeler layout but its name is not an OEM this script knows (HMC, HMSI, TVS, Suzuki, Yamaha, RE, EV): not converted")
            ctx.skip("tw_new", name, "all rows", "OEM sheet", "", "sheet name is not a known OEM")
            continue
        converted += 1
        unit = table_unit([v for _, _, _, v, _ in rows])
        seen = set()
        for row, cluster, body, v, pay in rows:
            b = label_key(body)
            cls = "BIKE" if b == "bike" else "SCOOTER" if b in ("scooter", "scooty") else "NA" if b in ("bikescooter", "bikeandscooter") else None
            if cls is None or (cluster, cls, pay) in seen:
                if cls is None:
                    ctx.skip("tw_new", name, f"row {row}", cluster, body, "body type is neither Bike, Scooter nor Bike & Scooter")
                else:
                    ctx.skip("tw_new", name, f"row {row}", cluster, body, "the same cluster and body type appears twice on this sheet: the first row is used")
                continue
            seen.add((cluster, cls, pay))
            rate = percent_of(ask, f"{name}!{col_letter(pay + 1)}{row}", v, unit)
            grp = group_name("tw15", cluster)
            r = ctx.add("tw_new", product="TW", sub_product="1+5", policy_type="New", make_model_class=cls if not ev else "NA", new_vehicle_makes=TW_ALL if ev else TW_MAKES[key][0],
                        new_rto_list=rto_cluster(grp, cluster), pi_type="On Net", _fuels=["Electric"] if ev else ["Petrol"], _cl=cluster, _seg=f"tw15_{key}_{cls}", _fam="tw")
            set_rate(r, rate)
    if sheets and not converted:
        raise GridError(f"expected sheets named for an OEM (HMC, HMSI, TVS, Suzuki, Yamaha, RE, EV) in the new Two-Wheeler workbook; found {[x[0] for x in sheets]}: none of them could be read, "
                        f"so no new Two-Wheeler row would be written")


# ---------------------------------------------------------------------------------------------------------------------------------- CV
# ---------------------------------------------------------------------------------------------------------------------------------- the Council Call entries as rows
# The user, 30 Nov 2026 (it replaces the choice of 4 Nov 2026, "listed only"): an Active entry is written into the upload for every cell that says CC and that the entry names - its state, weight
# band, body and policy - each such row flagged.  What an entry says becomes boxes (age, make, place, zero dep).  A part this script cannot read keeps the WHOLE entry out (listed with the reason in
# the sheet 'Council calls'), never guessed.  Of two entries naming the same vehicle the more specific one wins (a named place, then a single policy, a narrower age, fewer makes, the lower rate)
# and the cell's OTHERS rows leave out what an entry takes.  A remark that limits the use (sand mining, cement transport ...) travels in add_tnc and takes nothing from the other rows.
CC_ROW_FLAG = "Written from the Council Call list: {id} ({state}; {loc}; age {age}, {txn}; {make}; {rate}% {pol}{remark}) - check the RTO group and the conditions"
CC_BODIES = {"TANKER": "Tanker", "TIPPER": "Dumper Tipper", "DUMPER": "Dumper Tipper", "DUMPHER": "Dumper Tipper", "TRUCK": "Truck", "TRAILER": "Trailer"}
CC_POLICIES = {"all": {"COMP", "AOTP"}, "comp": {"COMP"}, "comprehensive": {"COMP"}, "aotp": {"AOTP"}, "tp": {"AOTP"}, "gcvtp": {"AOTP"}, "thirdparty": {"AOTP"}}
CC_FUELS = {"": None, "all": None, "allexceptelectricvehicles": frozenset(FUELS_NON_EV), "electric": frozenset(["Electric"])}
CC_PLACE_TAIL = re.compile(r"\s+(?:all\s+rto|rto\s+only|rto|districts?)$", re.I)       # 'NCR RTO', 'OD1 DISTRICTS', 'Pune All RTO'
# a Council Call state that is a region: its 'UP-EAST' reaches the VARANASI cluster too (the user, 30 Nov 2026; their October upload keyed that call on Varanasi and its third-party cells say CC).
# An 'all except' list written for the region takes from such a cluster only the places the RTO lists put in it.
CC_REGIONS = {"upeast": ("varanasi",)}


class CcRule(dict):
    """an Active Council Call entry read into conditions (parse_cc_rule)"""


def cc_tonnage(text):
    """the weight / vehicle lines of an entry -> ([spec], [lines this script cannot read]).  A spec: family, band in kg (cc for a taxi), bodies (None = every body), zero dep, the family's variant"""
    specs, unread = [], []
    for line in [x.strip() for x in re.split(r"[\n;]", _text(text)) if x.strip()]:
        s = re.sub(r"\s+", "", line.upper()).replace("TONNE", "TON").replace("TONS", "TON").replace("TIPPERDUMPER", "TIPPER")
        spec = dict(family=None, lo=0.0, hi=float(CC_OPEN_END), bodies=None, zd=None, variant=None)
        taxi = re.fullmatch(r"PCVTAXI(<=|>)(\d+)CC", s)
        three = re.fullmatch(r"(GCV|PCV)\(3W\)(_ELECTRIC)?(?:GVW<=7\.5TON)?", s)
        misc = re.fullmatch(r"MISC-?D(?:GVW<=7\.5TON)?\((CE|TRACTORS?)\)", s)
        bus = re.fullmatch(r"PCVCC>(\d+)&<=(\d+)_STAFFBUS", s)
        goods = re.fullmatch(r"GCV(?:GVW)?(?:<=3\.5TON-(<=|>)(\d+)KG|>(\d+(?:\.\d+)?)TON(?:&?<=(\d+(?:\.\d+)?)TON)?)(.*)", s)
        if taxi:
            spec.update(family="taxi")
            spec["hi" if taxi.group(1) == "<=" else "lo"] = float(taxi.group(2)) + 0.01
        elif three:
            spec.update(family="gcv3w" if three.group(1) == "GCV" else "pcv3w", variant="ev" if three.group(2) else "fuel")
        elif misc:
            spec.update(family="miscd", variant="ce" if misc.group(1) == "CE" else "tractor")
        elif bus:
            spec.update(family="bus", variant="staff", lo=float(bus.group(1)) + 0.01, hi=float(bus.group(2)) + 0.01)
        elif goods:
            spec.update(family="gcv4w")
            if goods.group(1):                                   # '<=3.5 TON - <=2450KG' / '- >2450KG'
                kg = float(goods.group(2))
                spec.update({"hi": kg} if goods.group(1) == "<=" else {"lo": kg, "hi": _kg(3.5)})
            else:
                spec.update(lo=_kg(goods.group(3)), hi=_kg(goods.group(4)) if goods.group(4) else float(CC_OPEN_END))
            rest = goods.group(5)
            zd_rx = r"(?:WITH(?:ZD|(?:ZERO|NIL)DEP(?:TH|RECIATION)?)|(?:ZD|(?:ZERO|NIL)DEP(?:TH|RECIATION)?)CASESONLY)"      # the user's rule of 2 Dec 2026: ZD, Zero Dep, Nil Dep ... are one thing
            if re.search(zd_rx, rest):
                spec["zd"], rest = "YES", re.sub(r"\(?" + zd_rx + r"\)?", "", rest)
            words = [w for w in re.split(r"[&/()\-]", rest) if w]
            if any(w not in CC_BODIES for w in words):
                unread.append(line)
                continue
            spec["bodies"] = {CC_BODIES[w] for w in words} or None
        else:
            unread.append(line)
            continue
        specs.append(spec)
    return specs, unread


def cc_segment(spec, seg):
    """the part of a grid segment a spec covers, as its band (lo, hi); None when it covers none"""
    if spec["family"] != seg["family"]:
        return None
    fam, key = seg["family"], seg["key"]
    if fam in ("gcv4w", "taxi"):
        if (fam == "gcv4w" and spec["bodies"] is not None and seg["cls"] not in spec["bodies"]) or key == "taxi_ev":
            return None
        lo, hi = max(spec["lo"], seg["cc"][0]), min(spec["hi"], seg["cc"][1])
        return (lo, hi) if hi - lo > 0.5 else None
    if fam in ("gcv3w", "pcv3w"):
        return seg["cc"] if key.endswith("_ev") == (spec["variant"] == "ev") else None
    if fam == "miscd":
        return seg["cc"] if key.startswith("miscd_ce" if spec["variant"] == "ce" else "tractor") else None
    if fam == "bus":
        return seg["cc"] if key.startswith("staffbus") and min(spec["hi"], seg["sc"][1]) - max(spec["lo"], seg["sc"][0]) > 0.5 else None
    return None


def cc_age(age, txn):
    """an entry's age lines and its transaction -> disjoint age bands ('0' = new, 0-1; 'All'; the age labels of the cells); None when a line is not read or nothing is left"""
    bands = []
    for part in [x.strip(" '\"") for x in re.split(r"[\n/,;]", _text(age)) if x.strip(" '\"")] or ["All"]:
        if label_key(part) == "all":
            bands.append((0.0, float(AGE_OPEN_END)))
        elif re.fullmatch(r"0\s*(?:yrs?|years?)?", part, re.I):              # '0' / '0 Yrs' = a new vehicle ('>0' is not: it goes to the age grammar)
            bands.append((0.0, 1.0))
        else:
            m = AGE_RX.fullmatch(part if re.search(r"yrs?|years?", part, re.I) else part + " yrs")
            if not m:
                return None
            bands.append(age_interval(m.group("op"), m.group("a"), m.group("plus"), m.group("b")))
    bands = a_union(bands)
    limit = {"new": [(0.0, 1.0)], "old": [(1.0, float(AGE_OPEN_END))], "all": None, "newold": None, "": None}
    if label_key(txn) not in limit:
        return None
    cut = limit[label_key(txn)]
    return (a_and(bands, cut) if cut else bands) or None


def cc_makes(text):
    """'Tata Motors / Ashok Leyland' -> (the makes, their order); 'All' -> every make; 'ALL OTHER THAN M&M' -> every make but; None when a part is no make this script knows"""
    t = re.sub(r"\bm\s*&\s*m\b", "MAHINDRA", _text(text), flags=re.I)
    if label_key(t) == "all":
        return ALL, []
    other = re.match(r"\s*all\s+other\s+than\s+(.+)$", t, re.I | re.S)
    parts = [p.strip() for p in re.split(r"[\n,/&;]", other.group(1) if other else t) if p.strip()]
    toks = [MAKE_ALIASES.get(wlabel(p)) for p in parts]
    if not toks or None in toks:
        return None
    return (s_neg(s_in(toks)) if other else s_in(toks)), toks


def cc_location(text):
    """('all', []) / ('except', names) / ('names', names); None for a location this script cannot place (two states with lists of their own: 'Tamilnadu>All Except ... & Karnataka - ...')"""
    raw = _text(text)
    if label_key(raw) in ("", "all"):
        return "all", []
    if re.search(r"[>:]", raw):
        return None
    split = lambda s: [x.strip() for x in re.split(r"[\n,/;]", s) if x.strip()]
    without = re.match(r"\s*all\s+except\s+(.+)$", raw, re.I | re.S)
    if without:
        return "except", split(without.group(1))
    near = re.match(r"\s*for\s+(.+?)\s+surroundings?\s*$", raw, re.I | re.S)
    names = [CC_PLACE_TAIL.sub("", n).strip() for n in split(near.group(1) if near else raw)]
    return ("names", [n for n in names if n]) if any(names) else None


def cc_remark(text):
    """-> (bodies left out, weight clip (lo, hi) or None, a use restriction for add_tnc, the words the flag quotes)"""
    t = norm(text)
    if not t:
        return set(), None, "", ""
    m = re.fullmatch(r"other\s+than\s+(tanker|tipper|dumper|truck|trailer)s?\.?", t, re.I)
    if m:
        return {CC_BODIES[m.group(1).upper()]}, None, "", t
    m = re.fullmatch(r"for\s+gvw\s+(\d{3,6})\s*(?:-|to)\s*(\d{3,6})\s*(?:kgs?)?\s*only\.?", t, re.I)
    if m:
        return set(), (float(m.group(1)) - 1 + 0.01, float(m.group(2)) + 0.01), "", t
    if re.fullmatch(r"applicable\s+for\s+[a-z ]+\.?", t, re.I):
        return set(), None, "", t
    use = re.sub(r"\s*-?\s*\bI?M-\d.*$", "", t).strip(" -.,")            # the list of agent codes after a use condition stays in the grid
    return set(), None, use[:150], t


def parse_cc_rule(e):
    """-> (CcRule, '') for an Active entry read in full, else (None, why it is not written)"""
    if not re.fullmatch(r"\s*active\s*", e.get("status", ""), re.I):
        return None, f"status '{e.get('status') or '(blank)'}': only Active entries are written"
    specs, unread = cc_tonnage(e.get("tonnage_raw") or e.get("tonnage", ""))
    if unread or not specs:
        return None, "weight band / vehicle type not read: " + " | ".join(unread or ["(blank)"])
    ages = cc_age(e.get("age_raw") or e.get("age", ""), e.get("txn", ""))
    if not ages:
        return None, f"age '{e.get('age')}' / transaction '{e.get('txn')}' not read"
    makes = cc_makes(e.get("make_raw") or e.get("make", ""))
    if makes is None:
        return None, f"make '{e.get('make')}' cannot be written as makes"
    if label_key(e.get("model", "")) not in ("", "all"):
        return None, f"model '{e.get('model')}' cannot be written"
    pols = CC_POLICIES.get(label_key(e.get("pol", "")))
    if not pols:
        return None, f"policy '{e.get('pol')}' not read"
    if label_key(e.get("fuel", "")) not in CC_FUELS:
        return None, f"fuel '{e.get('fuel')}' not read"
    if e.get("coa") is None:
        return None, "no rate (COA %)"
    loc = cc_location(e.get("loc_raw") or e.get("loc", ""))
    if loc is None:
        return None, f"location '{e.get('loc')}' cannot be placed on the grid's clusters"
    states = [s.strip() for s in e.get("state", "").split("/") if s.strip()]
    if not states:
        return None, "no state"
    left_out, clip, use, remark = cc_remark(e.get("remark", ""))
    if clip:
        specs = [dict(sp, lo=max(sp["lo"], clip[0]), hi=min(sp["hi"], clip[1])) for sp in specs]
    flag = CC_ROW_FLAG.format(id=e.get("id") or "(no ID)", state=e.get("state"), loc=e.get("loc") or "All", age=e.get("age") or "All", txn=e.get("txn") or "All", make=e.get("make") or "All",
                              rate=fmt(e["coa"]), pol=e.get("pol"), remark=f"; {use or remark}" if remark else "")
    return CcRule(entry=e, specs=specs, ages=ages, makes=makes[0], order={t: i for i, t in enumerate(makes[1])}, pols=pols, fuels=CC_FUELS[label_key(e.get("fuel", ""))], rate=e["coa"],
                  loc=loc, states=states, left_out=left_out, use=use, flag=flag, state_keys=frozenset(), direct=frozenset(), family=frozenset(), candidates=set()), ""


def read_cc_places(wb):
    """{label_key of a place: the cluster labels the workbook's own RTO lists give it}: the RTO code list (RTO city -> PO grid mapping) and the sub-cluster list (RTO location / sub cluster -> cluster)"""
    fields = {"sub": ["rto sub cluster"], "city": ["rto city"], "map": ["po grid mapping"], "loc": ["rto location"], "cluster": ["rto cluster"]}
    out, skip = {}, hidden_sheets(wb)
    for name in wb.sheetnames:
        if name in skip:
            continue
        rows = sheet_values(wb, name)
        hit = locate_table(rows, fields, (), scan=25)
        if not hit:
            continue
        head, cols = hit
        for key, value in (("city", "map"), ("loc", "cluster"), ("sub", "cluster")):
            if key not in cols or value not in cols:
                continue
            for r in rows[head + 1:]:
                if max(cols[key], cols[value]) < len(r) and r[cols[key]] and r[cols[value]]:
                    out.setdefault(label_key(r[cols[key]]), set()).add(norm(r[cols[value]]))
    return out


def cc_cluster_keys(label, clusters):
    """the grid clusters (label keys) a label of the RTO lists means: itself ('JAMMU & KASHMIR' as one name), 'BHUBANESHWAR & CUTTAK' as two, or a spelling a letter off ('Gujrat')"""
    whole = label_key(label.replace("&", " and "))
    if whole in clusters:
        return {whole}
    out = set()
    for part in [label] + (label.split("&") if "&" in label else []):
        k = label_key(part)
        if k in clusters:
            out.add(k)
        elif k:
            out.update(difflib.get_close_matches(k, sorted(clusters), n=1, cutoff=0.9))
    return out


def cc_belongs(name, places, clusters):
    """the clusters of `clusters` the RTO lists put a place in"""
    out = set()
    for label in places.get(label_key(name), ()):
        out |= cc_cluster_keys(label, clusters)
    return out


def cc_own(name, cluster_key):
    """True when a place name of an entry is the cluster itself ('Bhubaneswar' = BHUBANESHWAR)"""
    k = label_key(name)
    return k == cluster_key or difflib.SequenceMatcher(None, k, cluster_key).ratio() >= 0.9


def cc_scope(rule, cluster, places, cell_places):
    """where in `cluster` an entry applies: (the place set, rank: 0 the whole state / 1 'all except' / 2 named, a note), or None.  The RTO lists decide whose a name is; a name they do not know
    stays in the condition of the one cluster the entry can mean - it is never dropped"""
    kind, names = rule["loc"]
    ck, family, candidates = label_key(cluster), rule["family"], rule["candidates"]
    shown = lambda n: norm(n).upper()
    if kind == "all":
        return ALL, 0, ""
    if kind == "except":
        keep = []
        for n in names:
            if cc_own(n, ck):
                return None                                  # this whole cluster is left out
            where = cc_belongs(n, places, family)
            if any(cc_own(n, k) for k in family if k != ck) or (where and ck not in where):
                continue                                     # a place of another cluster of the state
            if ck not in rule["direct"] and ck not in where:
                continue                                     # a cluster of the region only (CC_REGIONS): a place no list puts in it is not its
            keep.append(shown(n))
        return (("not", frozenset(keep)) if keep else ALL), 1, ""
    hit = [p for p in cell_places if any(label_key(p) == label_key(n) for n in names)]
    if hit:                                                  # 'NCR RTO' where the cell itself splits NCR / DELHI
        return s_in(hit), 2, ""
    if any(cc_own(n, ck) for n in names):
        return ALL, 2, ""                                    # the entry names this cluster ('Hyderabad ...' and its localities): the whole cluster
    here = [n for n in names if ck in cc_belongs(n, places, family)]
    anywhere = set()
    for n in names:
        anywhere |= cc_belongs(n, places, family) | {k for k in family if cc_own(n, k)}
    if here:
        loose = [n for n in names if not cc_belongs(n, places, family) and not any(cc_own(n, k) for k in family)]
        extra = loose if (anywhere & candidates) <= {ck} else []
        return s_in([shown(n) for n in here + extra]), 2, ""
    if not anywhere and candidates == {ck}:                      # no name is known anywhere: the one cluster of the state whose cell says CC (a place of ANOTHER cluster never moves here)
        return s_in([shown(n) for n in names]), 2, "the place is not in the workbook's RTO lists"
    return None


def cc_source_cells(ctx, comp, aotp):
    """(cluster, segment, policy, the cell that policy's rows come from, its matrix's unit) as emit_cv reads them"""
    aotp_cols, aotp_rows = {}, {}
    if aotp is not None:
        for c, _, seg in aotp.cols:
            aotp_cols.setdefault(seg["key"], []).append(c)
        aotp_rows = {label_key(cl): vals for _, cl, vals in aotp.rows}
    for _, cluster, vals in comp.rows:
        for c, _, seg in comp.cols:
            yield cluster, seg, "COMP", vals.get(c), comp.unit
            if seg["key"] in aotp_cols:
                for ac in aotp_cols[seg["key"]]:
                    yield cluster, seg, "AOTP", aotp_rows.get(label_key(cluster), {}).get(ac), aotp.unit
            elif not (aotp is None and seg["family"] == "gcv4w" and seg["cc"][0] >= _kg(3.5)) and not ctx.copy_off:
                yield cluster, seg, "AOTP", vals.get(c), comp.unit


def prepare_council(ctx, comp, aotp):
    """the clusters of every entry's state(s), and which of them have a CC cell the entry names"""
    clusters = [cl for _, cl, _ in comp.rows]
    present = {label_key(c) for c in clusters}
    for rule in ctx.cc_rules:
        rule["direct"] = frozenset(label_key(c) for c in clusters if any(cluster_in_state(c, s) for s in rule["states"]))
        rule["state_keys"] = rule["direct"] | frozenset(k for s in rule["states"] for k in CC_REGIONS.get(label_key(s), ()) if k in present)
        family = set(rule["state_keys"])                     # a place of a sister cluster ('Kanpur' under 'UP-EAST') is known: the whole state's clusters
        for group in STATE_CLUSTERS.values():
            if family & set(group):
                family |= set(group) & present
        rule["family"] = frozenset(family)
        rule["candidates"] = set()
    for cluster, seg, pol, raw, unit in cc_source_cells(ctx, comp, aotp):
        mine = [r for r in ctx.cc_rules if pol in r["pols"] and label_key(cluster) in r["state_keys"] and any(cc_segment(sp, seg) for sp in r["specs"]) and a_and(r["ages"], seg_base_box(seg)["age"])]
        if isinstance(raw, str) and parse_cell(raw, ctx.places)["cc"]:
            for rule in mine:
                rule["candidates"].add(label_key(cluster))
        else:
            ck = label_key(cluster)
            for rule in mine:                                    # a cell of a place the entry NAMES that does not say CC: listed in the sheet (the entry is written only where a cell says CC)
                if rule["loc"][0] == "names" and any(cc_own(n, ck) or ck in cc_belongs(n, ctx.cc_places, rule["family"]) for n in rule["loc"][1]):
                    log = ctx.cc_log.setdefault(rule["entry"]["row"], dict(rows=0, clusters=[], notes=[]))
                    kind, value = cell_value(raw, unit)
                    says = f"{fmt(value)}%" if kind == "num" else norm(raw)[:40] or "nothing"
                    cc_remember(log, "notes", f"{cluster} {seg['product']} {seg['cls']} {int(seg['cc'][0])}-{int(seg['cc'][1])} {pol}: the cell says '{says}', not CC - the entry is not written there")


def cc_pieces(ctx, cluster, seg, pol, parsed):
    """what the Council Call entries give one CC cell, the more specific entry first: ([dict(rule, band, fuels, boxes, note)], the boxes the cell's OTHERS rows must leave out)"""
    tagged_aotp = any(c["box"]["pol"] == s_in(["AOTP"]) for c in parsed["clauses"])
    use = parsed["clauses"] if pol == "AOTP" and not tagged_aotp else [c for c in parsed["clauses"] if c["box"]["pol"] in (ALL, s_in([pol]))]
    named = [dict(c["box"], pol=ALL) for c in use if not c["others"]]           # a rate the cell itself writes for a vehicle stands
    cell_places = sorted({n for c in parsed["clauses"] if c["box"]["locs"] != ALL for n in c["box"]["locs"][1]})
    found = []
    for rule in ctx.cc_rules:
        if pol not in rule["pols"] or label_key(cluster) not in rule["state_keys"] or seg["cls"] in rule["left_out"]:
            continue
        bands = []
        for sp in rule["specs"]:
            band = cc_segment(sp, seg)
            if band and (band, sp["zd"]) not in bands:
                bands.append((band, sp["zd"]))
        scope = cc_scope(rule, cluster, ctx.cc_places, cell_places) if bands else None
        fuels = [f for f in seg["fuels"] if rule["fuels"] is None or f in rule["fuels"]]
        if scope is None or not fuels:
            continue
        for band, zd in bands:
            box = b_and(dict(full_box(), locs=scope[0], makes=rule["makes"], age=list(rule["ages"]), zd=s_in([zd]) if zd else ALL), seg_base_box(seg))
            if b_empty(box):
                continue
            apart = bool(cell_places) and scope[0] != ALL and not (scope[0][0] == "in" and scope[0][1] <= set(cell_places))
            plain = not rule["use"] and band[0] <= seg["cc"][0] + 0.5 and band[1] >= seg["cc"][1] - 0.5 and len(fuels) == len(seg["fuels"]) and not apart
            note = scope[2] if not apart else f"written beside the cell's own rates for {' / '.join(cell_places)}: whether the places overlap is not in the grid - the same vehicle can match both"
            size = 999 if rule["makes"] == ALL else len(rule["makes"][1]) if rule["makes"][0] == "in" else 500
            rank = (-scope[1], len(rule["pols"]), sum(hi - lo for lo, hi in box["age"]), size, rule["rate"])
            found.append((rank, dict(rule=rule, band=band, fuels=fuels, note=note), box, plain))
    pieces, taken = [], []
    for _, piece, box, plain in sorted(found, key=lambda x: x[0]):
        boxes = [box]
        for cut in named + (taken if plain else []):
            boxes = [p for x in boxes for p in b_sub(x, cut)]
        if plain:
            taken.append(box)
        pieces.append(dict(piece, boxes=boxes))
    return pieces, taken


def cc_remember(log, key, value):
    if value not in log[key]:
        log[key].append(value)


def emit_cc_rows(ctx, cluster, header, seg, pol, pieces, cell_order):
    """the rows of the Council Call entries of one cell -> how many cards were written"""
    sub = "1+1" if pol == "COMP" else "STP"
    count = 0
    for p in pieces:
        rule = p["rule"]
        log = ctx.cc_log.setdefault(rule["entry"]["row"], dict(rows=0, clusters=[], notes=[]))
        where = f"{cluster} / {header} {sub}"
        if not p["boxes"]:
            cc_remember(log, "notes", f"{where}: a more specific entry (or the cell's own rate) covers it")
            continue
        for box in p["boxes"]:
            order = dict(cell_order)
            for tok in rule["order"]:
                order.setdefault(tok, len(order))
            text, why = ctx.makes.text(seg["family"], box["makes"], order)
            if text is None:
                cc_remember(log, "notes", f"{where}: {why}")
                continue
            zd = next(iter(box["zd"][1])) if box["zd"] != ALL and box["zd"][0] == "in" and len(box["zd"][1]) == 1 else "NA"
            rto = cv_rto(ctx, cluster, box["locs"], order, seg)
            for lo, hi in box["age"]:
                tnc = ",".join(x for x in (cv_tnc(seg, (lo, hi), "", order), rule["use"]) if x)
                r = ctx.add("cv", product=seg["product"], sub_product=sub, make_model_class=seg["cls"], new_vehicle_makes=text, new_rto_list=rto, vehicle_age_min=lo, vehicle_age_max=hi,
                            cc_min=p["band"][0], cc_max=p["band"][1], sc_min=seg["sc"][0], sc_max=seg["sc"][1], is_zd=zd, add_tnc=tnc, pi_type=PI_TYPE[sub], _fuels=list(p["fuels"]),
                            _cl=cluster, _seg=seg["key"], _fam=seg["family"], _flags=(rule["flag"],))
                set_rate(r, rule["rate"])
                count += 1
                log["rows"] += len(p["fuels"])
            cc_remember(log, "clusters", cluster)
            if p["note"]:
                cc_remember(log, "notes", f"{cluster}: {p['note']}")
    return count


def council_rules_sheet(ctx):
    """every Council Call entry of the list and what became of it (the review sheet 'Council calls')"""
    out = []
    for e in ctx.cc_entries:
        log = ctx.cc_log.get(e["row"], {})
        if e["row"] in ctx.cc_refused:
            result = "NOT written: " + ctx.cc_refused[e["row"]]
        elif log.get("rows"):
            result = f"written: {log['rows']} rows in {', '.join(log['clusters'])}"
        else:
            result = "NOT written: " + (" | ".join(log.get("notes", [])[:3]) or "no cell of its state says CC for its weight band, vehicle type and policy")
        out.append(dict(result=result, cc_id=e["id"], state=e["state"], tonnage=e["tonnage"][:150], age=e["age"], transaction=e["txn"], make=e["make"], location=e["loc"], policy=e["pol"],
                        rate=e["coa"], status=e["status"], remark=e["remark"][:150], notes=" | ".join(log.get("notes", [])[:8])))
    return pd.DataFrame(out) if out else None


def seg_base_box(seg):
    b = full_box()
    if seg["age"]:
        b["age"] = [(float(seg["age"][0]), float(seg["age"][1]))]
    return b


def place_label(name, cluster, subs, seg):
    """a place of a cell for the plain-English condition: a sub-cluster code with the districts the workbook's RTO list gives it"""
    got = sorted(subs.get((label_key(cluster), name.upper()), ()))
    return f"{name} ({' / '.join(got[:12])}{' ...' if len(got) > 12 else ''})" if got else name


def cv_rto(ctx, cluster, dom, order, seg):
    """new_rto_list of a region: the cluster, or the cluster minus / plus the places the cell names (cluster mode: the plain-English condition; group mode: the user's name form)"""
    if dom == ALL:
        return rto_cluster(group_name("cv", cluster), cluster)
    kind, names = dom
    names = sorted(names, key=lambda n: (order.get(n, 99), n))       # the name breaks a tie: a set has no order of its own, and the same area must read the same on every run
    shown = ", ".join(place_label(n, cluster, ctx.subs, seg) for n in names)
    if kind == "in":
        cond, part = f"the grid pays this rate only in {', '.join(names)}", f"only {shown}"
        gname = GROUP_PREFIX["cv"] + "_".join(re.sub(r"\W+", "_", n) for n in names)
    else:
        cond, part = f"{', '.join(names)} {'has' if len(names) == 1 else 'have'} a rate of their own; this row is the rest of the cluster", f"{clean_cluster(cluster)} without {shown}"
        gname = group_name("cv", cluster) + "_EX_" + "_".join(re.sub(r"\W+", "_", n) for n in names)
    if RTO_NAMES == "cluster":
        return rto_cell(RtoScope(cluster_label(cluster), cond, part))
    return rto_cluster(gname, f"{cluster} ({part})")


def body_text(dom, order):
    if dom == ALL:
        return ""
    kind, items = dom
    s = ",".join(sorted(items, key=lambda n: (order.get(n, 99), n)))
    return s if kind == "in" else f"EX:{s}"


def cv_tnc(seg, age, body, order):
    """add_tnc of a CV row: the New / Old tag (when the row's age is exactly the new or the old range), the vehicle-type words of the cell, the segment's fixed T&C text.
    The words of a cell replace 'EX CRANES' (the segment's own wording of the same thing)."""
    tag = seg["tag"] if seg.get("tag_always") else "New" if age == (0.0, 1.0) else "Old" if age == (1.0, float(AGE_OPEN_END)) else ""
    parts = [tag] if tag else []
    if body:
        parts.append(body)
        if seg["text"] and seg["text"] != TNC_MISCD:
            parts.append(seg["text"])
    elif seg["text"]:
        parts.append(seg["text"])
    return ",".join(parts)


def emit_cv_cell(ctx, cluster, header, seg, raw, pol, sheet, addr, unit):
    """The rows of one cluster x segment cell for one policy (pol COMP -> 1+1, AOTP -> STP)."""
    kind, payload = cell_value(raw, unit)
    sub = "1+1" if pol == "COMP" else "STP"
    where = f"{addr} {cluster} / {header}"
    if kind == "error":
        ctx.skip("cv", sheet, where, header, payload, "the cell holds an Excel error")
        return
    if kind in ("num", "zero"):
        parsed = dict(clauses=[dict(box=full_box(), rate=payload, others=False, raw=str(payload))], unknown=[], cc=False, order={})
    else:
        parsed = parse_cell(payload, ctx.places)
        if parsed["unknown"]:
            ctx.skip("cv", sheet, where, header, payload, "not understood: " + " / ".join(dict.fromkeys(parsed["unknown"])))
            return
    flags, pieces, taken = (), [], []
    if parsed["cc"]:
        flags = (CC_FLAG,)
        ctx.cc_cells.append(dict(cluster=cluster, segment=header, policy=sub, cell=payload, sheet=sheet))
        if WRITE_COUNCIL_CALLS:
            pieces, taken = cc_pieces(ctx, cluster, seg, pol, parsed)
            for p in pieces:                                         # the makes of the entries keep their order on the OTHERS rows too ('TATA,Ashok')
                for tok in p["rule"]["order"]:
                    parsed["order"].setdefault(tok, len(parsed["order"]))
    declined_rest = []
    regs = regions(parsed, seg_base_box(seg), pol, declined_rest, taken)
    if declined_rest:
        ctx.skip("cv", sheet, where, header, payload, "OTHERS:0% - everything else is declined: no zero card is written (WRITE_OTHERS_ZERO = False, as in the user's uploads)")
    council = emit_cc_rows(ctx, cluster, header, seg, pol, pieces, parsed.get("order", {}))
    if not regs:
        if parsed["cc"]:
            if not council:
                ctx.skip("cv", sheet, where, header, payload, "council call: the grid gives no fixed rate and no Council Call entry was written for this cell" if WRITE_COUNCIL_CALLS
                         else "council call: the grid gives no fixed rate")
        elif kind == "text":
            ctx.skip("cv", sheet, where, header, payload, "the cell's clauses leave nothing inside this segment")
        return
    for box, rate, raw_clause in regs:
        text, why = ctx.makes.text(seg["family"], box["makes"], parsed["order"])
        if text is None:
            ctx.skip("cv", sheet, where, header, payload, f"{why} (clause '{raw_clause}')" + (" - a 0% decline: the other rows of this cell already leave it out" if rate == 0 else ""))
            if rate == 0:
                ctx.zero_skipped += 1
            continue
        zd = "NA"
        if box["zd"] != ALL and len(box["zd"][1]) == 1 and box["zd"][0] == "in":
            zd = next(iter(box["zd"][1]))
        body = body_text(box["body"], parsed["order"])
        for lo, hi in box["age"]:
            r = ctx.add("cv", product=seg["product"], sub_product=sub, make_model_class=seg["cls"], new_vehicle_makes=text, new_rto_list=cv_rto(ctx, cluster, box["locs"], parsed["order"], seg),
                        vehicle_age_min=lo, vehicle_age_max=hi, cc_min=seg["cc"][0], cc_max=seg["cc"][1], sc_min=seg["sc"][0], sc_max=seg["sc"][1], is_zd=zd,
                        add_tnc=cv_tnc(seg, (lo, hi), body, parsed["order"]), pi_type=PI_TYPE[sub], _fuels=list(seg["fuels"]), _cl=cluster, _seg=seg["key"], _fam=seg["family"], _flags=flags)
            set_rate(r, rate)


def emit_cv(ctx, comp, aotp, ask):
    """Every cell of the comprehensive matrix -> 1+1 rows; the STP rows come from the third-party matrix for the segments it lists and from the comprehensive cell for the others."""
    aotp_cols = {}
    aotp_rows = {}
    if aotp is not None:
        for c, h, seg in aotp.cols:
            aotp_cols.setdefault(seg["key"], []).append((c, h))       # a twin column is a second column of the same segment
        aotp_rows = {label_key(cl): (r, vals) for r, cl, vals in aotp.rows}
        missing = [cl for _, cl, _ in comp.rows if label_key(cl) not in aotp_rows]
        if missing:
            ctx.warnings.append(f"cluster(s) of the comprehensive matrix that the AOTP matrix does not have: {missing}: their STP rows for the AOTP segments are not written")
        extra = [cl for _, cl, _ in aotp.rows if label_key(cl) not in {label_key(c) for _, c, _ in comp.rows}]
        if extra:
            ctx.warnings.append(f"cluster(s) of the AOTP matrix that the comprehensive matrix does not have: {extra}: not written")
    if WRITE_COUNCIL_CALLS and ctx.cc_rules:
        prepare_council(ctx, comp, aotp)
    for r, cluster, vals in comp.rows:
        for c, header, seg in comp.cols:
            if twin_blank(vals, comp.twins, c):
                continue                                                     # a blank cell of a twin column is no payin: the other twin has one
            emit_cv_cell(ctx, cluster, header, seg, vals.get(c), "COMP", comp.name, f"{col_letter(c + 1)}{r}", comp.unit)
            if seg["key"] in aotp_cols:
                ar = aotp_rows.get(label_key(cluster))
                if ar is None:
                    ctx.skip("cv", aotp.name, f"{cluster} / {header}", header, "", "the AOTP matrix has no row for this cluster")
                    continue
                for ac, ah in aotp_cols[seg["key"]]:
                    if twin_blank(ar[1], aotp.twins, ac):
                        continue
                    emit_cv_cell(ctx, cluster, ah, seg, ar[1].get(ac), "AOTP", aotp.name, f"{col_letter(ac + 1)}{ar[0]}", aotp.unit)
            elif aotp is None and seg["family"] == "gcv4w" and seg["cc"][0] >= _kg(3.5):
                ctx.skip("cv", comp.name, f"{col_letter(c + 1)}{r} {cluster} / {header}", header, "", "no AOTP matrix in the workbook: the STP payout of this segment cannot be read")
            elif ctx.copy_off:
                ctx.skip("cv", comp.name, f"{col_letter(c + 1)}{r} {cluster} / {header}", header, "", "the AOTP matrix does not list this segment and the rule 'refer to the overall grid' is off")
            else:
                emit_cv_cell(ctx, cluster, header, seg, vals.get(c), "AOTP", comp.name, f"{col_letter(c + 1)}{r}", comp.unit)
    for c, h in comp.unknown_cols:
        ctx.unknown_cols.append((comp.name, h))
    if aotp is not None:
        for c, h in aotp.unknown_cols:
            ctx.unknown_cols.append((aotp.name, h))


# ---------------------------------------------------------------------------------------------------------------------------------- the notes
class Note:
    def __init__(self, role, sheet, row, text):
        self.role, self.sheet, self.row, self.text = role, sheet, row, text
        self.used = False
        self.rest = text


def read_cv_rules(notes, ask, warnings, log=say):
    """The rules the CV notes state in words: the makes declined across the system, the AOTP rule, the taxi seat limit; and a check that the notes behind the fixed T&C texts are still there."""
    rules = {"declined_makes": None, "aotp_copy": None, "taxi_seats": None}
    found_tnc = {"hazard": False, "bus": False, "taxi": False}
    for n in notes:
        if n.role != "cv":
            continue
        t = n.text
        m = re.search(r"([A-Za-z][A-Za-z ]+?)\s+(?:is|are)\s+declined\s+across\s+the\s+system", t, re.I)
        if m:
            tok = GROUP_TOKENS.get(re.sub(r"\s+", "_", m.group(1).strip().upper()))
            if tok:
                rules["declined_makes"] = (rules["declined_makes"] or set()) | {tok}
                n.used = True
            else:
                warnings.append(f"the note '{t[:90]}' declines '{m.group(1).strip()}', which this script does not know as a make (add it to GROUP_TOKENS): the default make groups are not changed for it")
        if re.search(r"AOTP", t) and re.search(r"refer\s+to\s+sheet|not\s+mentioned", t, re.I):
            rules["aotp_copy"] = bool(re.search(r"not\s+mentioned.*(?:refer|see)", t, re.I))
            n.used = True
        m = re.search(r"up\s*to\s*(\d+)\s*seater", t, re.I)
        if m:
            rules["taxi_seats"] = int(m.group(1))
        if re.search(r"hazardous\s+segment", t, re.I):
            found_tnc["hazard"] = True
        if re.search(r"contractor\s+owned\s+bus", t, re.I):
            found_tnc["bus"] = True
        if re.search(r"OLA\s*&\s*UBER", t, re.I):
            found_tnc["taxi"] = True
    for k, text in (("hazard", "hazardous segment (milk / water / chemical tanker)"), ("bus", "contractor owned buses"), ("taxi", "OLA & UBER / tourist taxi")):
        if not found_tnc[k]:
            warnings.append(f"the CV notes no longer mention {text}: the fixed T&C text of those rows is still written - check it with ICICI")
    if rules["declined_makes"] is None:
        pick = ask.choose("the CV note that declines a make across the system ('BHARAT BENZ is declined across the system') was not found",
                          [("Keep last month's: Bharat Benz declined (the default groups leave it out)", "last"), ("No make is declined: use the all-makes groups", "none"), ("Stop", "stop")],
                          question="I can't find the CV note that declines a make across the system. Keep last month's rule (Bharat Benz declined)?", short="declined makes", memo="rule declined_makes")
        if pick == "stop":
            raise GridError("stopped by you - the declined-makes note is missing")
        rules["declined_makes"] = set(LAST_KNOWN["declined_makes"]) if pick == "last" else set()
        warnings.append("the CV note that declines a make across the system was not found: " + ("last month's rule (Bharat Benz declined) is used" if pick == "last" else "no make is declined"))
    if rules["aotp_copy"] is None:
        pick = ask.choose("the CV note that says where the STP payout of a segment comes from was not found",
                          [("Keep last month's rule: the AOTP matrix for the segments it lists, the comprehensive payout for the others", "last"), ("Write STP rows only for the segments the AOTP matrix lists", "only"), ("Stop", "stop")],
                          question="I can't find the CV note about AOTP payouts ('for segments not mentioned in the AOTP grid refer to CV Overall'). What should the STP rows of the other segments use?", short="AOTP rule", memo="rule aotp_copy")
        if pick == "stop":
            raise GridError("stopped by you - the AOTP note is missing")
        rules["aotp_copy"] = pick == "last"
        warnings.append("the CV note about AOTP payouts was not found: " + ("last month's rule is used" if pick == "last" else "STP rows are written only for the segments the AOTP matrix lists"))
    return rules


NOTE_SEGMENTS = [      # words of a note -> the rows it concerns
    (r"tractor", lambda d: d["_seg"].str.startswith("tractor")),
    (r"school\s*bus|staff\s*bus|\bbus", lambda d: d["_fam"] == "bus"),
    (r"taxi", lambda d: d["_fam"] == "taxi"),
    (r"pcv\s*3\s*w|passenger", lambda d: d["_fam"] == "pcv3w"),
    (r"gcv\s*3\s*w|3\s*w", lambda d: d["_fam"] == "gcv3w"),
    (r"garbage|maruti|scv|bolero|supro|jeeto|3\.5\s*ton|ace\b", lambda d: (d["_fam"] == "gcv4w") & (pd.to_numeric(d["cc_max"], errors="coerce") <= 3500.02)),
    (r"crane|misd|misc|mixer|mobile plant", lambda d: d["_fam"] == "miscd"),
    (r"tanker|hazardous", lambda d: d["make_model_class"] == "Tanker"),
    (r"pcv\s*2\s*w", lambda d: d["_fam"] == "pcv2w"),
]


def note_mask(note, df):
    """the rows a note may affect (a superset): the segments it names, narrowed to STP rows when it speaks of AOTP; every row of its workbook when it names none"""
    mine = (df["role"] == note.role) if note.role != "tw" else df["role"].isin(["tw", "tw_new"])
    text = note.text.lower()
    hit = np.zeros(len(df), dtype=bool)
    named = False
    for rx, fn in NOTE_SEGMENTS:
        if re.search(rx, text):
            hit |= np.asarray(fn(df), dtype=bool)
            named = True
    if note.role == "cv" and re.search(r"aotp", text):
        hit = (hit if named else np.ones(len(df), dtype=bool)) & np.asarray(df["sub_product"] == "STP", dtype=bool)
        named = True
    return np.asarray(mine, dtype=bool) & (hit if named else True)


# ---------------------------------------------------------------------------------------------------------------------------------- loading the workbooks
ROLE_NAMES = {"cv": "CV grid", "pc": "Private Car grid", "tw": "Two-Wheeler grid", "tw_new": "new Two-Wheeler (1+5) grid"}


def load_grids(specs, ask, log=say):
    """specs = [(role hint or None, path)] -> {role: (path, workbook)}.  Each workbook is opened and recognised by what its sheets say; a file given for a role that it does not hold is refused."""
    found = {}
    for hint, path in specs:
        log(f"Reading {os.path.basename(str(path))}...")
        path, wb = open_file(ask, path, hint and ROLE_NAMES[hint] or "the ICICI workbook", read_workbook, EXCEL_EXTS)
        roles = classify_workbook(wb)
        if not roles:
            raise GridError(f"{os.path.basename(path)} holds none of the ICICI grids (no CV segment matrix, Private Car grid, Two-Wheeler grid or new Two-Wheeler sheets) - is it the right file?")
        if hint:
            if hint not in roles:
                raise GridError(f"{os.path.basename(path)} was given as the {ROLE_NAMES[hint]} but its sheets look like: {', '.join(ROLE_NAMES[r] for r in sorted(roles))}")
            roles = {hint}
        for role in sorted(roles):
            if role in found:
                pick = ask.choose(f"two workbooks hold the {ROLE_NAMES[role]}: {os.path.basename(found[role][0])} and {os.path.basename(path)}",
                                  [(f"Use {os.path.basename(found[role][0])}", "first"), (f"Use {os.path.basename(path)}", "second")], question=f"Two files hold the {ROLE_NAMES[role]}. Which one is this month's?", short=f"which {role} grid")
                if pick == "second":
                    found[role] = (path, wb)
            else:
                found[role] = (path, wb)
    if not found:
        raise GridError("no workbook given - pass --cv-grid, --pc-grid, --tw-grid, --tw-new-grid (or --grid <file>)")
    return found


VERTICAL_ARG = [None]       # --vertical: one insurer_vertical for every row
FROM_DATE_ARG = {}          # role -> its own from_date (--cv-from-date ...), DD/MM/YYYY


def settle_duplicates(df, key_cols, warnings):
    """Rows with the same key: the same payin twice is one row; two grid cells giving one entry different payins: the LOWEST is written (the user's rule, 27 Oct 2026); each such entry is listed in LAST_LOWEST."""
    global LAST_LOWEST
    LAST_LOWEST = []
    keys = df[key_cols].astype(str).agg("|".join, axis=1)
    dup = keys.duplicated(keep=False)
    if not dup.any():
        return df
    value = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate"]].astype(float).sum(axis=1)
    drop = []
    for _, idx in df[dup].groupby(keys[dup], sort=False).groups.items():
        idx = list(idx)
        best = min(idx, key=lambda i: (value[i], idx.index(i)))
        drop.extend(i for i in idx if i != best)
        found = list(dict.fromkeys(fmt(value[i]) for i in idx))
        if len(found) > 1:
            row = df.loc[best]
            LAST_LOWEST.append(dict(product=row["product"], sub_product=row["sub_product"], rto=row["new_rto_list"], makes=row["new_vehicle_makes"], fuel=row["fuel_type"],
                                    age=f"{fmt(row['vehicle_age_min'])}-{fmt(row['vehicle_age_max'])}", payins=" / ".join(found), written=fmt(value[best])))
    if LAST_LOWEST:
        warnings.append(f"{len(LAST_LOWEST)} entries had two different payins in the grid: the lowest is written (listed in the sheet 'Lowest rate chosen')")
    return df.drop(index=drop)


def fill_columns(df, dates):
    """the constant columns, the payout (pi - 7, never below 0) and the column order"""
    df = df.copy()
    for c in ("pi_od_rate", "pi_tp_rate", "pi_net_rate"):
        df[c] = df[c].astype(float).map(lambda x: round_half_up(x))
        df[c.replace("pi_", "po_")] = df[c].map(lambda x: round_half_up(max(x - PO_CUT, 0.0)) if x > 0 else 0.0)
    fam = df["role"].map({"cv": "cv", "pc": "pc", "tw": "tw", "tw_new": "tw"})
    df["id"], df["insurance_company"] = ROW_ID, INSURANCE_COMPANY
    df["insurer_vertical"] = VERTICAL_ARG[0] or fam.map(INSURER_VERTICAL)
    for c in ("pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_flat_amount", "pi_vli", "po_flat_amount"):
        df[c] = 0.0
    df["po_type"], df["to_date"], df["user_id"], df["veh_use"], df["remarks"] = df["pi_type"], dates[1], USER_ID, "", ""
    df["from_date"] = [FROM_DATE_ARG.get(r, dates[0]) for r in df["role"]]
    df["tariff_min"] = df["tariff_min"].astype(float)
    return df


def _short(text):
    t = re.sub(r"\s+", " ", str(text)).strip()
    return t if len(t) <= MAX_NOTE_CHARS else t[:MAX_NOTE_CHARS - 3] + "..."


def build(grids, from_date, to_date, log=say, ask=None, loaded=None):
    """Read the workbooks and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    `grids` = [(role hint or None, path)]; from_date / to_date are datetime.date values, written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever a grid itself is missing something.  The notes are never asked about: what they say is applied, and what cannot be applied is flagged in the remarks column."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    warnings = []
    loaded = loaded or load_grids(grids, ask, log)
    masters = load_masters(ask)
    review = ManualReview()
    ctx = Ctx(masters, warnings, ask, dates)
    notes, extra_sheets = [], {}
    done = []
    if "cv" in loaded:
        path, wb = loaded["cv"]
        comp, aotp = pick_cv_matrices(wb, ask, warnings, log)
        skip = {m.name for m in (comp, aotp) if m is not None}
        cc_name, ctx.cc_entries = read_council_calls(wb, skip)
        ctx.places, ctx.subs, n_sources = read_places(wb)
        if WRITE_COUNCIL_CALLS and ctx.cc_entries:
            ctx.cc_places = read_cc_places(wb)
            if any(e.get("twin_rates") for e in ctx.cc_entries):
                warnings.append("the Council Call list holds its COA % column twice with different numbers: the lowest of each entry is written")
            for e in ctx.cc_entries:
                rule, why = parse_cc_rule(e)
                if rule:
                    ctx.cc_rules.append(rule)
                else:
                    ctx.cc_refused[e["row"]] = why
        neg_name, negative = read_negative_list(wb)
        nn = read_notes(wb)
        notes += [Note("cv", s, r, t) for s, r, t in nn]
        if not nn:
            warnings.append("the CV workbook has no notes sheet: the declined-makes and AOTP rules are asked about")
        rules = read_cv_rules(notes, ask, warnings, log)
        ctx.makes = MakeNames(masters, rules["declined_makes"])
        if not n_sources:
            warnings.append("the CV workbook has no RTO list / Negative RTO list / Council Call sheet to name places from: a cell that names a district or a sub-cluster is listed, not converted")
        if aotp is None:
            warnings.append("no AOTP matrix was found in the CV workbook: the STP rows of the AOTP segments (LCV, MHCV) are not written; the other segments take the comprehensive payout")
        ctx.copy_off = not rules["aotp_copy"]
        emit_cv(ctx, comp, aotp, ask)
        for m in (comp, aotp):
            for j, h in (m.ignored if m is not None else ()):
                ask.decide(f"CV sheet '{m.name}': column {col_letter(j + 1)} '{h}' is no segment (your own RTO column?) - not used; new_rto_list carries the grid's cluster names")
        if not cc_name:
            warnings.append("the CV workbook has no Council Call list: the cells that say CC cannot be listed next to its entries")
        if not neg_name:
            warnings.append("the CV workbook has no Negative RTO list: no row is flagged for negative RTOs")
        if cc_name:
            log(f"  Council Call list '{cc_name}': {len(ctx.cc_entries)} entries"
                + (f" ({len(ctx.cc_rules)} Active and read: written into the upload where the cell says CC, flagged)" if WRITE_COUNCIL_CALLS else " (listed for the cells that say CC; not turned into rates)"))
        if neg_name:
            log(f"  Negative RTO list '{neg_name}': {len(negative)} RTOs still negative (flagged on the rows of their segment and state)")
        ctx.negative = negative
        done.append("cv")
    if "pc" in loaded:
        t = find_pc_grid(loaded["pc"][1], ask, warnings, log)
        emit_pc(ctx, t, ask)
        notes += [Note("pc", s, r, tx) for s, r, tx in read_notes(loaded["pc"][1])]
        done.append("pc")
    if "tw" in loaded:
        wb = loaded["tw"][1]
        emit_tw_old(ctx, find_tw_old(wb, ask, warnings, log), ask)
        tw_notes = [Note("tw", s, r, tx) for s, r, tx in read_notes(wb)]
        apply_scooter_discount(ctx, wb, tw_notes, warnings, ask)
        notes += tw_notes
        done.append("tw")
    if "tw_new" in loaded:
        emit_tw_new(ctx, find_tw_new(loaded["tw_new"][1], ask, warnings, log), ask)
        done.append("tw_new")
    if not ctx.rows:
        raise GridError("nothing to write - no table of the workbooks could be read")
    log(f"Converted: {', '.join(ROLE_NAMES[r] for r in done)}")
    for sheet, h in ctx.unknown_cols:
        warnings.append(f"column '{h}' of sheet '{sheet}' is not a segment this script knows: nothing is written for it")
        ctx.skip("cv", sheet, f"column {h}", h, "", "column header not recognised as a segment")

    df = pd.DataFrame(ctx.rows)
    df = df.explode("_fuels").rename(columns={"_fuels": "fuel_type"}).reset_index(drop=True)
    df["_flags"] = df["_flags"].map(tuple)
    df = split_zd_both(df)                                           # 'with and without ZD' = one row with zero dep and one without (the user, 2 Dec 2026)
    df = settle_duplicates(df, KEY_COLUMNS, warnings).reset_index(drop=True)
    df = fill_columns(df, dates)

    flag_texts = {}
    for i, fl in enumerate(df["_flags"]):
        for text in fl:
            flag_texts.setdefault(text, []).append(i)
    for text, idx in sorted(flag_texts.items(), key=lambda kv: -len(kv[1])):
        mask = np.zeros(len(df), dtype=bool)
        mask[idx] = True
        review.flag(_short(text), mask)
    # the Negative RTO list: the RTOs of a state that are still negative for a segment (the cluster rate does not apply there) - flagged on the rows of that segment's family in the cluster(s) of that state
    if "cv" in loaded and ctx.negative:
        flag_negative(ctx, df, review)
    # the notes nobody understood: standing ones are dropped, the rest flagged on the rows they may affect
    leftovers = []
    for n in notes:
        text = re.sub(r"\s+", " ", n.rest if n.used else n.text).strip(" *.-:")
        if not n.used:
            leftovers.append((n, text))
    unknown = unknown_notes([t for n, t in leftovers], STANDING_NOTES, min_len=MIN_NOTE_CHARS)
    for n, text in leftovers:
        if text in unknown:
            review.flag(_short(text), note_mask(n, df))
    zero_others = sum(1 for e in ctx.not_written if str(e["reason"]).startswith("OTHERS:0%"))
    if zero_others:
        ask.decide(f"{zero_others} CV cell(s) say OTHERS:0% (everything else declined): no zero card is written for it (WRITE_OTHERS_ZERO = False, as in your October upload; confirmed 4 Nov 2026) - listed in the sheet 'Not written'")
    if ctx.cc_cells and not WRITE_COUNCIL_CALLS:
        ask.decide(f"{len(ctx.cc_cells)} CV cell(s) say CC (council call): the rate they state (OTHERS:n%) is written and flagged; the Council Call entries are listed in the sheet 'Council call cells', not turned into rates")
    elif ctx.cc_cells:
        done_rows = [e for e in ctx.cc_entries if ctx.cc_log.get(e["row"], {}).get("rows")]
        ask.decide(f"{len(ctx.cc_cells)} CV cell(s) say CC (council call): the rate they state (OTHERS:n%) is written for the vehicles no entry takes; {len(done_rows)} of {len(ctx.cc_entries)} Council Call "
                   f"entries are written into the upload ({sum(ctx.cc_log[e['row']]['rows'] for e in done_rows):,} rows, each flagged; your choice of 30 Nov 2026) - every entry and what became of it: sheet 'Council calls'")
        unwritten = [e["id"] or "(no ID)" for e in ctx.cc_entries if re.fullmatch(r"\s*active\s*", e["status"], re.I) and not ctx.cc_log.get(e["row"], {}).get("rows")]
        if unwritten:
            warnings.append(f"{len(unwritten)} Active Council Call entries are NOT written (reasons in the sheet 'Council calls'): {', '.join(dict.fromkeys(unwritten))}")
    ask.decide("insurer_vertical = " + ", ".join(sorted(df["insurer_vertical"].unique())) + " on every row (your choice of 4 Nov 2026" + ("; --vertical" if VERTICAL_ARG[0] else "") + ")")
    add_sheet("Not written", pd.DataFrame(ctx.not_written).drop_duplicates() if ctx.not_written else None)
    add_sheet("Council calls", council_rules_sheet(ctx) if WRITE_COUNCIL_CALLS else None)
    add_sheet("Council call cells", council_sheet(ctx))
    global LAST_NOT_WRITTEN
    LAST_NOT_WRITTEN = list(ctx.not_written)
    globals()["MASTER_SHEET"] = "the grids"
    df = df.drop(columns=[c for c in df.columns if c.startswith("_") or c == "role"])
    check_names(df, review, masters, log)                                # every RTO / make group written must be in the master lists
    review.report(df, log)                                               # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


LAST_NOT_WRITTEN = []


NEG_FAMILY = [(r"tractor", lambda d: d["_seg"].str.startswith("tractor")), (r"gcv\s*3w", lambda d: d["_fam"] == "gcv3w"), (r"pcv\s*3w", lambda d: d["_fam"] == "pcv3w"),
              (r"taxi", lambda d: d["_fam"] == "taxi"), (r"bus", lambda d: d["_fam"] == "bus"),
              (r"hcv|mhcv|>\s*40|12|20|40", lambda d: (d["_fam"] == "gcv4w") & (pd.to_numeric(d["cc_min"], errors="coerce") >= 7500)),
              (r"lcv|scv|3\.5|7\.5", lambda d: (d["_fam"] == "gcv4w") & (pd.to_numeric(d["cc_max"], errors="coerce") <= 12000.02))]


def flag_negative(ctx, df, review):
    """Rows of the segments and clusters in which the Negative RTO list still names RTOs: the cluster rate does not apply in those RTOs (the portal cannot take single RTOs out of a cluster rate)."""
    by = {}
    for e in ctx.negative:
        fam = next((i for i, (rx, _) in enumerate(NEG_FAMILY) if re.search(rx, e["segment"].lower())), None)
        if fam is not None:
            by.setdefault((fam, e["state"]), []).append(e)
    clusters = sorted({c for c in df["_cl"].dropna().unique() if isinstance(c, str)})
    for (fam, state), entries in sorted(by.items(), key=lambda kv: str(kv[0])):
        mine = [c for c in clusters if cluster_in_state(c, state)]
        if not mine:
            continue
        mask = np.asarray(NEG_FAMILY[fam][1](df), dtype=bool) & np.asarray(df["_cl"].isin(mine), dtype=bool) & np.asarray(df["role"] == "cv", dtype=bool)
        seg = sorted({e["segment"] for e in entries})
        names = sorted({e["district"] or e["rto"] for e in entries if e["district"] or e["rto"]})
        review.flag(_short(f"Negative RTO list: {len(entries)} RTO(s) of {state} are still negative for {' / '.join(seg)} ({', '.join(names[:6])}{' ...' if len(names) > 6 else ''}): the cluster rate does not apply there"), mask)


def council_sheet(ctx):
    """the cells that say CC (cluster, segment, policy, the cell's text) next to the Council Call entries of the cluster's state that are not revoked ('Council calls' says what became of each)"""
    if not ctx.cc_cells:
        return None
    out = []
    for c in ctx.cc_cells:
        hits = [e for e in ctx.cc_entries if cluster_in_state(c["cluster"], e["state"]) and not re.search(r"revoked", e["status"], re.I)]
        for e in hits or [None]:
            row = dict(cluster=c["cluster"], segment=c["segment"], policy=c["policy"], cell=c["cell"])
            if e:
                row.update(cc_id=e["id"], cc_state=e["state"], cc_tonnage=e["tonnage"][:100], cc_age=e["age"], cc_transaction=e["txn"], cc_make=e["make"], cc_location=e["loc"], cc_policy=e["pol"],
                           cc_rate=e["coa"], cc_status=e["status"], cc_remark=e["remark"][:100])
            out.append(row)
    return pd.DataFrame(out)


# %% ---------------------------------------------------------------- OUTPUT AND CHECKS
def fmt(x):
    x = round(float(x), RATE_DECIMALS)
    return str(int(x)) if x == int(x) else repr(x)


def to_csv_frame(df):
    out = df.copy()
    for c in NUMERIC_COLUMNS:
        out[c] = out[c].map(fmt)
    return out


def key_of(d, cols=None):
    """the comparison key of a frame of upload rows: numbers to 4 decimals, make and RTO names without regard to capitals or order ('MAHINDRA' of an old upload = 'Mahindra' of the master)"""
    d = d.copy()
    for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max"):
        d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
    for c in ("new_vehicle_makes", "new_rto_list"):
        d[c] = d[c].astype(str).str.lower().map(lambda s: ",".join(sorted(t.strip() for t in s.split(","))))
    d["add_tnc"] = d["add_tnc"].astype(str).str.replace(r"[^\x00-\x7f]", "-", regex=True).str.strip()
    return d[cols or KEY_COLUMNS].astype(str).agg("|".join, axis=1)


def diff_against_reference(df, ref_path, log=say):
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")
    # an earlier upload covers some of the products only (CV, or Private Car + Two-Wheeler): compare the products it has
    mine = mine[mine["product"].isin(set(ref["product"]))].reset_index(drop=True)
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
    cl_new = sorted(set(mine["new_rto_list"]) - set(ref["new_rto_list"]))
    cl_old = sorted(set(ref["new_rto_list"]) - set(mine["new_rto_list"]))
    if cl_new:
        log(f"    RTO lists not in the earlier upload ({len(cl_new)}): {cl_new[:6]}{' ...' if len(cl_new) > 6 else ''} - their RTO groups must exist in the portal")
    if cl_old:
        log(f"    RTO lists in the earlier upload but not in this grid ({len(cl_old)}): {cl_old[:6]}{' ...' if len(cl_old) > 6 else ''}")
    return len(only_new), len(only_ref), int(changed.sum())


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
    log(f"Rows that repeat a key (two grid cells, two payouts: only the lowest is written): {int(df.duplicated(KEY_COLUMNS).sum())}")
    pi = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate"]].max(axis=1)
    po = df[["po_od_rate", "po_tp_rate", "po_net_rate"]].max(axis=1)
    log(f"PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {int(((pi > 0) & (po == 0)).sum())}")
    if LAST_NOT_WRITTEN:
        n = len(LAST_NOT_WRITTEN)
        log(f"Cells / columns NOT converted (listed in the sheet 'Not written' of the review workbook): {n}")
        why = {}
        for e in LAST_NOT_WRITTEN:
            key = re.sub(r"\(clause .*", "", e["reason"]).split(":")[0][:80]
            why[key] = why.get(key, 0) + 1
        for k, v in sorted(why.items(), key=lambda kv: -kv[1])[:8]:
            log(f"  {v:>5}  {k}")
    for w in unique_warnings(warnings):
        log(f"WARNING: {w}")
        RUN_WARNINGS.append(w)
    return df


def main(grids, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None):
    ask = ask or Asker()
    loaded = load_grids(grids, ask, log)
    df, warnings = build(grids, from_date, to_date, log, ask, loaded=loaded)
    df = report(df, warnings, log, ask)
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
    suffix = "" if set(loaded) >= {"cv", "pc", "tw", "tw_new"} else "_" + "_".join(r.upper() for r in ("cv", "pc", "tw", "tw_new") if r in loaded)
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"ICICI_UPLOAD_{from_date:%Y-%m}{suffix}.csv"), ask, log)
    log(f"\nWrote {out_path}")
    return out_path


# %% ---------------------------------------------------------------- ENTRY POINTS
def collect_uploads(ask):
    """Colab: upload the files; asks again if nothing usable came up. Returns ([workbooks], earlier upload or None)."""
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
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return books, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the ICICI workbooks (CV, Private Car, Two-Wheeler, new Two-Wheeler - any of them) and, optionally, an earlier upload (.csv) to compare with")
    try:
        books, ref = collect_uploads(ask)
        say(f"\nFiles received: workbooks = {books}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main([(None, b) for b in books], from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("icici_grid_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="ICICI Lombard CV / Private Car / Two-Wheeler grids -> ICICI upload CSV")
    ap.add_argument("--grid", action="append", default=[], help="an ICICI workbook (.xlsx); repeat for several - each is recognised by what its sheets say")
    ap.add_argument("--cv-grid", help="the CV grid workbook")
    ap.add_argument("--pc-grid", help="the Private Car grid workbook")
    ap.add_argument("--tw-grid", help="the Two-Wheeler grid workbook (sheet 'TW Old')")
    ap.add_argument("--tw-new-grid", help="the new Two-Wheeler (1+5) workbook, one sheet per OEM")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    for role in ("cv", "pc", "tw", "tw-new"):
        ap.add_argument(f"--{role}-from-date", help=f"from_date of the {role} workbook's rows, when it differs from --from-date")
    ap.add_argument("--vertical", help="insurer_vertical for every row (default: ICICI-RB-Offline, the user's choice of 4 Nov 2026)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    VERTICAL_ARG[0] = a.vertical
    try:
        specs = [(role, clean_path(p)) for role, p in (("cv", a.cv_grid), ("pc", a.pc_grid), ("tw", a.tw_grid), ("tw_new", a.tw_new_grid)) if p]
        specs += [(None, clean_path(p)) for p in a.grid]
        if not specs and ask.interactive:
            while True:
                try:
                    p = ask_file(ask, "", "Path of an ICICI workbook (CV, Private Car, Two-Wheeler or new Two-Wheeler) - you can drag the file into this window; press Enter when you have given them all:",
                                 exts=EXCEL_EXTS, blank_ok=bool(specs))
                except NeedsAnswer:
                    break
                if not p:
                    break
                specs.append((None, clean_path(p)))
        if not specs:
            sys.exit("STOPPED - no workbook given: pass --cv-grid / --pc-grid / --tw-grid / --tw-new-grid (or --grid <file>)")
        for _, p in specs:
            if not os.path.isfile(p):
                raise GridError(f"workbook not found: {p}")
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
        for role in ("cv", "pc", "tw", "tw_new"):
            own = getattr(a, f"{role}_from_date")
            if own:
                FROM_DATE_ARG[role] = parse_ddmmyyyy(own).strftime("%d/%m/%Y")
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
        main(specs, from_date, to_date, a.out, ref, ask=ask)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("icici_grid_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
