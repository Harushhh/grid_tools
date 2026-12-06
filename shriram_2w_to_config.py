"""
Shriram General Insurance two-wheeler grid -> Shriram upload CSV
================================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (NN).csv") from the workbook Shriram circulates for two-wheelers every
month ("Shriram - 2W NEWROLLOVER OCT 26.xlsx").  Rates come only from that workbook.  (The private-car / commercial grid is another file with its
own script, shriram_broker_grid_to_config.py.)

What the workbook holds and how it becomes rows (checked against the August 2026 upload "SGIC TW.csv" and the September 2026 working file)
------------------------------------------------------------------------------------------------------------------------------------------
* "New Business - 2W": STATE | MANUFACTURER | BODY TYPE | POLICY TYPE | CONDITION | DIS % | Average Net PO (Converted) | UW'S CONDITION | CHANGE DATE.
  (The headers BODY TYPE and POLICY TYPE are swapped in the workbook: BUNDLE is the policy, BIKE / EV / SCOOTY-MOPED the body.)  Each row becomes
  1+5 / New rows, On Net, payin = the Average Net PO, tariff_max = DIS + 0.01 (DIS 0 with payout 0 = 100.01), age 0-99, po = pi - 7 (never below 0).
    BIKE "Less than or equal to 180CC" -> Petrol, class BIKE, cc 0-180.01      SCOOTY/MOPED -> Petrol, class SCOOTER      EV -> Electric, one row per class
    MANUFACTURER  -> the master's make groups (RE = ROYAL, BAJAJ AUTO = BAJAJ, SIMPLE ENERGY = SIMPLE_ENERGY ...)
    "WITHDRAW" in the payout (+ "Grid withdrawn w.e.f ..."): no row, listed in the review workbook next to the upload.
* "ROLLOVER 2W (1+1)": RTO STATE | BODY TYPE | MANUFACTURER (ALL EXCL. TVS / TVS) | CC | AGE (6 to 15) | DISCOUNT (%) | NPO(%) / FIXED | POLICY TYPE | CONDITION.
    POLICY TYPE P -> 1+1 (package) / Renew, On Net, tariff_max = DISCOUNT + 0.01       L -> STP / Renew, On TP, tariff 0-100.01
    AGE "6 to 15"  -> vehicle_age_min / max 5.01 - 15.01 (ages 6..15; the portal's band is [min, max))
    NPO: "35" = plain, "35 ON OD" = On OD 35, "IRDA" = On OD 15 (the IRDA cap, as in the broker-grid script; none on STP),
         "Rs. 250" = a fixed rupee amount: a flat card (pi_flat_amount 250, rates 0; pi_type by policy: STP On TP, 1+1 On Net), payout amount = 70% of the payin amount, flagged in remarks.
    CC "UPTO 150" / "ABOVE 150" -> cc 0-150.01 / 150.01-99999.
    MANUFACTURER: ALL EXCL. TVS -> TW_ALL_EX_TVS (the name of the September working file; not in the master export of 25 Oct, so it is flagged and listed),
                  TVS -> TVS_EX_APACHE (the sheet "TW decline make model" declines Bajaj Pulsar & Apache, and super bikes: T&C "EX:Super bikes" on bike rows).
* RTO scope.  The STATE column names an area (a state, AS/TR, AP/Telangana, Mumbai / ROM / Delhi-NCR ...).  The RTOs declined for every product (the sheet "PAN India"
  of the broker grid, --broker-grid; a built-in copy of October 2026 otherwise) and the row's own condition ("HR38/HR51/HR55 are excluded", "Excluding OD-01,13",
  "UP - 14, 16, 37, HR -26, 38 ..." = only these RTOs) are taken out of the area; the upload then names the RTO group of the master that holds EXACTLY the remaining
  RTOs (same method as the broker-grid script).  If the master has no such group the row is written for the whole area and flagged, and the group is listed.
* Two grid rows that give one entry (the same card key) different payins: the LOWEST is written (the user, 27 Oct 2026); each such entry is listed in the sheet 'Lowest rate chosen' of the review workbook (next to the upload CSV).
* Not converted: the sheet "TW SAOD" (a warning says how many rows), the "Payout reduced w.e.f" notes (the values are already the reduced ones).
  Whatever text this script does not understand is NEVER guessed at: the rows carry  Manual Review Required: [text]  in the remarks column.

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
Paste this whole file into one cell (or upload it and `%run shriram_2w_to_config.py`) and run it.  Upload the two-wheeler workbook (and, optionally, the
Shriram broker grid and an earlier upload CSV to get a diff report).  It then asks for from_date and to_date (DD/MM/YYYY), writes them into every row,
and downloads SHRIRAM_TW_UPLOAD_<yyyy-mm>.csv.  The master workbooks (RTO / make-model) must be in a `master` folder next to the script.

Command line
------------
    python shriram_2w_to_config.py [--grid <2W workbook.xlsx>] [--broker-grid <broker grid.xlsx>] [--from-date 01/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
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
ROW_ID = 1                                       # the portal's export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 2
IRDA_RATE = 15.0                                 # a payout cell that says IRDA = the IRDA cap on OD (as in the Shriram broker-grid script)
CC_OPEN_END = 99999
AGE_OPEN_END = 99
TARIFF_STP = (0, 100.01)                         # STP rows carry no discount band
SC_RANGE = (0, 999)
HEADER_SCAN_ROWS = 12
MAX_NOTE_CHARS = 500
PRODUCT = "TW"
AGE_NEW = (0, AGE_OPEN_END)                      # New Business (1+5 bundle): every age

NB_SHEETS = ["New Business - 2W", "New Business 2W", "New Business"]
ROLLOVER_SHEETS = ["ROLLOVER 2W (1+1)", "ROLLOVER 2W", "ROLLOVER"]
SAOD_SHEET = "TW SAOD"
DECLINE_SHEET = "TW decline make model"
DECLINED_SHEET = "Declined-Excluded"            # sheets of the Shriram BROKER grid (a separate workbook); only PAN India is used here
PAN_SHEET = "PAN India"
# the side tables are found by their column headers, not by the sheet's name or the columns' places (shared helpers `find_tables` / `pick_table`)
DECLINED_FIELDS = {"product": ["product"], "state": ["rto state", "state"], "code": ["rto code", "rto codes", "code"], "name": ["rto name", "city"], "remarks": ["remarks", "remark"]}
DECLINED_REQUIRED = ("product", "code")
PAN_FIELDS = {"code": ["declined rto", "decline rto", "declined rto code"], "city": ["decline rto city", "declined rto city", "city"], "state": ["state"], "product": ["product"]}
PAN_REQUIRED = ("code", "product")

# ---- areas: the STATE column -> the RTOs it stands for.  A piece is ("codes", letters) = every RTO of the master's ALLINDIA list whose code starts
# with one of the letters, or ("group", master RTO group).  A multi-state label is written as a comma list of its pieces (AS,TR).
def _L(*letters):
    return ("codes", tuple(letters))


def _G(name):
    return ("group", name)


ALL_INDIA = "ALLINDIA"                           # the master group of every RTO
NCR_GROUP = "SHRIRAM_JUNE26_Delhi_NCR"
MUMBAI_GROUP = "SHRIRAM_JUNE26_Mumbai"
ROM_GROUP = "SHRIRAM_JUNE26_ROM"
STATE_AREAS = {
    "ANDHRA PRADESH": [_L("AP")],
    "AP/TELANGANA": [_L("AP"), _L("TG", "TS")],
    "ASSAM": [_L("AS")],
    "TRIPURA": [_L("TR")],
    "ASSAM/TRIPURA": [_L("AS"), _L("TR")],
    "BIHAR": [_L("BR")],
    "CHANDIGARH": [_L("CH")],
    "CHATTISGARH": [_L("CG")],
    "CG": [_L("CG")],
    "DAMAN AND DIU / DADRA AND NAGAR HAVELI": [_L("DD"), _L("DN")],
    "DELHI": [_L("DL")],
    "DELHI/NCR": [_G(NCR_GROUP)],
    "NCR": [_G(NCR_GROUP)],
    "GOA": [_L("GA")],
    "GUJARAT": [_L("GJ")],
    "HARYANA": [_L("HR")],
    "HIMACHAL": [_L("HP")],
    "HIMACHAL PRADESH": [_L("HP")],
    "J&K": [_L("JK")],
    "J & K": [_L("JK")],
    "JHARKHAND": [_L("JH")],
    "KARNATAKA": [_L("KA")],
    "KERALA": [_L("KL")],
    "KERELA": [_L("KL")],
    "MH": [_L("MH")],
    "MAHARSHTRA": [_L("MH")],
    "MAHARASHTRA": [_L("MH")],
    "MADHYA PRADESH": [_L("MP")],
    "MP": [_L("MP")],
    "MP/CG": [_L("MP"), _L("CG")],
    "MUMBAI": [_G(MUMBAI_GROUP)],
    "ROM": [_G(ROM_GROUP)],
    "ODISHA": [_L("OD", "OR")],
    "PONDICHERRY": [_L("PY")],
    "PUNJAB": [_L("PB")],
    "RAJASTHAN": [_L("RJ")],
    "TAMILNADU": [_L("TN")],
    "TAMIL NADU": [_L("TN")],
    "TAMILNADU & PONDICHERRY": [_L("TN"), _L("PY")],
    "TELANGANA": [_L("TG", "TS")],
    "UK": [_L("UK", "UA")],
    "UTTAR PRADESH": [_L("UP")],
    "UTTARANCHAL-AA": [_G("SHRIRAM_JUNE26_UTTARANCHAL-AA")],
    "UTTARANCHAL-KS": [_G("SHRIRAM_JUNE26_UTTARANCHAL-RSD")],          # the grid says KS, the portal's group is called RSD (same RTOs)
    "WEST BENGAL": [_L("WB")],
}
MH_SPLIT = [_G(MUMBAI_GROUP), _G(ROM_GROUP)]     # Maharashtra minus some Mumbai RTOs = the Mumbai group without them + the rest of Maharashtra
# among master groups that hold exactly the same RTOs, the one whose name starts with the first matching prefix is written
RTO_NAME_PREFERENCE = ("SHRIRAM_JUNE26", "SHRIRAM", "SGIC")
RTO_NAME_AVOID = ("HDFC", "ICICI", "LIBERTY", "MAGMA", "ROYAL", "RELIANCE", "CHOLA", "GODIGIT", "BAJAJ")
# RTOs Shriram declines on every product (the sheet "PAN India" of the October 2026 broker grid).  Used only when no broker grid is given with --broker-grid.
STANDING_PAN = {"MP": ("MP06", "MP07", "MP30"), "HR": ("HR61", "HR16", "HR17", "HR18", "HR19", "HR84", "HR48"), "UP": ("UP75", "UP82", "UP84"), "RJ": ("RJ05",)}
STANDING_WHOLE = ("NL", "ML", "AR", "SK", "MZ", "MN")

# ---- make groups of the portal (new_vehicle_makes)
MAKE_TOKENS = {"RE": "ROYAL", "ROYAL ENFIELD": "ROYAL", "BAJAJ": "BAJAJ", "BAJAJ AUTO": "BAJAJ", "HERO": "HERO", "HONDA": "HONDA", "SUZUKI": "SUZUKI",
               "YAMAHA": "YAMAHA", "PIAGGIO": "PIAGGIO", "ATHER": "ATHER", "AMPERE": "AMPERE", "OLA": "OLA", "KOMAKI": "KOMAKI",
               "SIMPLE ENERGY": "SIMPLE_ENERGY", "TVS": "TVS"}
MAKES_ALL_EX_TVS = "TW_ALL_EX_TVS"               # the rollover rows "ALL EXCL. TVS" (the name of the September 2026 working file; not yet in the master export of 25 Oct)
MAKES_TVS = "TVS_EX_APACHE"                      # the rollover rows "TVS": the sheet "TW decline make model" declines Bajaj Pulsar & Apache for everything but fresh
TNC_BIKE = "EX:Super bikes"                      # "TW decline make model": super bikes are declined; written as the T&C of the bike rollover rows (as in the August 2026 upload)
# ---- fixed rupee payouts ("Rs. 250" in NPO(%) / FIXED): the portal's rate card keeps them in pi_flat_amount / po_flat_amount.  The pi_type of such a card is the one of the policy
# (the user's mapping, 27 Oct 2026: STP = On TP, 1+1 and 1+3 = On Net, SAOD = On OD); the rate columns stay 0 and the amount goes into the flat column.
WRITE_FLAT_AMOUNTS = True                        # False = no row for a fixed rupee amount (listed in the not-written file)
FLAT_PI_TYPES = {"stp": "On TP", "pkg": "On Net", "b15": "On Net", "b13": "On Net", "saod": "On OD"}
FLAT_PO_SHARE = 0.70                             # po_flat_amount = 70% of pi_flat_amount (the user, 27 Oct 2026: a payin of 100 pays out 70)
FLAT_NOTE = ("fixed rupee payout: written as a flat card (pi_flat_amount / po_flat_amount, rates 0); the payout amount is 70% of the payin amount "
             "(FLAT_PO_SHARE) - confirm how the portal pays flat cards")
CC_SMALL_BIKE = (0, 180.01)                      # "Less than or equal to 180CC Vehicle only"
AGE_ROLLOVER = "6 to 15"

# ---- notes that need no action (matched when a cell CONTAINS the phrase, capitals / spaces / punctuation ignored)
STANDING_NOTES = [
    "Payout reduced w.e.f",                      # the grid values are already the reduced payouts
    "DL- ALL RTOs", "Less than or equal to 180CC Vehicle only",
]

# a row identical (key and payin) to a row of the earlier upload given with --ref keeps that row's from_date
KEEP_REF_DATES = True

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
grid_core.install(globals(), insurer="shriram", script="shriram_2w")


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
MAKE_DEFINITIONS = {MAKES_ALL_EX_TVS: ("TW_ALL", ["TVS"])}              # "ALL EXCL. TVS": every two-wheeler make of the master except the TVS ones - how master_builder.py builds the group the master lacks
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



# ---- the two rate sheets
NB_FIELDS = {            # field -> header label_keys that name it
    "state": ("state",), "maker": ("manufacturer", "make"), "body": ("bodytype",), "ptype": ("policytype",), "cond": ("condition",),
    "dis": ("dis", "discount"), "npo": ("averagenetpoconverted", "averagenetpo", "npo", "po"), "uw": ("uwscondition", "uwcondition"), "change": ("changedate",),
    "rto": WORKING_HEADERS,          # the person's RTO working list (31 Oct 2026): optional, written exactly as typed
}
NB_REQUIRED = ("state", "maker", "body", "ptype", "dis", "npo")
RO_FIELDS = {
    "state": ("rtostate", "state"), "body": ("bodytype",), "maker": ("manufacturer", "make"), "cc": ("cc",), "age": ("age",),
    "dis": ("discount", "dis"), "npo": ("npofixed", "npo", "po"), "ptype": ("policytype",), "cond": ("condition",), "blocked": ("blockedcondition", "blocked"),
    "rto": WORKING_HEADERS,          # the person's RTO working list (31 Oct 2026): optional, written exactly as typed
}
RO_REQUIRED = ("state", "body", "maker", "age", "npo", "ptype")


def find_sheet(wb, wanted, fields, required, what, ask, log=say, optional=False):
    """(sheet name, header row index, {field: column}) of the sheet called like `wanted`, else the first sheet whose header names every required field."""
    keys = {label_key(n) for n in wanted}
    order = sorted(wb.sheetnames, key=lambda n: (label_key(n) not in keys, wb.sheetnames.index(n)))
    found = []
    for name in order:
        h = find_header(sheet_rows(wb, name), fields, required)
        if h:
            found.append((name, h))
    if not found:
        if optional:
            return None
        raise GridError(f"no sheet of the workbook has the {what} header ({' | '.join(required)}) - is this the Shriram two-wheeler grid?")
    named = [f for f in found if label_key(f[0]) in keys]
    if named:
        found = named
    elif len(found) > 1:                                    # renamed, and another sheet has the same headers (TW SAOD): the sheet whose name still says 'rollover' / 'business' is it
        distinct = {w for n in wanted for w in _hwords(n) if len(w) >= 5 and w.isalpha()}
        close = [f for f in found if distinct & set(_hwords(f[0]))]
        if len(close) == 1:
            found = close
            log(f"  the {what} sheet is '{close[0][0]}': renamed, but its headers say so and its name still says '{sorted(distinct & set(_hwords(close[0][0])))[0]}'")
    if len(found) > 1:
        pick = ask.choose(f"more than one sheet looks like the {what} sheet", [(n, n) for n, _ in found],
                          question=f"More than one sheet has the {what} header. Which one is it?", short=f"{what} sheet")
        found = [f for f in found if f[0] == pick]
    name, (hdr, cols) = found[0]
    return name, hdr, cols


def _read_sheet(wb, wanted, fields, required, what, key_fields, ask, log, optional=False):
    got = find_sheet(wb, wanted, fields, required, what, ask, log, optional)
    if not got:
        return [], [f"no {what} sheet in the workbook - nothing is written for it"]
    name, hdr, cols = got
    rows = sheet_rows(wb, name)
    out, warnings = [], []
    twins = getattr(cols, "twins", {})
    for f, js in twins.items():
        from openpyxl.utils import get_column_letter
        warnings.append(f"'{name}': the payout column '{_text(rows[hdr][js[0]])}' is there {len(js)} times (columns {', '.join(get_column_letter(j + 1) for j in js)}): "
                        f"the LOWEST payin of them is written for each entry (the rows where they differ are listed in the sheet 'Twin columns')")
    for i in range(hdr + 1, len(rows)):
        r = rows[i]
        get = lambda f: r[cols[f]] if f in cols and cols[f] < len(r) else None
        variants = [{}]
        for f, js in twins.items():                         # a payin column there twice: every twin's value is a candidate; a blank twin cell is no payin
            vs = [r[j] if j < len(r) else None for j in js]
            if any(_text(v) != "" for v in vs):
                vs = [v for v in vs if _text(v) != ""]
            plain = [v for v in vs if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if len(vs) > 1 and len(plain) == len(vs):       # plain numbers: the lowest of the twins is the payin of this grid row (the key itself depends on it: DIS 0 with payout 0 = tariff to 100.01)
                if len(set(plain)) > 1:
                    TWIN_ENTRIES.append(dict(sheet=name, excel_row=i + 1, payins=" / ".join(str(v) for v in plain), written=min(plain)))
                vs = [min(plain)]
            variants = [dict(v0, **{f: v}) for v0 in variants for v in vs]
        if all(_text(variants[0].get(f, get(f))) == "" for f in key_fields):
            continue
        for extra in variants:
            out.append(dict(r=i + 1, sheet=name, **{f: (extra[f] if f in extra else (get(f) if f in ("dis", "npo") else (working_value(get(f)) if f == "rto" else norm(get(f))))) for f in fields}))
    has = "rto" in cols
    working_table(name, _text(rows[hdr][cols["rto"]]) if has else None, sum(1 for g in out if g["rto"]) if has else 0, [g["r"] for g in out if not g["rto"]] if has else [])
    log(f"'{name}': {len(out)} rate rows (header on row {hdr + 1}, columns {sorted(cols)})")
    return out, warnings


def read_new_business(wb, ask, log=say):
    return _read_sheet(wb, NB_SHEETS, NB_FIELDS, NB_REQUIRED, "New Business", ("state", "maker", "npo"), ask, log, optional=True)


def read_rollover(wb, ask, log=say):
    return _read_sheet(wb, ROLLOVER_SHEETS, RO_FIELDS, RO_REQUIRED, "Rollover", ("state", "body", "npo"), ask, log, optional=True)


def saod_rows(wb):
    """How many rate rows the sheet 'TW SAOD' has (it is not converted)"""
    name = sheet_like(wb, SAOD_SHEET, ("saod",))
    if name is None:
        return 0
    return sum(1 for r in sheet_rows(wb, name) if len(r) > 1 and any(isinstance(c, str) and re.fullmatch(r"saod", label_key(c)) for c in r))


def decline_sheet_text(wb):
    name = sheet_like(wb, DECLINE_SHEET, ("decline", "make", "model"))
    if name is None:
        return []
    return [" ".join(norm(c) for c in r if _text(c)) for r in sheet_rows(wb, name) if any(_text(c) for c in r)]


# ---- cells
def body_of(*cells):
    """(body, policy) of the two columns BODY TYPE / POLICY TYPE of the New Business sheet, whose headers are swapped in the workbook:
    BUNDLE is the policy, the other cell is the body (BIKE / EV / SCOOTY/MOPED)."""
    body, policy = None, None
    for c in cells:
        u = norm(c).upper()
        if u == "BUNDLE":
            policy = "BUNDLE"
        elif re.search(r"\bEV\b|ELECTRIC", u):
            body = "EV"
        elif re.search(r"SCOOT|MOPED", u):
            body = "SCOOTER"
        elif "BIKE" in u:
            body = "BIKE"
    return body, policy


def parse_npo(v):
    """(kind, value) of an NPO cell: ('plain', 25) / ('od', 35) for '35 ON OD' / ('irda', 15) / ('flat', 250) for 'Rs. 250'; None when it is none of them."""
    n = num(v)
    if n is not None:
        return "plain", n
    t = norm(v)
    if re.fullmatch(r"IRDA", t, re.I):
        return "irda", IRDA_RATE
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?\s*(?:ON\s+)?OD", t, re.I)
    if m:
        return "od", float(m.group(1))
    m = re.fullmatch(r"Rs\.?\s*(\d+(?:\.\d+)?)", t, re.I)
    if m:
        return "flat", float(m.group(1))
    return None


def parse_age(text):
    """'6 to 15' -> (5.01, 15.01) (ages 6..15 inclusive, the portal's [min, max) band); None if unreadable"""
    m = re.fullmatch(r"\s*(\d+)\s*(?:to|-)\s*(\d+)\s*(?:yrs?|years?)?\s*", _text(text), re.I)
    if not m:
        return None
    lo, hi = int(m.group(1)), int(m.group(2))
    return (round(lo - 1 + 0.01, 2) if lo > 0 else 0, round(hi + 0.01, 2))


def makes_of(text, flags):
    toks = [norm(t) for t in re.split(r"\s*,\s*|\s*&\s*|\s+and\s+", norm(text)) if norm(t)]
    out = []
    for t in toks:
        name = MAKE_TOKENS.get(t.upper())
        if not name:
            flags.append(f"make '{t}' is not known to this script - written as typed")
            name = t
        out.append(name)
    return ",".join(dict.fromkeys(out))


_EXCL = re.compile(r"\b(exclud\w*|except\w*|declin\w*)\b", re.I)


STATE_LETTERS = {"AN", "AP", "AR", "AS", "BR", "CG", "CH", "DD", "DL", "DN", "GA", "GJ", "HP", "HR", "JH", "JK", "KA", "KL", "LA", "LD", "MH", "ML", "MN", "MP", "MZ", "NL",
                 "OD", "OR", "PB", "PY", "RJ", "SK", "TG", "TN", "TR", "TS", "UA", "UK", "UP", "WB"}      # a "code" in a condition cell must start with one of these ('before 15th' is not RE15)


def add_odisha_twins(codes):
    return set(codes) | {"OR" + c[2:] for c in codes if c.startswith("OD")} | {"OD" + c[2:] for c in codes if c.startswith("OR")}


def scope_of(text):
    """(include, exclude, unread) of a condition cell: RTO codes the row is limited to / taken out ('HR38/HR51/HR55 are excluded', 'Excluding OD-01,13',
    'MP-04/09/10', 'UP - 14, 16, 37, HR -26, 38'); `unread` is the text when nothing in it could be read (it is flagged on the rows)."""
    t = norm(text)
    if not t or any(note_key(s) in note_key(t) for s in STANDING_NOTES) or re.fullmatch(r"(upto|above)\s*\d+", t, re.I):
        return None, set(), ""
    codes = add_odisha_twins({c for c in parse_code_list(t) if c[:2] in STATE_LETTERS})
    if not codes:
        return None, set(), t
    return (None, codes, "") if _EXCL.search(t) else (codes, set(), "")


# %% ---------------------------------------------------------------- BUILD
LAST_GAPS = {}            # RTO groups the master lacks for this run: message -> the RTO codes the group would hold (a sheet of the review workbook, see collect_gaps)
LAST_NOT_WRITTEN = []     # grid rows that give no rate this script can write (IRDA on STP, withdrawn ...): the sheet 'Not written' of the review workbook (see collect_gaps)


TWIN_PAYIN_FIELDS = ("npo",)       # a payin column that is there twice under one heading: the LOWEST payin of the twins is written (the user, 12 Nov 2026); any other field twice stops the run
TWIN_ENTRIES = []                  # grid rows whose twin payin columns differ: the sheet 'Twin columns' of the review workbook (registered by build after ManualReview())


class TwinCols(dict):
    """{field: column} of a header row, plus `.twins` = {field: [every column with the SAME heading]} for the payin fields that are there more than once"""
    twins = {}


def find_header(rows, fields, required):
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


class Ctx:
    """What the converters need to know about this run."""

    def __init__(self, warnings, dates, declines, masters):
        self.warn = warnings.append
        self.warnings = warnings
        self.dates = dates
        self.declines = declines
        self.masters = masters
        self.rtos = Rtos(masters)
        self.areas = {label_key(k): v for k, v in STATE_AREAS.items()}
        self.counts = {}
        self.not_written = []

    def count(self, what, n=1):
        self.counts[what] = self.counts.get(what, 0) + n

    def skip(self, g, sheet, reason, text=""):
        """a grid row that gives no row: listed in the warnings and in the sidecar file"""
        self.not_written.append(dict(sheet=sheet, grid_row=g["r"], state=g.get("state", ""), body=g.get("body", ""), make=g.get("maker", ""),
                                     policy=g.get("ptype", ""), payout=norm(g.get("npo", "")), reason=reason + (f" ({text})" if text else "")))
        self.count(reason)


def tariff_hi(dis, pay, stp, g, ctx):
    if stp:
        return TARIFF_STP[1]
    x = num(dis)
    if x is None:
        if _text(dis):
            ctx.warn(f"{g['sheet']} row {g['r']}: DIS % '{_text(dis)}' is not a number - the row is written with no discount limit (tariff 0-100.01)")
        return TARIFF_STP[1]
    return TARIFF_STP[1] if (x >= 99 or (x == 0 and pay == 0)) else round(x + 0.01, 2)


def make_row(g, tag, sub, fuel, mmc, makes, rto, age, cc, rate, tariff, tnc, dates, flags):
    pi_type, od, tp, net, *more = rate
    flat = more[0] if more else 0.0
    pi_od, pi_tp, pi_net = round_half_up(od), round_half_up(tp), round_half_up(net)
    cut = lambda x: round_half_up(max(x - PO_CUT, 0.0)) if x > 0 else 0.0
    sub_name, policy = {"pkg": ("1+1", "Renew"), "stp": ("STP", "Renew"), "b15": ("1+5", "New")}[sub]
    return dict(
        id=ROW_ID, insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=PRODUCT, sub_product=sub_name, policy_type=policy,
        fuel_type=fuel, make_model_class=mmc, new_vehicle_makes=makes, new_rto_list=rto_cell(rto), vehicle_age_min=age[0], vehicle_age_max=age[1],
        cc_min=cc[0], cc_max=cc[1], sc_min=SC_RANGE[0], sc_max=SC_RANGE[1], pi_od_rate=pi_od, pi_tp_rate=pi_tp, pi_tp_2=0, pi_tp_3=0, pi_tp_4=0, pi_tp_5=0,
        pi_net_rate=pi_net, pi_flat_amount=round_half_up(flat), pi_vli=0, pi_type=pi_type, tariff_min=0, tariff_max=tariff, is_ncb="NA", is_cpa="NA", is_zd="NA",
        from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc=tnc, remarks="", po_type=pi_type,
        po_od_rate=cut(pi_od), po_tp_rate=cut(pi_tp), po_net_rate=cut(pi_net), po_flat_amount=round_half_up(flat * FLAT_PO_SHARE) if flat > 0 else 0,
        _flags=tuple(flags), _need=(), _r=f"{tag}{g['r']}", _sub=sub,
    )


def bodies(body):
    """(fuel, class) rows of a body type: an electric vehicle is written once for each class (make_model_class holds one value)"""
    if body == "EV":
        return [("Electric", "BIKE"), ("Electric", "SCOOTER")]
    return [("Petrol", "SCOOTER" if body == "SCOOTER" else "BIKE")]


def rto_for(label, include, exclude, ctx, sheet=""):
    """-> (new_rto_list, [what the master lacks]) of a STATE label minus the declined RTOs and the row's own exclusions, or None for a label this script does not know."""
    key = label_key(label)
    if key.startswith("allexcept"):
        return all_except(label, include, exclude, ctx, sheet)
    pieces = ctx.areas.get(key)
    if pieces is None:
        return None
    if exclude and pieces == [_L("MH")] and any(c.startswith("MH") for c in exclude):
        pieces = MH_SPLIT
    return ctx.rtos.resolve(pieces, ctx.declines, frozenset(), False, include, exclude, sheet=sheet)


def all_except(label, include, exclude, ctx, sheet=""):
    """'All except(DL,NCR, MP,CG,KL,TN,KA,HR,AR,MN,ML,MZ,NL,SK)': every state of the master except the ones named; NCR takes the NCR RTOs out of the other states."""
    m = re.search(r"\(([^)]*)\)", label)
    named = {t.strip().upper() for t in re.split(r"[,/&]", m.group(1)) if t.strip()} if m else set()
    letters = sorted({c[:2] for c in ctx.rtos.all} | {L for L in ("OR", "TG", "TS") if ctx.masters.codes(L)})
    skip = {t for t in named if t != "NCR"}
    pieces = [_L("OD", "OR") if L in ("OD", "OR") else _L("TG", "TS") if L in ("TG", "TS") else _L("UK", "UA") if L in ("UK", "UA") else _L(L)
              for L in letters if L not in skip]
    uniq = []
    for p in pieces:
        if p not in uniq:
            uniq.append(p)
    extra = ctx.rtos.ncr if "NCR" in named else frozenset()
    return ctx.rtos.resolve(uniq, ctx.declines, frozenset(), False, include, exclude, extra=extra, sheet=sheet)


def convert_nb(g, ctx):
    """The upload rows (1+5, New) of one New Business row, or []."""
    where = f"New Business row {g['r']}"
    body, policy = body_of(g["body"], g["ptype"])
    if policy != "BUNDLE" or body is None:
        ctx.skip(g, "New Business", "a body type / policy this script does not know", f"{g['body']} / {g['ptype']}")
        return []
    pay = num(g["npo"])
    if pay is None:
        if re.search(r"withdraw", _text(g["npo"]) + " " + g["change"], re.I):
            ctx.skip(g, "New Business", "withdrawn", g["change"])
        else:
            ctx.skip(g, "New Business", "a payout that is not a number", norm(g["npo"]))
        return []
    flags = []
    include, exclude, unread = scope_of(g["uw"])
    if unread:
        flags.append(unread)
    work = g.get("rto", "")                                          # the person's working-list name: used as it is, instead of the lookup
    got = (RtoScope(working_rto(work)), []) if work else rto_for(g["state"], include, exclude, ctx, g["sheet"])
    if got is None:
        ctx.skip(g, "New Business", "a state this script does not know", g["state"])
        return []
    rto, missing = got
    flags += [f"No RTO group in the master for {m} - written for the whole area" for m in missing]
    if not rto:
        ctx.skip(g, "New Business", "no RTO left after the declined RTOs", g["state"])
        return []
    makes = makes_of(g["maker"], flags)
    cc = CC_SMALL_BIKE if re.search(r"less than or equal to\s*180", g["cond"], re.I) else (0, CC_OPEN_END)
    if g["cond"] and not cc == CC_SMALL_BIKE and not any(note_key(s) in note_key(g["cond"]) for s in STANDING_NOTES):
        flags.append(g["cond"])
    tariff = tariff_hi(g["dis"], pay, False, g, ctx)
    if g["change"] and not any(note_key(s) in note_key(g["change"]) for s in STANDING_NOTES):
        flags.append(g["change"])
    return [make_row(g, "NB", "b15", fuel, mmc, makes, rto, AGE_NEW, cc, ("On Net", 0.0, 0.0, pay), tariff, "", ctx.dates, flags) for fuel, mmc in bodies(body)]


def rate_for(po, sub):
    """(pi_type, od, tp, net[, flat]) of an NPO cell for the package (1+1) or STP rows; None when the cell gives no rate this script can write."""
    kind, a = po
    if kind == "flat":                                   # a fixed rupee amount: a flat card whose pi_type is the policy's (FLAT_PI_TYPES), rates 0
        return (FLAT_PI_TYPES[sub], 0.0, 0.0, 0.0, a) if WRITE_FLAT_AMOUNTS and sub in FLAT_PI_TYPES else None
    if sub == "stp":
        return ("On TP", 0.0, a, 0.0) if kind == "plain" else None
    if kind == "plain":
        return "On Net", 0.0, 0.0, a
    if kind in ("od", "irda"):
        return "On OD", a, 0.0, 0.0
    return None


def convert_ro(g, ctx):
    """The upload rows (1+1 for P, STP for L) of one Rollover row, or []."""
    if g.get("blocked"):
        ctx.skip(g, "Rollover", "blocked", g["blocked"])
        return []
    sub = {"P": "pkg", "L": "stp"}.get(norm(g["ptype"]).upper())
    body, _ = body_of(g["body"])
    mk = norm(g["maker"]).upper()
    makes = MAKES_ALL_EX_TVS if ("EXCL" in mk and "TVS" in mk) else MAKES_TVS if mk == "TVS" else None
    age = parse_age(g["age"])
    if sub is None or body is None or makes is None or age is None:
        ctx.skip(g, "Rollover", "a policy type / body / make / age this script does not know", f"{g['ptype']} / {g['body']} / {g['maker']} / {g['age']}")
        return []
    po = parse_npo(g["npo"])
    if po is None:
        ctx.skip(g, "Rollover", "a payout this script cannot read", norm(g["npo"]))
        return []
    rate = rate_for(po, sub)
    if rate is None:
        what = {"flat": "a fixed rupee amount (the portal has no pi_type for it)", "irda": "IRDA on STP (the grid gives no TP rate)", "od": "an 'ON OD' payout on STP",
                "plain": "a payout"}[po[0]]
        ctx.skip(g, "Rollover", what, norm(g["npo"]))
        return []
    if po[0] == "irda":
        ctx.count("IRDA read as On OD 15")
    flags = []
    if po[0] == "flat":
        ctx.count("fixed rupee amount written as a flat card")
        flags.append(FLAT_NOTE)
    include, exclude, unread = scope_of(g["cond"])
    if unread:
        flags.append(unread)
    work = g.get("rto", "")                                          # the person's working-list name: used as it is, instead of the lookup
    got = (RtoScope(working_rto(work)), []) if work else rto_for(g["state"], include, exclude, ctx, g["sheet"])
    if got is None:
        ctx.skip(g, "Rollover", "a state this script does not know", g["state"])
        return []
    rto, missing = got
    flags += [f"No RTO group in the master for {m} - written for the whole area" for m in missing]
    if not rto:
        ctx.skip(g, "Rollover", "no RTO left after the declined RTOs", g["state"])
        return []
    ccu = norm(g["cc"]).upper()
    cc = (0, 150.01) if re.fullmatch(r"UPTO\s*150", ccu) else (150.01, CC_OPEN_END) if re.fullmatch(r"ABOVE\s*150", ccu) else (0, CC_OPEN_END)
    tariff = tariff_hi(g["dis"], rate[1] or rate[2] or rate[3] or (rate[4] if len(rate) > 4 else 0), sub == "stp", g, ctx)
    return [make_row(g, "RO", sub, fuel, mmc, makes, rto, age, cc, rate, tariff, TNC_BIKE if mmc == "BIKE" else "", ctx.dates, flags) for fuel, mmc in bodies(body)]


def read_declines(broker_path, ask, warnings, log=say):
    """The RTOs declined for every product: the sheet 'PAN India' of the Shriram broker grid when it is given (--broker-grid), else the built-in copy."""
    d = Declines()
    if broker_path:
        _, wb = open_file(ask, broker_path, "the Shriram broker grid", read_workbook, EXCEL_EXTS)
        d.read(wb, [], ask, log)
        if not d.pan and not d.whole:
            warnings.append(f"the broker grid {os.path.basename(str(broker_path))} has no usable sheet '{PAN_SHEET}' - the built-in declined RTOs are used")
        else:
            log(f"Declined RTOs read from '{PAN_SHEET}' of {os.path.basename(str(broker_path))}")
            return d
    d.pan = {L: set(codes) for L, codes in STANDING_PAN.items()}
    d.whole = set(STANDING_WHOLE)
    warnings.append("no Shriram broker grid was given (--broker-grid): the RTOs declined for every product are the built-in copy of the October 2026 sheet 'PAN India' "
                    f"({', '.join(f'{L} {len(c)}' for L, c in sorted(d.pan.items()))}; whole states {sorted(d.whole)}) - give the current broker grid to read them")
    return d


MONTHS = {m: i for i, m in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"), 1)}


def check_change_notes(rows, from_date, warnings):
    """'Payout reduced w.e.f 1st Oct': the grid values are already the reduced ones; say so if a note names a month AFTER from_date (P-12)."""
    later = {}
    for g in rows:
        for m in re.findall(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", g.get("change", "").lower()):
            if MONTHS[m] > from_date.month:
                later[MONTHS[m]] = later.get(MONTHS[m], 0) + 1
    for mon, n in sorted(later.items()):
        warnings.append(f"{n} New Business row(s) say 'w.e.f' month {mon}, which is after from_date {from_date:%d/%m/%Y} - check the dates")


def build(grid_path, from_date, to_date, log=say, ask=None, wb=None, broker_path=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the grid itself is missing something. The notes are never asked about: what they say is applied, and
    what cannot be applied is flagged in the remarks column (see ManualReview)."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    working_reset()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if wb is None:
        log(f"Reading {os.path.basename(str(grid_path))}...")
        grid_path, wb = open_file(ask, grid_path, "the Shriram two-wheeler workbook", read_workbook, EXCEL_EXTS)
    log(f"Sheets in the workbook: {wb.sheetnames}")
    TWIN_ENTRIES.clear()
    nb, w1 = read_new_business(wb, ask, log)
    ro, w2 = read_rollover(wb, ask, log)
    warnings = w1 + w2
    if not nb and not ro:
        raise GridError("the workbook has no New Business and no Rollover rate rows - is this the Shriram two-wheeler grid?")
    declines = read_declines(broker_path, ask, warnings, log)
    masters = load_masters(ask)
    ctx = Ctx(warnings, dates, declines, masters)
    review = ManualReview()
    if TWIN_ENTRIES:
        add_sheet("Twin columns", pd.DataFrame(TWIN_ENTRIES))
    check_change_notes(nb, from_date, warnings)

    rows = []
    for g in nb:
        rows.extend(convert_nb(g, ctx))
    for g in ro:
        rows.extend(convert_ro(g, ctx))
    for what, n in sorted(ctx.counts.items()):
        if what == "IRDA read as On OD 15":
            warnings.append(f"{n} rollover row(s) say IRDA: written as On OD {IRDA_RATE:g} (the IRDA cap, as in the broker-grid script)")
        elif what == "fixed rupee amount written as a flat card":
            warnings.append(f"{n} rollover row(s) give a fixed rupee amount: written as flat cards (pi_flat_amount = the amount, rates 0; STP On TP, 1+1 On Net) with payout amount = "
                            f"{FLAT_PO_SHARE:.0%} of the payin amount (FLAT_PO_SHARE) and flagged in the remarks column; the portal's Rate Master check will list them (a flat amount on an On Net / On TP card)")
        else:
            warnings.append(f"{n} grid row(s) with {what}: not written (listed in the sheet 'Not written' of the review workbook next to the upload)")
    note = working_note()
    if note:
        warnings.append(note)
        log(note)
    n_saod = saod_rows(wb)
    if n_saod:
        warnings.append(f"the sheet '{SAOD_SHEET}' ({n_saod} rows) is not converted - not asked for yet (it was not in the August upload and not mapped in the September working file)")
    dec = decline_sheet_text(wb)
    if dec:
        warnings.append(f"the sheet '{DECLINE_SHEET}' says: {' / '.join(dec)}. Rollover 'TVS' rows use the master group {MAKES_TVS} (TVS without Apache); "
                        f"bike rollover rows carry the T&C '{TNC_BIKE}'; Bajaj Pulsar is NOT taken out of {MAKES_ALL_EX_TVS} (that group is yours to define in the portal)")
    if not rows:
        raise GridError("nothing to write - no grid row could be converted")

    df = pd.DataFrame(rows)
    for c in ("_flags", "_need"):
        df[c] = df[c].map(tuple)
    keys = [c for c in KEY_COLUMNS if c not in ("tariff_min", "tariff_max")]
    df["tariff_min"] = df["tariff_min"].astype(float)
    df["tariff_max"] = df["tariff_max"].astype(float)
    df = settle_duplicates(df, keys + ["tariff_max"], warnings)        # one grid row twice: once; two grid rows, one key, two payouts: the lowest
    pk = df["sub_product"] != "STP"
    ck = [c for c in keys if c != "add_tnc"]
    slabs = df.loc[pk, ck + ["tariff_max"]].drop_duplicates().sort_values(ck + ["tariff_max"], kind="stable")
    slabs["tariff_min"] = slabs.groupby(ck, sort=False)["tariff_max"].shift(1).fillna(0.0)    # a higher discount slab starts where the lower one ends
    df = df.drop(columns=["tariff_min"]).merge(
        pd.concat([slabs, df.loc[~pk, ck + ["tariff_max"]].drop_duplicates().assign(tariff_min=0.0)]), on=ck + ["tariff_max"], how="left")
    df = df.reset_index(drop=True)

    flag_texts = {}
    for i, t in enumerate(zip(df["_flags"], df["_need"])):
        for text in t[0] + t[1]:
            flag_texts.setdefault(text, []).append(i)
    for text, idx in sorted(flag_texts.items(), key=lambda kv: -len(kv[1])):
        mask = np.zeros(len(df), dtype=bool)
        mask[idx] = True
        review.flag(_short(text), mask)
    df = df.drop(columns=["_flags", "_need", "_r", "_sub"])
    global LAST_GAPS, LAST_NOT_WRITTEN
    LAST_GAPS = dict(ctx.rtos.gaps)
    LAST_NOT_WRITTEN = list(ctx.not_written)
    globals()["MASTER_SHEET"] = " + ".join(sorted({g["sheet"] for g in nb + ro if g.get("sheet")})) or "the grid"          # the sheets the make conditions come from, for the new-mapping text
    check_names(df, review, masters, log)                                # every RTO / make group written must be in the master lists
    review.report(df, log)                                               # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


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
    """the comparison key of a frame of upload rows: numbers to 4 decimals, make and RTO names without regard to capitals or order ('MAHINDRA' of an old upload = 'Mahindra' of the master)"""
    d = d.copy()
    for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max"):
        d[c] = pd.to_numeric(d[c], errors="coerce").map(lambda x: f"{x:.4f}")
    for c in ("new_vehicle_makes", "new_rto_list"):
        d[c] = d[c].astype(str).str.lower().str.replace(r" - condition: .*$", "", regex=True).map(lambda s: ",".join(sorted(t.strip() for t in s.split(","))))      # the cluster name: an earlier upload has no condition text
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
    """For the review workbook: the RTO groups and the make groups the master lacks (what to create, with the RTO codes / make entries to put in them) and the grid rows that gave no upload row."""
    rows = []
    for text, codes in ({} if RTO_NAMES in ("cluster", "master") else LAST_GAPS).items():
        full = f"No RTO group in the master for {text} - written for the whole area"
        rows.append(dict(group_needed=text, rows_flagged=int(df["remarks"].str.contains(full, regex=False).sum()), items=",".join(codes)))
    if rows:
        add_sheet("RTO groups to create", pd.DataFrame(rows).sort_values("rows_flagged", ascending=False))
    masters = _MASTERS and next(iter(_MASTERS.values()))
    makes = []
    if masters:
        known = set(masters.makes)
        for name in sorted({t.strip() for v in df["new_vehicle_makes"].astype(str).unique() for t in v.split(",") if t.strip()} - known):
            n = int(df["new_vehicle_makes"].astype(str).map(lambda v: name in [t.strip() for t in v.split(",")]).sum())
            note = ""
            if name == MAKES_ALL_EX_TVS and masters.makes.get("TW_ALL") is not None:
                rest = [m for m in masters.makes["TW_ALL"] if m not in set(masters.makes.get("TVS", ()))]
                note = ",".join(rest)
            makes.append(dict(group_needed=name, rows_flagged=n, items=note or "(the make / model entries of the group)"))
    if makes:
        EXTRA_SHEETS.pop("Make groups to create", None)                 # this list says what to put in each group, the generic one from check_names only names them
        add_sheet("Make groups to create", pd.DataFrame(makes).sort_values("rows_flagged", ascending=False))
    if LAST_NOT_WRITTEN:
        add_sheet("Not written", pd.DataFrame(LAST_NOT_WRITTEN))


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


def main(grid_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None, broker_path=None):
    ask = ask or Asker()
    df, warnings = build(grid_path, from_date, to_date, log, ask, broker_path=broker_path)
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
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"SHRIRAM_TW_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
    log(f"\nWrote {out_path}")
    return out_path


# %% ---------------------------------------------------------------- ENTRY POINTS
def sheet_names_of(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def collect_uploads(ask):
    """Colab: upload the files; asks again if nothing usable came up. Returns (two-wheeler workbook, broker grid or None, earlier upload or None)."""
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
    tw = [b for b in books if any(label_key(s) in {label_key(x) for x in ROLLOVER_SHEETS} for s in sheet_names_of(b))]
    other = [b for b in books if b not in tw]
    if not tw:
        raise GridError("none of the uploaded workbooks has a Rollover 2W sheet - is the Shriram two-wheeler grid among them?")
    grid = tw[0] if len(tw) == 1 else ask.choose(
        "more than one two-wheeler workbook was uploaded", [(n, n) for n in tw],
        question="You uploaded more than one two-wheeler workbook. Which one is this month's?", short="workbook")
    broker = other[0] if other else None
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, broker, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the Shriram two-wheeler grid (.xlsx), optionally the Shriram broker grid (.xlsx, for the declined RTOs of its sheet 'PAN India') and, "
        "optionally, an earlier upload (.csv) to compare with")
    try:
        grid, broker, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", broker grid = {broker}" if broker else "") + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask, broker_path=broker)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("shriram_2w_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="Shriram two-wheeler grid -> Shriram upload CSV")
    ap.add_argument("--grid", help="Shriram two-wheeler workbook (.xlsx) - asked for if left out")
    ap.add_argument("--broker-grid", help="Shriram broker grid (.xlsx): its sheet 'PAN India' lists the RTOs declined for every product (a built-in copy is used if left out)")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xlsx>",
                                  "Path of the Shriram two-wheeler grid (.xlsx) - you can drag the file into this window:", exts=EXCEL_EXTS)
        grid = clean_path(grid)
        if not os.path.isfile(grid):
            raise GridError(f"workbook not found: {grid}")
        broker = clean_path(a.broker_grid) if a.broker_grid else None
        if broker and not os.path.isfile(broker):
            say(f"Note: the broker grid {broker} was not found - the built-in declined RTOs are used.")
            broker = None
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
        main(grid, from_date, to_date, a.out, ref, ask=ask, broker_path=broker)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("shriram_2w_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
