"""
United India Insurance (UIIC) "Revised commission structure" PDF -> United upload CSV
======================================================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (62).csv") from United's commission circular
("Revised commission structure.pdf", Motor Department: Sub Annexure 1-4).  The circular is a set of bordered tables, one per
product group; each has an "Existing Pay-out (w.e.f. 01-04-2026)" column pair and a "Pay-out (w.e.f. 01-07-2026)" column pair
(commission %, states).  The script reads the cell borders of every table, so merged cells (one class / band label spread over
several rows, one states cell over several payouts) are joined to the right payouts by position, not by guesswork.  Rates come only
from that PDF; the NEW column (the date in its heading) is what is written.  The "Existing" column is read for the log only.

How a table row becomes upload rows (checked against the July upload: see the regression case)
------------------------------------------------------------------------------------------------
* each payout (commission % + its states) of the new column becomes rows for every fuel the band applies to
    sub_product 1+1  (bundled / package)  pi_type On Net, pi_net_rate = the commission
    sub_product STP  (third party only)   pi_type On TP,  pi_tp_rate  = the commission
  (Two wheelers also: SAOD -> On OD, and 1+5 New = the bundled payouts; Taxis: the Package row is 1+1, the SATP row is STP.)
* po = pi - 7 points, never below 0 (zero stays zero).  A payout written "OD - 10%, TP - 0%" is pi_od 10 / pi_tp 0, On OD and TP.
* states: "All States" -> ALLINDIA; a list of states -> their codes (new_rto_list is a list of state codes, Uttarakhand = UK,UA);
  "Other than above States" -> every state code NOT named by the other payouts of the same band (STATE_CODES lists the 40 codes
  the portal knows).  "(Except RTOs listed in Sub Annexure 3)" -> the portal's RTO group of the other RTOs of those states, and the
  preferred RTOs of Sub Annexure 3 (read from the annexure pages, with their commission) -> the portal's RTO group of the preferred
  RTOs (ANNEX3_GROUPS).  A state the group does not cover (Pondicherry) gets a row with its own state code.
* goods carrying: the GVW band is cc_min / cc_max in kg ("2000 < GVW <= 3500" -> 2000.01-3500.01); E-Cart is GCV 3W / Goods Carrying
  Rickshaw / Electric.  Passenger carrying: the passenger band is sc_min / sc_max ("10 < PCC <= 20" -> 10.01-20.01) and the fuels of
  the band ("All Fuel" 5 fuels, "Except EV" 4, "Electric Vehicles" Electric only).  Classes, make groups and product names are the
  portal's (see CLASSES).
* the PRIVATE CAR table, Sub Annexure 2 (extra incentive by channel) and Sub Annexure 4 (40% RTOs) are NOT converted here: they
  depend on rules the circular leaves to the portal (segments by make / cc / fuel, channels), and are listed as warnings.
* Two Wheeler Long Term Package (5+5), Motor Trade and Standalone CPA have no sub_product / class in the portal's July upload and are
  not written: they are listed as warnings and the rows of that product carry them in the remarks column.

Manual review (the remarks column)
----------------------------------
Anything this script cannot turn into rows - a class or band label it does not know, a states text with a state it does not know, a
commission that is not a percentage, text outside the tables, an effective date that differs from the from_date you typed - is NEVER
guessed at and NEVER stops the run: the rows it may affect carry  Manual Review Required: [the text]  in the `remarks` column (the
column already in the upload format), several notes joined with " | ".  Filter that column, take it up with United and map those rates by hand.

Interactive
-----------
The script checks the PDF while it reads it.  Whenever something about the DOCUMENT it needs is missing or odd - a table whose layout
it does not know, a commission it cannot read, dates that look wrong, a file that will not open or write - it stops, asks you a specific
question (type the number of an option, or q to stop, or ? for the details), remembers the answer and carries on.  Every answer is listed
at the end of the run, and you confirm before the file is written.  It never asks you for a rate.  With --no-prompt (or when there is no
keyboard) it asks nothing and stops with the question as the error message instead.

Needs the pdfplumber library (pip install pdfplumber; setup.bat installs it).

Google Colab
------------
Paste this whole file into one cell (after `!pip install pdfplumber`) and run it.  Upload the PDF (and, optionally, an earlier upload CSV
to get a diff report).  It then asks for from_date and to_date (DD/MM/YYYY), and downloads UNITED_UPLOAD_<yyyy-mm>.csv.

Command line
------------
    python united_commission_to_config.py [--grid <commission.pdf>] [--from-date 01/07/2026 --to-date 31/07/2026] [--ref <old upload.csv>] [--out file.csv] [--no-prompt]
(anything left out - the PDF, the dates, the earlier upload - is asked for)
"""
import argparse
import datetime as dt
import difflib
import hashlib
import json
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
INSURANCE_COMPANY = "UNITED INDIA INSURANCE CO LTD"
USER_ID = ""                                     # the July upload carries an empty user_id
ROW_ID = 1                                       # the export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 2
AGE = (0, 99)                                    # vehicle_age_min / max of every row
TARIFF = (0, 100.01)
CC_OPEN_END = 99999                              # cc_max of the top cc / GVW band
SC_FULL = (0, 999)                               # sc_min / sc_max of a row that is not seat-limited
SC_OPEN_END = 999                                # sc_max of the top passenger band
ALL_INDIA = "ALLINDIA"
FUELS_ALL = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]
FUELS_NON_EV = ["Petrol", "Diesel", "CNG", "LPG"]
RTO_STRIP = r"^UNITED_(?:[A-Za-z]+\d{2}_)?"                # new_rto_list carries the group name without the insurer / month prefix (the user, 30 Oct 2026)
def rto_condition(value, product, sub_product):
    """(condition, part) in plain English for a row whose RTO scope is a group of an annexure of the circular (the preferred RTOs, or all the other RTOs of the same states, or
    the RTOs of the identified cities); None for state codes and ALLINDIA.  The shared `apply_cluster_names` writes them after the name, with the product and the sub-product
    (the user's rule of 30 Oct 2026: a complex grid's RTO cell holds the cluster name and its condition).  The annexure number, the states and the 'other RTOs' mark are read from
    the group's name (July: Sub Annexure3_GCV4W_2T-3.5T_UP_TN_MP, ..._EX_...; August / April: UNITED_RJ_GCV4W_2T-3.5T_Annexure-2, UNITED_CAR_RTO_EX_Annexure3 ...)."""
    v = str(value)
    if "annexure" not in v.lower():
        return None
    no = (re.search(r"annexure[ _-]?(\d)", v, re.I) or [None, "?"])[1]
    other = bool(re.search(r"(?:^|[_ ])EX(?:[_ ]|$)", v))
    if re.search(r"CAR_RTO", v, re.I):
        city = f"the RTOs of the identified cities listed in Sub Annexure {no}"
        return (f"the RTOs of the identified cities have their own row; this row is all the other RTOs", f"all RTOs without {city}") if other else (
            f"the circular pays this commission only in {city}", f"only {city}")
    states = " ".join(t for t in re.split(r"[_ \-]", v) if re.fullmatch(r"[A-Z]{2}", t) and t != "EX") or "these states"
    band = {"UPTO_2T": "up to 2 tonnes", "2T-3.5T": "2 to 3.5 tonnes", "3.5T-7.5T": "3.5 to 7.5 tonnes"}
    gvw = next((f" ({txt} goods vehicles)" for key, txt in band.items() if key in v.upper()), "")
    if other:
        return (f"the preferred RTOs listed in Sub Annexure {no} have their own row; this row is all the other RTOs of the same states",
                f"{states} without the RTOs listed in Sub Annexure {no}{gvw}")
    return (f"the circular pays this commission only in the preferred RTOs listed in Sub Annexure {no}", f"only the RTOs listed in Sub Annexure {no} for {states}{gvw}")


RTO_PREFIX = "UNITED_JULY26_"                    # the portal's RTO groups of Sub Annexure 3 carry the month of the circular
# Sub Annexure 3: GVW band (kg) -> (the portal's RTO group of the PREFERRED RTOs, the group of the OTHER RTOs of the same states); RTO_PREFIX is put in front
ANNEX3_GROUPS = {
    (2000, 3500): ("Sub Annexure3_GCV4W_2T-3.5T_UP_TN_MP", "Sub Annexure3_GCV4W_2T-3.5T_EX_UP_TN_MP"),
    (3500, 7500): ("Sub Annexure3_GCV4W_3.5T-7.5T_HR_MP_RJ_TN_UP", "Sub Annexure3_GCV4W_3.5T-7.5T_EX_HR_MP_RJ_TN_UP"),
}
# the 40 state codes the portal's RTO lists are made of (new_rto_list), and the codes of every state name the circular may use
STATE_CODES = ["AN", "AP", "AR", "AS", "BR", "CG", "CH", "DD", "DL", "DN", "GA", "GJ", "HP", "HR", "JH", "JK", "KA", "KL", "LA", "LD", "MH", "ML", "MN",
               "MP", "MZ", "NL", "OD", "OR", "PB", "PY", "RJ", "SK", "TG", "TN", "TR", "TS", "UA", "UK", "UP", "WB"]
STATE_NAMES = {
    "andaman and nicobar": ["AN"], "andaman & nicobar": ["AN"], "andhra pradesh": ["AP"], "arunachal pradesh": ["AR"], "assam": ["AS"], "bihar": ["BR"],
    "chhattisgarh": ["CG"], "chattisgarh": ["CG"], "chandigarh": ["CH"], "daman and diu": ["DD"], "daman & diu": ["DD"], "delhi": ["DL"],
    "dadra and nagar haveli": ["DN"], "dadra & nagar haveli": ["DN"], "goa": ["GA"], "gujarat": ["GJ"], "himachal pradesh": ["HP"], "haryana": ["HR"],
    "jharkhand": ["JH"], "jammu & kashmir": ["JK"], "jammu and kashmir": ["JK"], "karnataka": ["KA"], "kerala": ["KL"], "ladakh": ["LA"],
    "lakshadweep": ["LD"], "maharashtra": ["MH"], "meghalaya": ["ML"], "manipur": ["MN"], "madhya pradesh": ["MP"], "mizoram": ["MZ"], "nagaland": ["NL"],
    "odisha": ["OD", "OR"], "orissa": ["OD", "OR"], "punjab": ["PB"], "pondicherry": ["PY"], "puducherry": ["PY"], "rajasthan": ["RJ"], "rajastan": ["RJ"], "sikkim": ["SK"],
    "telangana": ["TG", "TS"], "tamil nadu": ["TN"], "tripura": ["TR"], "uttarakhand": ["UA", "UK"], "uttar pradesh": ["UP"], "west bengal": ["WB"],
}
# class / make group / product names of the portal (new_vehicle_makes, make_model_class, product)
CLASSES = {
    "gcv4w": dict(product="GCV 4W", cls="NA", makes="GCV_4W_ALL"),
    "gcv3w": dict(product="GCV 3W", cls="Goods Carrying Rickshaw", makes="GCV_3W_ALL"),
    "bus": dict(product="PCV 4W", cls="Other Bus", makes="BUS_ALL"),
    "taxi": dict(product="PCV 4W", cls="Taxi", makes="TAXI_ALL"),
    "school": dict(product="PCV 4W", cls="School Bus", makes="BUS_ALL"),
    "pcv3w": dict(product="PCV 3W", cls="Passenger Carrying Rickshaw", makes="PCV_3W_ALL"),
    "pcv2w": dict(product="PCV 2W", cls="PCV 2W", makes="PCV_2W_ALL"),
    "tw": dict(product="TW", cls="NA", makes="TW_ALL"),
    "misc_others": dict(product="MISCD", cls="MISCD-Others", makes="MISCD_ALL"),
    "misc_tractor": dict(product="MISCD", cls="MISCD-Tractor", makes="MISCD_ALL"),
    "car": dict(product="Private Car", cls="Car", makes="Private_Car_ALL"),     # the make group of a Private Car row is set per segment (MAKES_CAR_*)
}
# Private Car (the segments of the circular's table): make groups and RTO groups, all spelt as the make / model and RTO masters spell them
MAKES_CAR_ALL = "Private_Car_ALL"
MAKES_CAR_SEVEN = "CAR_Tata_Maruti_Mahindra_Toyota_Hyundai_Honda_Kia"                           # "Tata, Maruti, Mahindra, Toyota, Hyundai, Honda and Kia"
MAKES_CAR_EX_SEVEN = "PRIVATECAR_ALL_EX_UNITED_MARUTI_HYUNDAI_HONDA_KIA_OTHERS"                 # all other makes
CAR_RTO_ANNEX4 = "UNITED_CAR_RTO_Annexure4_JULY26"                                              # the RTOs of Sub Annexure 4 (identified cities, 40%)
CAR_RTO_EX_ANNEX4 = "UNITED_CAR_RTO_EX_Annexure4_JULY26"                                        # the other RTOs
# The circular does not say which policy types the Sub Annexure 4 commission covers. The user decided (26 Oct 2026): Package 1+1 only, as in the July upload.
# The Private Car rows of every other sub_product are written for ALLINDIA at the table's payouts, without a remark. Add a sub_product here to extend it.
CAR_ANNEX4_POLICIES = ("1+1",)
# The portal's RTO groups that a circular's annexures need, by the date its new column takes effect (names exactly as the RTO master spells them). The
# constants above (RTO_PREFIX, ANNEX3_GROUPS, CAR_RTO_*) are the 01/07/2026 circular's. gcv: GVW band -> (the group of the preferred RTOs at the
# annexure's commission, the group of the other RTOs of the same states); car: (the 40% RTOs, all the other RTOs). A circular dated otherwise gets
# no groups: the rows that need one are not written and say so in remarks, until its entry is added here.
CIRCULAR_GROUPS = {
    dt.date(2026, 8, 1): dict(gcv={(2000, 3500): ("UNITED_RJ_GCV4W_2T-3.5T_Annexure-2", "UNITED_RJ_EX_Annexure2_AUG26")},
                              car=("UNITED_CAR_RTO_Annexure3", "UNITED_CAR_RTO_EX_Annexure3")),
    # April 2026 ("Commission structure.pdf", Sub Annexure 2 = preferred GCV RTOs, Sub Annexure 3 = the 40% city RTOs). The master has a group of the OTHER RTOs
    # only for UP up to 2 T; for 2-3.5 T and 3.5-7.5 T (UP, HR, TN, RJ preferred RTOs) it has none, so the second name is None: the payouts "(Except RTOs listed in
    # Sub Annexure-2)" of those two bands are not written and are flagged until the master has the group (the user's rule: a master group that is missing is flagged).
    dt.date(2026, 4, 1): dict(gcv={(0, 2000): ("UNITED_UP_GCV4W_UPTO_2T_Annexure-2", "UNITED_EX_UP_GCV4W_UPTO_2T_Annexure-2"),
                                   (2000, 3500): ("UNITED_UP_HR_TN_RJ_GCV4W_2T-3.5T_Annexure-2", None),
                                   (3500, 7500): ("UNITED_UP_HR_TN_RJ_GCV4W_3.5T-7.5T_Annexure-2", None)},
                              car=("UNITED_CAR_RTO_Annexure3", "UNITED_CAR_RTO_EX_Annexure3")),
}


def circular_groups(effective):
    """The groups of the circular that takes effect on `effective` (None = the PDF gives no date: the July constants, as before) - or None if it is unknown."""
    if effective is None or effective == dt.date(2026, 7, 1):
        return dict(gcv={band: (RTO_PREFIX + a, RTO_PREFIX + b) for band, (a, b) in ANNEX3_GROUPS.items()}, car=(CAR_RTO_ANNEX4, CAR_RTO_EX_ANNEX4))
    return CIRCULAR_GROUPS.get(effective)


TNC_SCHOOL = "Educational Institution, Staff & School Buses"
TNC_AMBULANCE, TNC_NOT_AMBULANCE = "Ambulances", "EX:Ambulances"
MAX_NOTE_CHARS = 500                             # a note longer than this is cut short in the remarks column
# Text outside the tables already known not to need action.  A text is matched when it CONTAINS one of these phrases (capitals, spaces and
# punctuation ignored); any other rule-sized text outside a table is flagged for manual review.
STANDING_NOTES = [
    "INTERMEDIARY COMMISSION/BROKERAGE",             # the title of every page / department (April 2026: "... :: HEALTH DEPARTMENT" above a table that is not part of this upload)
]

PDF_EXTS = (".pdf", ".json")                    # .json = a transcription of a scanned circular (see read_transcription)
EXCEL_EXTS = PDF_EXTS + (".xlsx", ".xlsm", ".xls", ".xlsb")        # the shared upload helpers look at this name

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


OUTPUT_FOLDER = "united"            # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="united", script="united")


# %% ---------------------------------------------------------------- READING THE PDF
class Cell:
    """One cell of a bordered table: its box (points, from the top-left of the page) and its text."""
    __slots__ = ("page", "x0", "x1", "top", "bottom", "text")

    def __init__(self, page, x0, x1, top, bottom, text):
        self.page, self.x0, self.x1, self.top, self.bottom, self.text = page, x0, x1, top, bottom, text

    @property
    def mid(self):
        return (self.top + self.bottom) / 2

    def __repr__(self):
        return f"Cell(p{self.page} x{self.x0:.0f}-{self.x1:.0f} y{self.top:.0f}-{self.bottom:.0f} {self.text[:40]!r})"


class PageTable:
    """A bordered table of one page, plus any text lines outside it."""

    def __init__(self, page, bbox, cells, outside):
        self.page, self.bbox, self.cells, self.outside = page, bbox, cells, outside


class PdfError(GridError):
    """The PDF could not be read."""


class TableList(list):
    """The PageTables of a PDF; `.untabled` = (page, has_images) of every page that has no table but is not blank (a cover letter, a notes page);
    `.transcribed_from` = the transcription .json the tables come from when the PDF is a scan."""
    untabled = ()
    transcribed_from = None


def _clean(s):
    return re.sub(r"\s+", " ", str(s or "").replace(" ", " ")).strip()


def _label_key(s):
    return re.sub(r"[^a-z0-9<>=]+", "", _clean(s).lower())


def read_transcription(path):
    """The tables of a scanned circular that someone (or an agent reading the page images) transcribed into a JSON file:
        {"transcription_of": "04001051.pdf", "tables": [{"page": 3, "columns": 7, "rows": [[cell, cell, ...], ...]}]}
    A row lists the cells that START in that row, left to right; a cell is a string, or {"t": text, "rs": rowspan, "cs": colspan} (both default 1). Each cell goes
    into the first free column of its row (the columns taken by a rowspan above are skipped). The cells get synthetic boxes (100 wide, 20 high), so the readers
    below treat a transcription exactly like a table read from a PDF: merged cells are joined to payouts by position."""
    try:
        with open(path, encoding="utf-8") as fh:
            doc = json.load(fh)
        tables = TableList()
        for tno, t in enumerate(doc["tables"], 1):
            ncol, grid, cells = int(t["columns"]), {}, []
            page = int(t.get("page", tno))
            for r, row in enumerate(t["rows"]):
                c = 0
                for cell in row:
                    text, rs, cs = (cell, 1, 1) if isinstance(cell, str) else (cell["t"], int(cell.get("rs", 1)), int(cell.get("cs", 1)))
                    while grid.get((r, c)):
                        c += 1
                    if c + cs > ncol:
                        raise ValueError(f"table {tno}, row {r + 1}: the cell {text[:30]!r} runs past the {ncol} columns")
                    for rr in range(r, r + rs):
                        for cc in range(c, c + cs):
                            grid[(rr, cc)] = True
                    cells.append(Cell(page, 100.0 * c, 100.0 * (c + cs), 20.0 * r, 20.0 * (r + rs), _clean(text)))
                    c += cs
            tables.append(PageTable(page, (0.0, 0.0, 100.0 * ncol, 20.0 * len(t["rows"])), cells, [_clean(x) for x in t.get("outside", [])]))
    except (OSError, ValueError, KeyError, TypeError) as e:
        raise PdfError(f"cannot read the transcription {os.path.basename(str(path))}: {type(e).__name__}: {e}")
    if not tables:
        raise PdfError("the transcription has no tables")
    return tables


def find_transcription(pdf_path):
    """The transcription (.json) of THIS scanned PDF, if one exists: a JSON next to the PDF, in the transcriptions folder or in regression/inputs whose 'source_sha256' is the SHA-256 of
    the PDF's bytes (so a renamed copy is still found and a different PDF with the same name never is). None if there is none."""
    try:
        with open(pdf_path, "rb") as fh:
            digest = hashlib.sha256(fh.read()).hexdigest()
    except OSError:
        return None
    here = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))
    for folder in (os.path.dirname(os.path.abspath(pdf_path)), os.path.join(here, "transcriptions"), os.path.join(here, "regression", "inputs")):
        try:
            names = sorted(n for n in os.listdir(folder) if n.lower().endswith(".json"))
        except OSError:
            continue
        for name in names:
            try:
                with open(os.path.join(folder, name), encoding="utf-8") as fh:
                    if json.load(fh).get("source_sha256") == digest:
                        return os.path.join(folder, name)
            except (OSError, ValueError, AttributeError):
                continue
    return None


def read_pdf(path):
    """Open the PDF and return a list of PageTable (one per bordered table found). A .json file is a transcription of a scanned PDF (read_transcription);
    a scanned PDF whose transcription exists (find_transcription) is read through it, and the TableList says so (`transcribed_from`)."""
    if str(path).lower().endswith(".json"):
        return read_transcription(path)
    try:
        import pdfplumber
    except ImportError:
        raise PdfError("this script reads PDFs with the pdfplumber library, which is not installed - run  .venv\\Scripts\\python -m pip install pdfplumber  "
                       "(setup.bat does it), or in Colab  !pip install pdfplumber")
    tables, untabled = TableList(), []
    with pdfplumber.open(path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            found = page.find_tables()
            if not found and (page.images or _clean(page.extract_text())):
                untabled.append((pno, bool(page.images)))
            outside_all = None                                      # the text outside EVERY table of the page (a page with two tables: neither table's text is "outside" the other)
            if len(found) > 1:
                try:
                    cut = page
                    for t in found:
                        cut = cut.outside_bbox(t.bbox)
                    outside_all = [_clean(ln) for ln in (cut.extract_text() or "").split("\n") if _clean(ln)]
                except Exception:
                    outside_all = None
            for k, t in enumerate(found):
                cells = []
                for c in t.cells:
                    x0, top, x1, bottom = c
                    cells.append(Cell(pno, x0, x1, top, bottom, _clean(page.crop(c).extract_text())))
                try:
                    if outside_all is not None:
                        outside = outside_all if k == 0 else []
                    else:
                        outside = [_clean(ln) for ln in (page.outside_bbox(t.bbox).extract_text() or "").split("\n") if _clean(ln)]
                except Exception:
                    outside = []
                tables.append(PageTable(pno, t.bbox, cells, outside))
    if not tables:
        scans = [pno for pno, has_images in untabled if has_images]
        found = find_transcription(path) if scans else None
        if found:
            tables = read_transcription(found)
            tables.transcribed_from = found
            return tables
        if scans:
            raise PdfError(f"this PDF is a scan: {len(scans)} of its pages are pictures with no text and no table the script can read. Render the pages "
                           f"(grid-converter skill: scripts/render_pages.py), read the tables off the images into a transcription .json file "
                           f"(read_transcription in this script explains the format) and run the script with that file instead of the PDF. If the tables of THIS PDF were already "
                           f"transcribed, give the script that .json instead of the PDF, or put it in the transcriptions folder with the PDF's SHA-256 in 'source_sha256' "
                           f"and it is found by itself")
        raise PdfError("no bordered table found in the PDF - is it a different document?")
    tables.untabled = tuple(untabled)
    return tables


# ---- what a cell says
def parse_date(text):
    """the first DD-MM-YYYY (or DD/MM/YYYY) in a text -> date, or None"""
    m = re.search(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", text or "")
    if not m:
        return None
    try:
        return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def read_commission(text, where, ask):
    """('num', x) | ('odtp', od, tp) | ('none',) for NA / - | ('unread', text).  An unreadable commission is put to the person (once per text)."""
    t = _clean(text)
    if t.upper() in ("", "NA", "N/A", "-", "--", "NIL"):
        return ("none",)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%", t)
    if m:
        return ("num", float(m.group(1)))
    m = re.fullmatch(r"OD\s*[-:–]\s*(\d+(?:\.\d+)?)\s*%\s*[,;]?\s*TP\s*[-:–]\s*(\d+(?:\.\d+)?)\s*%", t, re.I)
    if m:
        return ("odtp", float(m.group(1)), float(m.group(2)))
    ask.choose(f"{where}: the commission {t!r} is not a percentage",
               [("Leave this payout out of the upload (its product's rows are flagged for manual review)", "skip")],
               question=f"{where}: the commission cell says {t!r}, which I can't read as a percentage. What should I do?",
               short=f"commission {t!r}", memo=("commission", t))
    return ("unread", t)


def read_states(text):
    """(kind, codes, qualifier, leftover): kind 'all' / 'other' (every state not named by the other payouts of the band) / 'list'.
    qualifier 'annexure3' for "(Except RTOs listed in Sub Annexure 3)".  leftover = words that are no state name (the caller flags them)."""
    low = _clean(text).lower()
    if re.fullmatch(r"all(\s+states?)?", low):
        return "all", [], "", ""
    if re.fullmatch(r"other\s+than\s+above\s+states?", low):
        return "other", [], "", ""
    qual = ""
    m = re.search(r"\(\s*except\s+rtos?\s+listed\s+in\s+sub\s+annexure[-\s]*(\d+)[^)]*\)", low)         # "... Sub Annexure 2 where commission would be 56.5%)", April: "Sub Annexure-2"
    if m:
        qual = f"annexure{m.group(1)}"
        low = low.replace(m.group(0), " ")
    codes, rest = [], f" {low} "
    for name in sorted(STATE_NAMES, key=len, reverse=True):
        rest, n = re.subn(r"(?<![a-z])" + re.escape(name) + r"(?![a-z])", " ", rest)
        if n:
            codes += STATE_NAMES[name]
    left = re.sub(r"\band\b|[,&;]|\s+", " ", rest).strip()
    return "list", sorted(set(codes), key=STATE_CODES.index), qual, left


class Record:
    """One payout of the NEW column with the labels of the merged cells around it."""

    def __init__(self, section, page, serial, cls, band, comm, states, existing, date_new, date_old):
        self.section, self.page, self.serial, self.cls, self.band = section, page, serial, cls, band
        self.comm, self.states, self.existing, self.date_new, self.date_old = comm, states, existing, date_new, date_old

    def where(self):
        return f"page {self.page}, {self.cls} / {self.band}"

    def __repr__(self):
        return f"Record({self.section[:25]!r}, {self.cls[:25]!r}, {self.band[:30]!r}, {self.comm!r}, {self.states!r})"


def _inside(c, lo, hi):
    return c.x0 >= lo - 1 and c.x1 <= hi + 1


def _covering(cells, y, lo=None, hi=None):
    return [c for c in cells if c.top - 0.5 <= y <= c.bottom + 0.5 and (lo is None or _inside(c, lo, hi))]


def extract_sections(tables, ask, warnings):
    """Split every table into sections (a full-width title cell, a header with an 'Existing Pay-out' and a 'Pay-out (w.e.f. ...)' column pair, then
    the payout rows) and return (records, annexes).  annexes = [{'title', 'lo', 'hi', 'commission', 'states': {state: [rtos]}}] from Sub Annexure 3."""
    records, annexes = [], []
    for tb in tables:
        width = tb.bbox[2] - tb.bbox[0]
        cells = sorted(tb.cells, key=lambda c: (round(c.top), c.x0))
        full = [c for c in cells if (c.x1 - c.x0) >= 0.9 * width and c.text]
        if any(_label_key(c.text) == "rtos" for c in cells) and any("commission" in _label_key(c.text) for c in cells):
            annexes.append(read_annexure(tb, cells, full))
            continue
        if any(_label_key(c.text).startswith("preferredrtos") for c in full):         # April 2026 layout of the annexures (no 'RTOs' heading cell)
            annexes += read_annexure_grid(tb, cells, full)
            continue
        heads = [c for c in cells if _label_key(c.text).startswith("existingpayout")]
        if not heads:
            for c in full:
                if len(c.text) > 25:
                    warnings.append(f"page {tb.page}: '{c.text[:90]}' is a table this script does not convert (no Existing / new Pay-out columns)")
                    break
            continue
        heads.sort(key=lambda c: c.top)
        for hi_idx, head in enumerate(heads):
            nxt = heads[hi_idx + 1].top if hi_idx + 1 < len(heads) else tb.bbox[3] + 1
            new_head = next((c for c in cells if abs(c.top - head.top) < 1 and c.x0 >= head.x1 - 1 and _is_new_head(c.text)), None)
            titles = [c for c in full if c.bottom <= head.top + 0.5 and (hi_idx == 0 or c.top >= heads[hi_idx - 1].top)]
            title = titles[-1].text if titles else ""
            if "privatecar" in _label_key(title):
                continue                                    # read by extract_car: its columns are different (policy type / segment / business type / fuel / payout)
            if new_head is None:
                raise GridError(f"page {tb.page}: the table '{title[:60]}' has an 'Existing Pay-out' column but no heading of the NEW payout column in the same row to its right - expected "
                                f"'Pay-out (w.e.f. DD-MM-YYYY)', 'Revised Pay-out ...' or a similar heading; found {[c.text[:40] for c in cells if abs(c.top - head.top) < 1 and c.x0 >= head.x1 - 1] or 'nothing'}. "
                                f"The table would be left out of the upload: add its wording to _is_new_head and run again")
            sub = [c for c in cells if c.top >= head.bottom - 0.5 and c.bottom <= head.bottom + 60 and c.top < nxt - 1 and (_label_key(c.text).startswith("commission"))]
            ex_c = next((c for c in sub if _inside(c, head.x0, head.x1)), None)
            nw_c = next((c for c in sub if _inside(c, new_head.x0, new_head.x1)), None)
            if ex_c is None or nw_c is None:
                raise GridError(f"page {tb.page}: the table '{title[:60]}' has the Existing and the new payout columns but not the 'Commission' / 'States' sub-columns under them - expected a "
                                f"'Commission' cell under each (found {[c.text[:30] for c in cells if c.top >= head.bottom - 0.5 and c.bottom <= head.bottom + 60][:8]}). The table would be left out of the upload")
            ex_cols, nw_cols = (ex_c.x0, ex_c.x1, head.x1), (nw_c.x0, nw_c.x1, new_head.x1)
            body_top = max(c.bottom for c in sub)
            body = [c for c in cells if c.top >= body_top - 0.5 and c.bottom <= nxt + 0.5 and c.text != title]
            body = [c for c in body if not ((c.x1 - c.x0) >= 0.9 * width)]
            label_cells = [c for c in body if c.x1 <= ex_cols[0] + 1]
            date_new, date_old = parse_date(new_head.text), parse_date(head.text)
            last_cls = last_band = ""
            for c in sorted((c for c in body if _inside(c, nw_cols[0], nw_cols[1])), key=lambda c: c.top):
                if not c.text.strip():
                    continue                                # an empty payout cell (the blank row under a table) is not a payout
                states = _covering(body, c.mid, nw_cols[1], nw_cols[2])
                ex_comm = _covering(body, c.mid, ex_cols[0], ex_cols[1])
                ex_states = _covering(body, c.mid, ex_cols[1], ex_cols[2])
                labels = sorted(_covering(label_cells, c.mid), key=lambda x: x.x0)
                texts = [x.text for x in labels]
                serial = texts[0] if len(texts) >= 3 else ""
                cls = texts[-2] if len(texts) >= 2 else ""
                band = texts[-1] if texts else ""
                # April 2026 circular: a class / band label sits in one merged cell that does not reach every row it belongs to (the second payout of
                # "Upto 150 CC", the GCV rows between two "Good Carrying Vehicle" cells): a blank label is the one of the row above, in the same table
                new_cls = bool(cls) and cls != last_cls
                cls = cls or last_cls
                band = band if (band or new_cls) else last_band
                last_cls, last_band = cls, band
                existing = ((ex_comm[0].text if ex_comm else ""), (ex_states[0].text if ex_states else ""))
                records.append(Record(title, tb.page, serial, cls, band, c.text, states[0].text if states else "", existing, date_new, date_old))
    # April 2026: the class cell may reach only some of the payouts of one band (GCV "b. 2000<GVW<=3500": the first payout has no class text, the second has it);
    # payouts of one band share a block ("Other than above States" = the states the other payouts of the band do not name), so a blank class takes the band's one class
    classes = {}
    for r in records:
        classes.setdefault((r.page, r.section, r.band), set()).add(r.cls)
    for r in records:
        known = classes[(r.page, r.section, r.band)] - {""}
        if not r.cls and r.band and len(known) == 1:
            r.cls = next(iter(known))
    return records, annexes


def _is_new_head(text):
    """the heading of the new payout column: 'Pay-out (w.e.f. 01-07-2026)', 'Revised Pay-out (w.e.f. 01-08-2026)', and (April 2026 circular)
    'Maximum proposed Commission/Brokerage % w.e.f. 01/04/2026'"""
    k = _label_key(text)
    return k.startswith(("payout", "revisedpayout", "maximumproposedcommission")) or bool(
        re.match(r"(new|revised|proposed|updated|latest|maximum)(proposed)?(payout|commission|brokerage)", k))      # a reworded heading is READ, not skipped


def rto_code(text):
    """'TN 01' / 'TN1' / 'TN01' -> 'TN01' (the master's spelling: two letters, two digits)"""
    return re.sub(r"^([A-Z]{2})(\d)$", r"\g<1>0\2", re.sub(r"\s+", "", text))


def read_annexure(tb, cells, full):
    """An annexure of preferred RTOs. Sub Annexure 3: the GVW band in its title, the RTOs per state; Sub Annexure 4 (Private Car): the RTOs per city, and a
    city that is 'All RTOs except KL 15'. Both: the commission in the merged Commission % cell."""
    title = next((c.text for c in reversed(full) if re.search(r"\d+\s*-\s*\d+\s*kgs?", c.text, re.I)), "")
    m = re.search(r"(\d+)\s*-\s*(\d+)\s*kgs?", title, re.I)
    lo, hi = (int(m.group(1)), int(m.group(2))) if m else (None, None)
    head = next(c for c in cells if _label_key(c.text) == "rtos")
    com_head = next((c for c in cells if _label_key(c.text) == "commission"), None)          # the 'Commission %' column heading (not a title that mentions commission)
    state_head = next((c for c in cells if _label_key(c.text) == "state"), None)
    commission = None
    for c in cells if com_head is not None else []:          # no heading -> no commission; the callers flag/skip an annexure without one
        if _inside(c, com_head.x0, com_head.x1) and c.top >= com_head.bottom - 0.5:
            m2 = re.search(r"(\d+(?:\.\d+)?)\s*%", c.text)
            if m2:
                commission = float(m2.group(1))
                break
    rto_cells = [c for c in cells if _inside(c, head.x0, head.x1) and c.top >= head.bottom - 0.5 and re.fullmatch(r"[A-Z]{2}\s?\d+", c.text)]
    states = {}
    if state_head is not None:
        state_cells = [c for c in cells if _inside(c, state_head.x0, state_head.x1) and c.top >= state_head.bottom - 0.5 and c.text]
        for sc in state_cells:
            states[sc.text] = [rto_code(c.text) for c in rto_cells if sc.top - 0.5 <= c.mid <= sc.bottom + 0.5]
    all_except = []                                         # "All RTOs except KL 15" -> ('KL', {'KL15'})
    for c in cells:
        m3 = re.fullmatch(r"all\s+rtos?\s+except\s+(.+)", c.text, re.I)
        if m3 and _inside(c, head.x0, head.x1):
            gone = {rto_code(x) for x in re.findall(r"[A-Z]{2}\s?\d+", m3.group(1))}
            all_except.append(({g[:2] for g in gone}, gone))
    except_diesel = None
    for c in full:
        m4 = re.search(r"except\s+diesel\s+up\s?to\s+(\d+)\s*cc", c.text, re.I)
        if m4:
            except_diesel = int(m4.group(1))
    no = next((m5.group(1) for m5 in (re.search(r"sub\s+annexure\s*(\d+)", c.text, re.I) for c in full) if m5), "")
    return dict(title=title, lo=lo, hi=hi, commission=commission, states=states, page=tb.page, rtos={rto_code(c.text) for c in rto_cells}, no=no,
                all_except=all_except, except_diesel=except_diesel, city=any(_label_key(c.text) == "city" for c in cells))


def read_annexure_grid(tb, cells, full):
    """The preferred-RTO annexures of the April 2026 circular: Sub Annexure 2 (goods vehicles: one block per GVW band, 'A.Goods Carrying vehicle Upto 2000kgs',
    'B. ... 2000 to 3500 Kgs', 'C. ... 3500 -7500 Kgs', the RTO code cells of each state beside its 'Uttar Pradesh State RTO' cell) and Sub Annexure 3 (Private Car: the RTO
    codes of each identified city, and 'Kerala State  All RTOs except KL 15'). The commission is the merged '40%' / '57.50%' cell of the 'Commission %' column. Returns
    annexure dicts in the shape read_annexure gives (GVW blocks: lo / hi / states; Private Car: city=True, rtos, all_except)."""
    no = next((m.group(1) for m in (re.search(r"sub\s+annexure\s*(\d+)", c.text, re.I) for c in full) if m), "")
    squash = lambda c: re.sub(r"\s+", "", c.text)
    rto_cells = [c for c in cells if re.fullmatch(r"[A-Z]{2}\d{1,2}", squash(c))]
    width = tb.bbox[2] - tb.bbox[0]
    com_head = next((c for c in cells if _label_key(c.text) == "commission"), None)
    com_cells = []
    if com_head is not None:
        for c in cells:
            m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%", _clean(c.text))
            if m and _inside(c, com_head.x0, com_head.x1) and c.top >= com_head.bottom - 0.5:
                com_cells.append((c.top, float(m.group(1))))
    first_x = min((c.x0 for c in rto_cells), default=None)
    names = [c for c in cells if first_x is not None and c.text and c.x1 <= first_x + 1 and (c.x1 - c.x0) < 0.9 * width and not re.fullmatch(r"\(\w+\)", c.text.strip())]
    titles = []                                              # (cell, lo, hi): the GVW block titles
    for c in sorted((c for c in full if re.search(r"goods?\s+carrying", c.text, re.I)), key=lambda c: c.top):
        m = re.search(r"(\d+)\s*(?:to|-|–)\s*(\d+)\s*kgs?", c.text, re.I)
        if m:
            titles.append((c, int(m.group(1)), int(m.group(2))))
        else:
            m = re.search(r"up\s?to\s*(\d+)\s*kgs?", c.text, re.I)
            if m:
                titles.append((c, 0, int(m.group(1))))
    out = []
    if titles:
        for i, (t, lo, hi) in enumerate(titles):
            end = titles[i + 1][0].top if i + 1 < len(titles) else tb.bbox[3] + 1
            states = {}
            block_names = sorted((n for n in names if t.bottom - 0.5 <= n.top < end), key=lambda n: n.top)
            for rc in sorted((c for c in rto_cells if t.bottom - 0.5 <= c.top < end), key=lambda c: (round(c.top), c.x0)):
                owner = [n for n in block_names if n.top <= rc.top + 0.5]
                label = re.sub(r"\s*state\s+rtos?\s*$", "", owner[-1].text.strip(), flags=re.I) if owner else ""
                states.setdefault(label, []).append(rto_code(squash(rc)))
            com = next((v for top, v in sorted(com_cells) if t.bottom - 0.5 <= top < end), None)
            out.append(dict(title=_clean(t.text), lo=lo, hi=hi, commission=com, states=states, page=tb.page, no=no, all_except=[], except_diesel=None, city=False,
                            rtos={rto_code(squash(c)) for c in rto_cells if t.bottom - 0.5 <= c.top < end}))
        return out
    all_except = []                                         # "All RTOs except KL 15" -> ('KL', {'KL15'})
    for c in cells:
        m3 = re.fullmatch(r"all\s+rtos?\s+except\s+(.+)", _clean(c.text), re.I)
        if m3:
            gone = {rto_code(re.sub(r"\s+", "", x)) for x in re.findall(r"[A-Z]{2}\s?\d+", m3.group(1))}
            all_except.append(({g[:2] for g in gone}, gone))
    except_diesel = None
    for c in full:
        m4 = re.search(r"except\s+diesel\s+up\s?to\s+(\d+)\s*cc", c.text, re.I)
        if m4:
            except_diesel = int(m4.group(1))
    city = any(re.search(r"\bcity\b", n.text, re.I) for n in names)
    if not (rto_cells or all_except):
        return []
    return [dict(title=next((_clean(c.text) for c in full if re.search(r"private\s+car", c.text, re.I)), ""), lo=None, hi=None,
                 commission=min(com_cells)[1] if com_cells else None, states={}, page=tb.page, no=no, all_except=all_except, except_diesel=except_diesel,
                 city=city, rtos={rto_code(squash(c)) for c in rto_cells})]


class CarRecord:
    """One payout of the new column of the Private Car table with the labels of the merged cells around it."""

    def __init__(self, page, policy, segment, business, fuel, comm, existing, date_new, date_old):
        self.page, self.policy, self.segment, self.business, self.fuel = page, policy, segment, business, fuel
        self.comm, self.existing, self.date_new, self.date_old = comm, existing, date_new, date_old
        self.section, self.states = "Private Car", ""

    def where(self):
        return f"page {self.page}, Private Car {self.policy} / {self.segment[:40]} / {self.business} / {self.fuel}"


def extract_car(tables, warnings):
    """The Private Car table: policy type / segment / business type / fuel type down the side, 'Existing Pay-out' and 'Pay-out (w.e.f. ...)' across."""
    out = []
    for tb in tables:
        cells = sorted(tb.cells, key=lambda c: (round(c.top), c.x0))
        width = tb.bbox[2] - tb.bbox[0]
        if not any(_label_key(c.text) == "privatecar" and (c.x1 - c.x0) >= 0.9 * width for c in cells) or any(_label_key(c.text) == "rtos" for c in cells) \
                or any(_label_key(c.text).startswith("preferredrtos") for c in cells):
            continue                                        # not the Private Car table (Sub Annexure 4 / April's Sub Annexure 3 also have a 'Private Car' title, but list RTOs)
        if any(_label_key(c.text) == "states" for c in cells) and not any(_label_key(c.text) == "businesstype" for c in cells):
            continue                                        # the August layout (policy type / segment / states / revised commission): read by extract_car_revised
        hdr = {_label_key(c.text): c for c in cells if _label_key(c.text) in ("policytype", "segment", "businesstype", "fueltype")}
        ex = next((c for c in cells if _label_key(c.text).startswith("existingpayout")), None)
        nw = next((c for c in cells if ex is not None and _is_new_head(c.text) and abs(c.top - ex.top) < 1 and c.x0 >= ex.x1 - 1), None)
        if len(hdr) < 4 or ex is None or nw is None:
            raise GridError(f"page {tb.page}: the Private Car table is in a layout this script does not know - expected the columns Policy Type / Segment / Business Type / Fuel Type with an "
                            f"'Existing Pay-out' and a new payout column, or Policy Type / Segment / States with a 'Revised Commission'; found the headings {sorted(hdr)} and "
                            f"{'no Existing column' if ex is None else 'no new payout column'}. The Private Car rows would be left out of the upload")
        top = max(c.bottom for c in (*hdr.values(), ex, nw))
        body = [c for c in cells if c.top >= top - 0.5 and (c.x1 - c.x0) < 0.9 * width]
        for c in sorted((c for c in body if _inside(c, nw.x0, nw.x1)), key=lambda c: c.top):
            lab = {k: next(iter(_covering([b for b in body if _inside(b, h.x0, h.x1)], c.mid)), None) for k, h in hdr.items()}
            ex_c = next(iter(_covering(body, c.mid, ex.x0, ex.x1)), None)
            out.append(CarRecord(tb.page, *(lab[k].text if lab[k] else "" for k in ("policytype", "segment", "businesstype", "fueltype")), c.text,
                                 ex_c.text if ex_c else "", parse_date(nw.text), parse_date(ex.text)))
    return out


class CarRevised:
    """One payout of the Private Car table of the August layout: policy type / segment / states / 'Revised Commission' (no Existing column, no date)."""
    date_new = date_old = None
    section = "Private Car"

    def __init__(self, page, policy, segment, states, comm):
        self.page, self.policy, self.segment, self.states, self.comm = page, policy, segment, states, comm

    def where(self):
        return f"page {self.page}, Private Car {self.policy[:40]} / {self.segment} / {self.states[:30]}"


def extract_car_revised(tables, warnings):
    """The Private Car table that has only a 'Revised Commission' column: policy type, cc segment and states down the side. The heading cell of that last
    column has no border in the circular, so it is not a cell: the commission column is whatever lies to the right of the States column."""
    out = []
    for tb in tables:
        cells = sorted(tb.cells, key=lambda c: (round(c.top), c.x0))
        width = tb.bbox[2] - tb.bbox[0]
        if not any(_label_key(c.text) == "privatecar" and (c.x1 - c.x0) >= 0.9 * width for c in cells) or any(_label_key(c.text) == "businesstype" for c in cells):
            continue
        hdr = {_label_key(c.text): c for c in cells if _label_key(c.text) in ("policytype", "segment", "states")}
        if "states" not in hdr:
            continue                                        # not this layout (the July Private Car table, the RTO annexure)
        if len(hdr) < 3:
            raise GridError(f"page {tb.page}: the Private Car table has a 'States' column but not both of Policy Type / Segment - expected Policy Type / Segment / States / Revised Commission; "
                            f"found the headings {sorted(hdr)}. The Private Car rows would be left out of the upload")
        top = max(c.bottom for c in hdr.values())
        body = [c for c in cells if c.top >= top - 0.5 and (c.x1 - c.x0) < 0.9 * width]
        rev = next((c for c in cells if _label_key(c.text).startswith("revisedcommission") and abs(c.top - hdr["states"].top) < 1), None)
        com = (rev.x0, rev.x1) if rev is not None else (hdr["states"].x1, tb.bbox[2])         # October: the heading is a cell (beside an 'Existing Commission' one)
        for c in sorted((c for c in body if _inside(c, *com)), key=lambda c: c.top):
            lab = {k: next(iter(_covering([b for b in body if _inside(b, h.x0, h.x1)], c.mid)), None) for k, h in hdr.items()}
            out.append(CarRevised(tb.page, *(lab[k].text if lab[k] else "" for k in ("policytype", "segment", "states")), c.text))
    return out


# %% ---------------------------------------------------------------- BUILD
def _short(text):
    text = re.sub(r"\s+", " ", str(text)).strip()
    return text if len(text) <= MAX_NOTE_CHARS else text[:MAX_NOTE_CHARS].rstrip() + "..."


def rto_text(codes):
    """a list of state codes in the portal's order, as new_rto_list"""
    return ",".join(sorted(set(codes), key=STATE_CODES.index))


def cc_band(lo, hi):
    """(from, to) in kg / cc -> (cc_min, cc_max): '2000 < GVW <= 3500' -> (2000.01, 3500.01); no lower limit -> 0; no upper -> CC_OPEN_END"""
    return (0 if not lo else round(lo + 0.01, 2)), (round(hi + 0.01, 2) if hi else CC_OPEN_END)


def _row(spec, sub, policy, kind, fuel, dates, rate):
    """One upload row. rate = ('num', x) or ('odtp', od, tp); kind = 'net' / 'tp' / 'od' / 'odtp'.
    The payout is pi - PO_CUT, never below 0 (zero stays zero)."""
    def po(x):
        return round(max(x - PO_CUT, 0.0), RATE_DECIMALS) if x > 0 else 0.0
    od = tp = net = 0.0
    if rate[0] == "odtp":
        if kind == "odtp":
            od, tp = rate[1], rate[2]
        elif kind == "tp":
            tp = rate[2]
        elif kind == "od":
            od = rate[1]
    elif kind == "net":
        net = rate[1]
    elif kind == "tp":
        tp = rate[1]
    elif kind == "od":
        od = rate[1]
    od, tp, net = round(od, RATE_DECIMALS), round(tp, RATE_DECIMALS), round(net, RATE_DECIMALS)
    label = {"net": "On Net", "tp": "On TP", "od": "On OD", "odtp": "On OD and TP"}[kind]
    c = CLASSES[spec["class"]]
    return dict(
        insurance_company=INSURANCE_COMPANY, insurer_vertical="Not Applicable", product=c["product"], sub_product=sub, policy_type=policy, fuel_type=fuel,
        make_model_class=c["cls"], new_vehicle_makes=spec.get("makes", c["makes"]), new_rto_list=spec["rto"], vehicle_age_min=AGE[0], vehicle_age_max=AGE[1],
        cc_min=spec["cc"][0], cc_max=spec["cc"][1], sc_min=spec["sc"][0], sc_max=spec["sc"][1], pi_od_rate=od, pi_tp_rate=tp, pi_tp_2=0, pi_tp_3=0,
        pi_tp_4=0, pi_tp_5=0, pi_net_rate=net, pi_flat_amount=0, pi_vli=0, pi_type=label, tariff_min=TARIFF[0], tariff_max=TARIFF[1], is_ncb="NA",
        is_cpa="NA", is_zd="NA", from_date=dates[0], to_date=dates[1], user_id=USER_ID, veh_use="", add_tnc=spec.get("tnc", ""), remarks="",
        po_type=label, po_od_rate=po(od), po_tp_rate=po(tp), po_net_rate=po(net), po_flat_amount=0, _product=c["product"],
    )


# the sub_products of a class: (sub_product, policy_type, kind of pi): 'net' = On Net, 'tp' = On TP, 'od' = On OD
STD_SUBS = [("1+1", "Renew", "net"), ("STP", "Renew", "tp")]
TW_SUBS = STD_SUBS + [("1+5", "New", "net")]


def dispatch(rec):
    """What a payout is: (kind, details) - or (None, why) when its class / band is not one this script knows (the payout is then flagged, not guessed)."""
    sec, cls, band = _label_key(rec.section), _label_key(rec.cls), _label_key(rec.band)
    if "twowheelers" in sec:
        if "saod" in cls:
            return "tw_saod", {}
        if "longtermpackage" in cls:
            return "unmapped", f"{rec.cls}: the portal's July upload has no sub_product for it"
        if "bundled" in cls:
            known = {"upto150cc": (None, 150, False), "above150ccandlessthan350cc": (150, 350, False), "above350cc": (350, None, False), "electricvehicles": (None, None, True)}
            if band in known:
                lo, hi, ev = known[band]
                return "tw", dict(lo=lo, hi=hi, ev=ev)
    elif "passengercarrying" in sec:
        if "4wpcv" in cls:
            m = re.search(r"(?:(\d+)\s*<\s*)?(?:PCC|Seating\s+Capacity)\s*(<=|>)\s*(\d+)", rec.band, re.I)
            above = re.search(r">\s*(\d+)\s*passengers", rec.cls, re.I)
            fuels = FUELS_ALL if "allfuel" in band else (FUELS_NON_EV if "exceptev" in band else (["Electric"] if "electric" in band else None))
            if m and fuels:
                lo, op, n = (int(m.group(1)) if m.group(1) else None), m.group(2), int(m.group(3))
                if op == "<=":
                    lo = lo if lo is not None else (int(above.group(1)) if above else None)
                    if lo is not None:
                        return "bus", dict(lo=lo, hi=n, fuels=fuels)
                else:
                    return "bus", dict(lo=n, hi=None, fuels=fuels)
        elif "twowheel" in cls:                                 # "Two Wheeled (PCV)" (July / August), "Two Wheeler (PCV)" (October)
            return "pcv2w", {}
        elif "threewheeled" in cls:
            return "pcv3w", {}
        elif "educational" in cls:
            return "school", {}
        elif "taxi" in cls:
            subs = ([("1+1", "Renew", "net")] if "package" in band else []) + ([("STP", "Renew", "tp")] if ("satp" in band or "standalone" in band) else [])
            if not subs and "package" not in band and "satp" not in band and "standalone" not in band:
                subs = list(STD_SUBS)                       # April: "All CC Bands (including Electric)" names no policy type: like every other PCV row, Package and SATP
            if subs:                                        # October: one row says "Both Package policy & Stand-Alone Third Party policy (SATP)"
                return "taxi", dict(subs=subs)
    elif "goodscarrying" in sec or "goodcarrying" in sec:     # July / August: "GOODS CARRYING VEHICLE", April: "GOOD CARRYING VEHICLE"
        if "ecart" in band:
            return "gcv3w", {}
        m = re.search(r"(?:(\d+)\s*<\s*)?GVW\s*(<=|>)\s*(\d+)", rec.band, re.I)
        if m:
            lo, op, n = (int(m.group(1)) if m.group(1) else None), m.group(2), int(m.group(3))
            return "gcv4w", (dict(lo=lo or 0, hi=n) if op == "<=" else dict(lo=n, hi=None))
    elif "miscellaneous" in sec or "miscvehicles" in sec:     # July: "Miscellaneous ...", April: "Misc Vehicles, Motor Trade and Standalone CPA"
        if "motortrade" in cls or "standalonecpa" in cls:
            return "unmapped", f"{rec.cls}: the portal's July upload has no class for it"
        if "ambulance" in band:
            return "misc", dict(cls="misc_others", tnc=TNC_AMBULANCE)
        if "tractor" in band:
            return "misc", dict(cls="misc_tractor", tnc="")
        if "allothermiscellaneous" in band:
            return "misc", dict(cls="misc_others", tnc=TNC_NOT_AMBULANCE)
    return None, f"the class / band '{rec.cls}' / '{rec.band}' in '{rec.section[:50]}' is not one this script knows"


def specs_for(kind, det, skind, codes, qual, named, annex_by, why, groups=None, notes=None):
    """The row specs of one payout: class, rto list, cc, sc, fuels, sub_products. why = list the reason is appended to when nothing can be written.
    groups = circular_groups(...): the portal's RTO groups of the annexures. An annexure that is NOT in the document is not applied (user's rule, 26 Oct 2026;
    never carried over from an earlier circular): the payout 'except RTOs listed in Sub Annexure N' is then written for the whole state(s) and
    `notes` gets (text, spec) so build() can flag exactly those rows."""
    spec = dict(sc=SC_FULL, cc=(0, CC_OPEN_END), fuels=list(FUELS_ALL), subs=list(STD_SUBS), tnc="")
    if kind == "gcv4w":
        spec.update({"class": "gcv4w", "cc": cc_band(det["lo"], det["hi"])})
    elif kind == "gcv3w":
        spec.update({"class": "gcv3w", "fuels": ["Electric"]})
    elif kind == "tw":
        spec.update({"class": "tw", "subs": list(TW_SUBS), "fuels": ["Electric"] if det["ev"] else ["Petrol"],
                     "cc": (0, CC_OPEN_END) if det["ev"] else cc_band(det["lo"], det["hi"])})
    elif kind == "tw_saod":
        spec.update({"class": "tw", "subs": [("SAOD", "Renew", "od")], "fuels": ["Petrol", "Electric"]})
    elif kind == "bus":
        spec.update({"class": "bus", "fuels": list(det["fuels"]),
                     "sc": (round(det["lo"] + 0.01, 2), round(det["hi"] + 0.01, 2) if det["hi"] else SC_OPEN_END)})
    elif kind == "taxi":
        spec.update({"class": "taxi", "subs": list(det["subs"])})
    elif kind in ("school", "pcv2w", "pcv3w"):
        spec.update({"class": kind})
        if kind == "school":
            spec["tnc"] = TNC_SCHOOL
    elif kind == "misc":
        spec.update({"class": det["cls"], "tnc": det["tnc"]})
    rtos, plain_note = None, ""
    if qual.startswith("annexure"):
        no = qual[len("annexure"):]
        if kind != "gcv4w":
            why.append(f"'(Except RTOs listed in Sub Annexure {no})' on a class that has no annexure group")
            return []
        group = ((groups or {}).get("gcv") or {}).get((det["lo"], det["hi"]))
        annex = annex_by.get((det["lo"], det["hi"]))
        if annex is None:
            plain_note = (f"'(Except RTOs listed in Sub Annexure {no})' for {det['lo']}-{det['hi']} kg: that annexure is not in this document, so it is not applied - "
                          f"the payout is written for the whole state(s), the annexure's RTOs included")
        elif not group or not group[1]:
            why.append(f"'(Except RTOs listed in Sub Annexure {no})' for {det['lo']}-{det['hi']} kg, but no portal RTO group "
                       f"{'for the other RTOs of those states' if group else 'for that band'} (ANNEX3_GROUPS, CIRCULAR_GROUPS) for this circular")
            return []
        else:
            covered = {c for s in annex["states"] for c in STATE_NAMES.get(s.lower(), [])}
            rtos = [group[1]]
            extra = [c for c in codes if c not in covered]
            if extra:                                       # a state named in the payout that the annexure has no RTOs for (Pondicherry)
                rtos.append(rto_text(extra))
    if rtos is None:
        if skind == "all":
            rtos = [ALL_INDIA]
        elif skind == "other":
            rest = [c for c in STATE_CODES if c not in named]
            rtos = [rto_text(rest)] if rest else []
        else:
            rtos = [rto_text(codes)] if codes else []
    if not rtos:
        why.append("no state could be worked out for it")
    specs = [dict(spec, rto=r) for r in rtos]
    if plain_note and notes is not None:
        notes += [(plain_note, sp) for sp in specs]
    return specs


def emit(rows, spec, rate, dates):
    for sub, policy, pkind in spec["subs"]:
        kind = "odtp" if (rate[0] == "odtp" and pkind == "net") else pkind
        for fuel in spec["fuels"]:
            rows.append(_row(spec, sub, policy, kind, fuel, dates, rate))


# ---- Private Car: the table's segments become rows by cc / fuel / make group
class Gap:
    """Something about the Private Car rows that cannot be written or checked, in the shape build() flags (where / comm / states / section)."""

    def __init__(self, text, section="Private Car"):
        self.section, self.comm, self.states, self._where = section, "", "", text

    def where(self):
        return self._where


def _makes_in(text):
    """'Tata, Maruti, Mahindra, Toyota, Hyundai, Honda and Kia' -> {'tata', 'maruti', ...}"""
    return {k for k in (re.sub(r"[^a-z]", "", t.lower()) for t in re.split(r"[/,&]|\band\b", text, flags=re.I)) if k}


def car_segment(label):
    """('s1', n): diesel vehicles up to n cc | ('s2', m, makes): all vehicles above m cc except <makes> | ('s3',): other than above 2 segments |
    ('all',): all vehicles | None: not one this script knows"""
    m = re.search(r"diesel\s+vehicles\s+up\s?to\s+(\d+)\s*cc", label, re.I)
    if m:
        return ("s1", int(m.group(1)))
    m = re.search(r"above\s+(\d+)\s*cc\s+except\s+(.+)$", label, re.I | re.S)
    if m:
        return ("s2", int(m.group(1)), _makes_in(m.group(2)))
    k = _label_key(label)
    if k.startswith("otherthanabove"):
        return ("s3",)
    return ("all",) if k == "allvehicles" else None


# policy type of the table -> (sub_product, policy_type, kind of pi); fuel type -> fuels.  Row 7 (Long Term Package 3+3) has no sub_product in the portal's uploads.
CAR_POLICIES = {
    "bundled13": [("1+3", "New", "net")],
    "package": [("1+1", "Renew", "net")],
    "saod": [("SAOD", "Renew", "od")],
    "satplongtermliability": [("STP", "Renew", "tp")],
    "packagesaodsatplongtermliability": [("1+1", "Renew", "net"), ("SAOD", "Renew", "od"), ("STP", "Renew", "tp")],
    # April 2026 wording ("Brand New SAOD/ Brand New SATP" is left out on purpose: whether it is SAOD / STP with policy type New or Renew is the user's call)
    "satp": [("STP", "Renew", "tp")],
    "packagesaodsatp": [("1+1", "Renew", "net"), ("SAOD", "Renew", "od"), ("STP", "Renew", "tp")],
}
CAR_FUELS = {"nonelectric": FUELS_NON_EV, "electric": ["Electric"], "electricandnonelectric": FUELS_ALL}


def car_parts(seg, n, m, fuels):
    """The (fuels, cc, make group) pieces of a segment. The segments of the table partition every vehicle: diesel up to n cc (s1); above m cc except the
    7 makes (s2); and 'other than above 2 segments' (s3) = the 7 makes above m cc, every other non-diesel up to m cc, diesel from n to m cc. None if s3 lacks n or m."""
    nonev = [f for f in fuels if f != "Electric"]
    diesel = [f for f in fuels if f == "Diesel"]
    if seg[0] == "s1":
        return [dict(fuels=diesel, cc=(0, round(seg[1] + 0.01, 2)), makes=MAKES_CAR_ALL)]
    if seg[0] == "s2":
        return [dict(fuels=nonev, cc=(round(seg[1] + 0.01, 2), CC_OPEN_END), makes=MAKES_CAR_EX_SEVEN)]
    if seg[0] == "s3":
        if n is None or m is None:
            return None
        return [dict(fuels=nonev, cc=(round(m + 0.01, 2), CC_OPEN_END), makes=MAKES_CAR_SEVEN),
                dict(fuels=[f for f in nonev if f != "Diesel"], cc=(0, round(m + 0.01, 2)), makes=MAKES_CAR_ALL),
                dict(fuels=diesel, cc=(round(n + 0.01, 2), round(m + 0.01, 2)), makes=MAKES_CAR_ALL)]
    return [dict(fuels=list(fuels), cc=(0, CC_OPEN_END), makes=MAKES_CAR_ALL)]


def car_specs(cars, annex4, from_date, to_date, ask, why, groups=None):
    """[(spec, rate, dates)] for the Private Car table; `why` collects (record, reason) of what cannot be written.
    Dates: a payout that is the same in the Existing and the new column keeps the Existing column's date (it has been in force since then, as in the July
    upload); a changed or new payout, and the Sub Annexure 4 commission, take from_date. groups = circular_groups(...)."""
    out, fmt_d = [], (lambda d: d.strftime("%d/%m/%Y"))
    a_grp, ex_grp = ((groups or {}).get("car") or (None, None))
    new_dates = (fmt_d(from_date), fmt_d(to_date))
    blocks = {}
    for r in cars:
        blocks.setdefault((_label_key(r.policy), _label_key(r.business), _label_key(r.fuel)), []).append(r)
    for (pk, bk, fk), recs in blocks.items():
        subs, fuels = CAR_POLICIES.get(pk), CAR_FUELS.get(fk)
        if subs is None or fuels is None:
            why += [(r, f"{r.policy}: the portal's July upload has no sub_product for it" if subs is None else f"the fuel type {r.fuel!r} is not one this script knows") for r in recs]
            continue
        segs = [(r, car_segment(r.segment)) for r in recs]
        n = next((s[1] for _, s in segs if s and s[0] == "s1"), None)
        m = next((s[1] for _, s in segs if s and s[0] == "s2"), None)
        s1_rate = None
        for r, seg in segs:
            comm = read_commission(r.comm, r.where(), ask)
            if comm[0] == "unread":
                why.append((r, f"the commission {comm[1]!r} is not a percentage"))
                continue
            if comm[0] != "num":
                continue                                    # NA: no payout for that case
            if seg is None:
                why.append((r, f"the segment {r.segment!r} is not one this script knows"))
                continue
            parts = car_parts(seg, n, m, fuels)
            if parts is None:
                why.append((r, "'Other than above 2 segments' needs the 'diesel up to N cc' and 'above M cc except ...' segments of the same policy type, which were not found"))
                continue
            unchanged = bool(r.date_old) and _clean(r.existing) == _clean(r.comm) and _clean(r.existing) != ""
            dates = (fmt_d(r.date_old), new_dates[1]) if unchanged else new_dates
            if seg[0] in ("s1", "all"):                     # the payout of diesel up to n cc: its own segment, or 'all vehicles'
                s1_rate = (comm[1], dates)
            for sub, policy, kind in subs:
                rto = ex_grp if sub in CAR_ANNEX4_POLICIES else ALL_INDIA
                if rto is None:
                    why.append((r, f"no portal RTO group is known for this circular's Sub Annexure (CIRCULAR_GROUPS), so the {sub} rows cannot be written"))
                    continue
                for part in parts:
                    if part["fuels"]:
                        out.append((dict(part, **{"class": "car"}, rto=rto, sc=SC_FULL, subs=[(sub, policy, kind)], tnc=""), ("num", comm[1]), dates))
        for sub, policy, kind in subs:                      # Sub Annexure 4: the 40% RTOs, all segments except diesel up to n cc
            if sub not in CAR_ANNEX4_POLICIES:
                continue
            if annex4 is None or annex4["commission"] is None:
                why.append((Gap(f"Private Car {sub}"), "Sub Annexure 4 (the 40% RTOs) was not found or has no commission % - no 40% rows are written"))
                continue
            if a_grp is None:
                continue                                    # reported above, row by row
            cut = annex4["except_diesel"] or n
            if n is not None and annex4["except_diesel"] and annex4["except_diesel"] != n:
                why.append((Gap(f"Private Car {sub}"), f"Sub Annexure 4 leaves out diesel up to {annex4['except_diesel']} cc but the table's diesel segment is up to {n} cc"))
            base = dict({"class": "car"}, rto=a_grp, makes=MAKES_CAR_ALL, sc=SC_FULL, subs=[(sub, policy, kind)], tnc="")
            other = [f for f in fuels if f != "Diesel"]
            if other:
                out.append((dict(base, fuels=other, cc=(0, CC_OPEN_END)), ("num", annex4["commission"]), new_dates))
            if "Diesel" in fuels and cut:
                out.append((dict(base, fuels=["Diesel"], cc=(round(cut + 0.01, 2), CC_OPEN_END)), ("num", annex4["commission"]), new_dates))
                if s1_rate:
                    out.append((dict(base, fuels=["Diesel"], cc=(0, round(cut + 0.01, 2))), ("num", s1_rate[0]), s1_rate[1]))
                else:
                    why.append((Gap(f"Private Car {sub}"), f"no 'diesel up to {cut} cc' payout in the table, so diesel up to {cut} cc has no row in the Sub Annexure 4 RTOs"))
    return out


def car_policies(label):
    """The policy-type cell of the August / October Private Car table -> (fuels, [(sub_product, policy_type, kind of pi)], [phrases that have no sub_product]).
    'Non Electric - ...' = the four non-electric fuels, 'Electric Cars - ...' = Electric, 'Non Electric & Electric - SAOD' = all five."""
    low, unwritten = _clean(label).lower(), []
    plain = re.sub(r"non[\s-]*electric", " ", low)
    fuels = (list(FUELS_ALL) if "electric" in plain else list(FUELS_NON_EV)) if plain != low else (["Electric"] if "electric" in low else list(FUELS_NON_EV))
    for phrase, name in (("long term package", "Long Term Package (3+3)"), ("long term liability", "Long term Liability")):
        if phrase in low:
            unwritten.append(name)
            low = low.replace(phrase, " ")
    subs = [s for word, s in (("bundled", ("1+3", "New", "net")), ("package", ("1+1", "Renew", "net")), ("satp", ("STP", "Renew", "tp")),
                              ("saod", ("SAOD", "Renew", "od"))) if word in low]
    return fuels, subs, unwritten


def car_cc(label):
    """'Upto 1000 CC' / '>1000 CC and upto 1200 CC' / '>2000 CC' / 'All Vehicles' -> (cc_min, cc_max), or None"""
    low = _clean(label).lower()
    if re.fullmatch(r"all\s+vehicles?", low):
        return 0, CC_OPEN_END
    m = re.fullmatch(r"upto\s+(\d+)\s*cc", low)
    if m:
        return cc_band(None, int(m.group(1)))
    m = re.fullmatch(r">\s*(\d+)\s*cc\s+and\s+upto\s+(\d+)\s*cc", low)
    if m:
        return cc_band(int(m.group(1)), int(m.group(2)))
    m = re.fullmatch(r">\s*(\d+)\s*cc", low)
    return cc_band(int(m.group(1)), None) if m else None


def car_specs_revised(recs, annex, groups, from_date, to_date, ask, why, overlaps):
    """[(spec, rate, dates)] for the Private Car table of the August layout (cc segment x states, no make groups, no existing column; every row takes
    from_date). Package (1+1) is the only policy type that gets Sub Annexure 3's 40% (CAR_ANNEX4_POLICIES). In its RTOs the 40% replaces the table's
    payout for every fuel except diesel up to the annexure's cc, so the table's rows must not cover those RTOs too: an 'All states' row goes to the
    group of all the other RTOs, but a row for some states cannot - the master has no 'these states except the 40% RTOs' group - so it is written for the
    states and `overlaps` gets a note that build() flags on exactly those rows. `why` collects (record, reason) of what cannot be written."""
    out = []
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    a_grp, ex_grp = ((groups or {}).get("car") or (None, None))
    cut = (annex or {}).get("except_diesel")
    cut_cc = round(cut + 0.01, 2) if cut else None
    annex_states = set()
    if annex:
        annex_states = {c[:2] for c in annex["rtos"]} | {p for prefixes, _ in annex["all_except"] for p in prefixes}
    blocks, seen_unwritten = {}, set()
    for r in recs:
        blocks.setdefault(r.policy, {}).setdefault(r.segment, []).append(r)
    for policy, segs in blocks.items():
        fuels, subs, unwritten = car_policies(policy)
        first = next(iter(segs.values()))[0]
        for phrase in unwritten:
            if phrase not in seen_unwritten:
                seen_unwritten.add(phrase)
                why.append((Gap("Private Car"), f"{phrase} has no sub_product in the portal's upload, so it is not written"))
        if not subs:
            why.append((first, f"the policy type {policy!r} is not one this script knows"))
            continue
        for seg_label, rs in segs.items():
            cc = car_cc(seg_label)
            if cc is None:
                why += [(r, f"the segment {seg_label!r} is not one this script knows") for r in rs]
                continue
            parsed = [(r, read_commission(r.comm, r.where(), ask), read_states(r.states)) for r in rs]
            named = {c for _, _, (k, codes, q, left) in parsed if k == "list" for c in codes}
            for r, comm, (skind, codes, qual, left) in parsed:
                if comm[0] == "unread":
                    why.append((r, f"the commission {comm[1]!r} is not a percentage"))
                    continue
                if comm[0] != "num":
                    if comm[0] == "odtp":
                        why.append((r, "an OD / TP split payout in the Private Car table is not one this script knows"))
                    continue                                # NA: no payout for that case
                if left:
                    why.append((r, f"the states text has words that are no state name: {left!r}"))
                    continue
                if skind == "all":
                    plain, row_states = ALL_INDIA, set(STATE_CODES)
                elif skind == "other":
                    rest = [c for c in STATE_CODES if c not in named]
                    plain, row_states = (rto_text(rest) if rest else None), set(rest)
                else:
                    plain, row_states = (rto_text(codes) if codes else None), set(codes)
                if plain is None:
                    why.append((r, "no state could be worked out for it"))
                    continue
                for sub, ptype, kind in subs:
                    base = dict({"class": "car"}, makes=MAKES_CAR_ALL, sc=SC_FULL, subs=[(sub, ptype, kind)], tnc="", cc=cc)
                    over = []
                    if sub in CAR_ANNEX4_POLICIES and annex is not None and annex["commission"] is not None:
                        if "Diesel" in fuels and cut_cc and cc[0] < cut_cc < cc[1]:
                            why.append((r, f"the segment {seg_label!r} runs across the annexure's diesel limit of {cut} cc, so its diesel rows are written for the whole scope"))
                        over = [f for f in fuels if f != "Diesel" or (cut_cc and cc[0] >= cut_cc)]
                    keep = [f for f in fuels if f not in over]
                    if keep:
                        out.append((dict(base, fuels=keep, rto=plain), ("num", comm[1]), dates))
                    if not over:
                        continue
                    if skind == "all":
                        if ex_grp is None:
                            why.append((r, f"no portal RTO group is known for this circular's Sub Annexure (CIRCULAR_GROUPS), so the {sub} rows cannot be written"))
                            continue
                        out.append((dict(base, fuels=over, rto=ex_grp), ("num", comm[1]), dates))
                    else:
                        out.append((dict(base, fuels=over, rto=plain), ("num", comm[1]), dates))
                        shared = sorted(row_states & annex_states, key=STATE_CODES.index)
                        if shared:
                            overlaps.append(dict(rto=plain, sub=sub, fuels=list(over), cc=cc, states=shared, seg=seg_label))
        for sub, ptype, kind in subs:                       # Sub Annexure 3: the 40% RTOs, every fuel except diesel up to `cut` cc
            if sub not in CAR_ANNEX4_POLICIES:
                continue
            if annex is None or annex["commission"] is None:
                why.append((Gap(f"Private Car {sub}"), "the annexure of the 40% RTOs was not found in this document (or has no commission %), so it is not applied - no 40% rows are written"))
                continue
            if a_grp is None:
                continue                                    # reported above, row by row
            base = dict({"class": "car"}, rto=a_grp, makes=MAKES_CAR_ALL, sc=SC_FULL, subs=[(sub, ptype, kind)], tnc="")
            other = [f for f in fuels if f != "Diesel"]
            if other:
                out.append((dict(base, fuels=other, cc=(0, CC_OPEN_END)), ("num", annex["commission"]), dates))
            if "Diesel" in fuels and cut_cc:
                out.append((dict(base, fuels=["Diesel"], cc=(cut_cc, CC_OPEN_END)), ("num", annex["commission"]), dates))
    return out


def master_checks(df, review, masters, annex_by, annex4, seven, groups=None):
    """The master lists are the authority, so a master group that does not hold what the circular says is flagged on the rows that use it: the Sub Annexure 3
    and 4 RTO groups against the RTO lists printed in the circular, the groups of the other RTOs against 'all RTOs of the state minus those', the Private Car
    make groups against the makes the table names. Nothing is corrected here."""
    allc = masters.codes(ALL_INDIA)

    def flag(col, name, text):
        review.flag(_short(text), lambda d, c=col, n=name: np.array(d[c].astype(str) == n, dtype=bool))

    gcv_groups = ((groups or {}).get("gcv")) or {}
    a_grp, ex_grp = ((groups or {}).get("car")) or (None, None)
    for (lo, hi), a in sorted(annex_by.items()):
        group = gcv_groups.get((lo, hi))
        if not group:
            continue
        pdf = {c for v in a["states"].values() for c in v}
        for name, expected, what in ((group[0], pdf, f"the preferred RTOs listed in Sub Annexure {a.get('no') or 3}"),
                                     (group[1], {c for c in allc if c[:2] in {x for s in a["states"] for x in STATE_NAMES.get(s.lower(), [])}} - pdf,
                                      "the other RTOs of those states")):
            have = masters.codes(name) if name else set()
            if have and have != expected:
                flag("new_rto_list", name, f"master RTO group '{name}' does not hold {what} ({lo}-{hi} kg): only in the circular {sorted(expected - have)[:10]}, "
                                           f"only in the master {sorted(have - expected)[:10]}")
    if annex4 and a_grp:
        no = annex4.get("no") or 4
        pdf4 = set(annex4["rtos"])
        for prefixes, gone in annex4["all_except"]:
            pdf4 |= {c for c in allc if c[:2] in prefixes and c not in gone}
        have = masters.codes(a_grp)
        if have and have != pdf4:
            flag("new_rto_list", a_grp, f"master RTO group '{a_grp}' does not hold the RTOs of Sub Annexure {no}: only in the circular {sorted(pdf4 - have)[:10]}, "
                                        f"only in the master {sorted(have - pdf4)[:10]}")
        ex = masters.codes(ex_grp)
        gap = allc - have - ex
        if ex and gap:
            states = {}
            for c in gap:
                states[c[:2]] = states.get(c[:2], 0) + 1
            flag("new_rto_list", ex_grp, f"master RTO group '{ex_grp}' lacks {len(gap)} RTO(s) that {ALL_INDIA} has and no Annexure {no} group has "
                                         f"({', '.join(f'{s} {n}' for s, n in sorted(states.items()))}): policies registered there match no rate of this group")
    models = masters.makes.get(MAKES_CAR_ALL)
    if models and seven:
        allm = set(models)
        absent = sorted(mk for mk in seven if not any(e.split()[0].lower() == mk for e in allm))
        if absent:
            flag("new_vehicle_makes", MAKES_CAR_SEVEN, f"the make(s) {absent} named in the Private Car table have no model in the master's {MAKES_CAR_ALL}")
        sev = {e for e in allm if e.split()[0].lower() in seven}
        for name, expected, what in ((MAKES_CAR_SEVEN, sev, "the models of the makes the table names"), (MAKES_CAR_EX_SEVEN, allm - sev, "all other models")):
            have = set(masters.makes.get(name, ()))
            if have and have != expected:
                flag("new_vehicle_makes", name, f"master make group '{name}' does not hold {what} of {MAKES_CAR_ALL}: it lacks {len(expected - have)} "
                                                f"{sorted(expected - have)[:6]} and has {len(have - expected)} that do not belong {sorted(have - expected)[:6]}")


_SECTION_PRODUCTS = (("twowheelers", ["TW"]), ("passengercarrying", ["PCV 4W", "PCV 3W", "PCV 2W"]), ("goodscarrying", ["GCV 4W", "GCV 3W"]),
                     ("goodcarrying", ["GCV 4W", "GCV 3W"]), ("miscellaneous", ["MISCD"]), ("miscvehicles", ["MISCD"]), ("privatecar", ["Private Car"]))


def products_of(section):
    k = _label_key(section)
    return next((p for key, p in _SECTION_PRODUCTS if key in k), None)


def build(pdf_path, from_date, to_date, log=say, ask=None, tables=None):
    """Read the PDF and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the document itself is missing something. Text rules that cannot be applied are never asked
    about: they are flagged in the remarks column (see ManualReview)."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if tables is None:
        log(f"Reading {os.path.basename(str(pdf_path))}...")
        pdf_path, tables = open_file(ask, pdf_path, "the United PDF", read_pdf, PDF_EXTS)
        if getattr(tables, "transcribed_from", None):
            log(f"This PDF is a scan: using its transcription {tables.transcribed_from} (the tables were read off the page images, not parsed from the PDF)")
    warnings, rows, review = [], [], ManualReview()
    records, annexes = extract_sections(tables, ask, warnings)
    cars, annex4, annex_by = extract_car(tables, warnings), None, {}
    cars_rev = extract_car_revised(tables, warnings)       # the August layout of the Private Car table (revised commission only)
    for a in annexes:                                       # one Sub Annexure 3 band can run over several pages
        if a["lo"] is None:
            if a["city"] and annex4 is None:
                annex4 = a                                  # Sub Annexure 4: the RTOs of identified cities (Private Car)
            elif a["city"]:
                annex4["rtos"] |= a["rtos"]
                annex4["all_except"] += a["all_except"]
                annex4["commission"] = annex4["commission"] if annex4["commission"] is not None else a["commission"]
            else:
                warnings.append(f"page {a['page']}: '{a['title'][:70] or 'a table of RTOs'}' ({a['commission']}% for the listed RTOs) is not converted")
            continue
        got = annex_by.setdefault((a["lo"], a["hi"]), dict(lo=a["lo"], hi=a["hi"], commission=None, states={}, no=a["no"]))
        got["commission"] = got["commission"] if got["commission"] is not None else a["commission"]
        for s, r in a["states"].items():
            got["states"].setdefault(s, []).extend(r)
    log(f"Read {len(tables)} table(s): {len(records)} payout(s) of the new column, {len(cars) + len(cars_rev)} Private Car payout(s), {len(annex_by)} GCV annexure band(s)"
        + (f", Sub Annexure {annex4['no'] or 4} ({annex4['commission']}% for {len(annex4['rtos'])} listed RTOs and {len(annex4['all_except'])} whole state(s))" if annex4 else ""))
    if not records and not cars and not cars_rev:
        raise GridError("no payout found in the PDF - looked for tables with an 'Existing Pay-out' and a 'Pay-out (w.e.f. ...)' column")
    new_dates = sorted({r.date_new for r in records + cars if r.date_new})
    groups = circular_groups(new_dates[-1] if new_dates else None)         # the portal's RTO groups of THIS circular's annexures
    if groups is None:
        warnings.append(f"no portal RTO group is known for the circular effective {new_dates[-1]:%d/%m/%Y} (CIRCULAR_GROUPS): the rows that need an annexure group are not written")
    for pno, has_images in getattr(tables, "untabled", ()):
        what = "a scanned image whose text this script cannot read" if has_images else "text"
        warnings.append(f"page {pno} has no table (a cover letter or notes: {what}) - it is NOT read by this script: read it for rules that change the rows")
    if new_dates:
        old = sorted({r.date_old for r in records + cars if r.date_old})
        log(f"The new column is effective from {', '.join(d.strftime('%d/%m/%Y') for d in new_dates)}"
            + (f" (existing column: {', '.join(d.strftime('%d/%m/%Y') for d in old)})" if old else ""))
        if any(d != from_date for d in new_dates):
            review.flag(f"the PDF says the new payouts are effective from {', '.join(d.strftime('%d/%m/%Y') for d in new_dates)} "
                        f"but these rows carry from_date {from_date:%d/%m/%Y}")
    else:
        warnings.append("no 'w.e.f.' date found in the heading of the new column - from_date is the one you typed")
    for tb in tables:
        for line in tb.outside:
            if unknown_notes([line], STANDING_NOTES):                  # a rule printed under one table may concern every product: flagged on every row (a superset, never fewer)
                review.flag(_short(f"text outside the tables (page {tb.page}): {line}"))

    blocks = {}                                             # all the payouts of one class / band share a block ("Other than above States" = not named by the others)
    for rec in records:
        blocks.setdefault((rec.page, rec.section, rec.cls, rec.band), []).append(rec)
    not_written, applied_plain = [], []                     # (record, why): flagged in remarks, never guessed | (text, spec): a payout written without its annexure
    for recs in blocks.values():
        kind, det = dispatch(recs[0])
        if kind in (None, "unmapped"):
            not_written += [(r, det) for r in recs]
            continue
        parsed = [(r, read_commission(r.comm, r.where(), ask), read_states(r.states)) for r in recs]
        named = {c for _, _, (k, codes, q, left) in parsed if k == "list" for c in codes}
        for r, comm, (skind, codes, qual, left) in parsed:
            if comm[0] == "unread":
                not_written.append((r, f"the commission {comm[1]!r} is not a percentage"))
            elif comm[0] == "none":
                continue                                    # NA: the new column has no payout for that case
            elif left:
                not_written.append((r, f"the states text has words that are no state name: {left!r}"))
            else:
                why = []
                for spec in specs_for(kind, det, skind, codes, qual, named, annex_by, why, groups, applied_plain):
                    emit(rows, spec, comm if comm[0] == "odtp" else ("num", comm[1]), dates)
                not_written += [(r, w) for w in why]
    for (lo, hi), a in sorted(annex_by.items()):            # the GCV annexure: the preferred RTOs of excluded states, a payout of their own
        group = ((groups or {}).get("gcv") or {}).get((lo, hi))
        n = sum(len(v) for v in a["states"].values())
        log(f"Sub Annexure {a['no'] or 3}, {lo}-{hi} kg: {a['commission']}% for the preferred RTOs ({', '.join(f'{s} {len(v)}' for s, v in a['states'].items())}; {n} RTOs read)")
        if group is None:
            warnings.append(f"Sub Annexure {a['no'] or 3} has a table for {lo}-{hi} kg but no portal RTO group is known for it for this circular "
                            f"(ANNEX3_GROUPS, CIRCULAR_GROUPS) - its payout is NOT in the output")
        elif a["commission"] is None:
            warnings.append(f"Sub Annexure {a['no'] or 3} {lo}-{hi} kg: no commission % found - its payout is NOT in the output")
        else:
            emit(rows, dict(sc=SC_FULL, cc=cc_band(lo, hi), fuels=list(FUELS_ALL), subs=list(STD_SUBS), tnc="", **{"class": "gcv4w", "rto": group[0]}),
                 ("num", a["commission"]), dates)
    seven, overlaps = set(), []
    if cars:                                                # Private Car: the table's segments, then Sub Annexure 4
        car_why = []
        for spec, rate, car_dates in car_specs(cars, annex4, from_date, to_date, ask, car_why, groups):
            emit(rows, spec, rate, car_dates)
        not_written += car_why
        seven = next((car_segment(r.segment)[2] for r in cars if (car_segment(r.segment) or ("",))[0] == "s2"), set())
    if cars_rev:                                            # Private Car, August layout: cc segment x states, then the 40% RTOs of the annexure
        car_why = []
        for spec, rate, car_dates in car_specs_revised(cars_rev, annex4, groups, from_date, to_date, ask, car_why, overlaps):
            emit(rows, spec, rate, car_dates)
        not_written += car_why
    if not rows:
        raise GridError("nothing to write - no payout of the PDF could be turned into rows")
    df = pd.DataFrame(rows)
    df["id"] = ROW_ID
    for text, spec in applied_plain:                        # a payout whose annexure is not in the document: written for the whole state(s), flagged on exactly those rows
        warnings.append(f"applied without its annexure - {text}")
        review.flag(_short(text), lambda d, sp=spec: np.array((d["_product"] == CLASSES[sp["class"]]["product"]) & (d["new_rto_list"] == sp["rto"])
                                                              & (d["cc_min"].astype(float) == sp["cc"][0]) & (d["cc_max"].astype(float) == sp["cc"][1]), dtype=bool))
    for o in overlaps:                                      # a state-wide row that also covers some of the 40% RTOs: the master has no group to keep them apart
        a_no = (annex4 or {}).get("no") or 3
        review.flag(_short(f"Private Car {o['sub']} {o['seg']}, states {o['rto']}: this row covers the whole state(s), including the Sub Annexure {a_no} RTOs of {', '.join(o['states'])} "
                           f"that the 40% rows of {((groups or {}).get('car') or ('the annexure group',))[0]} also cover, so both match there - the portal needs a group of these states without those RTOs "
                           f"(the master has none)"),
                    lambda d, o=o: np.array((d["_product"] == "Private Car") & (d["sub_product"] == o["sub"]) & (d["new_rto_list"] == o["rto"]) & d["fuel_type"].isin(o["fuels"])
                                            & (d["cc_min"].astype(float) == o["cc"][0]) & (d["cc_max"].astype(float) == o["cc"][1]), dtype=bool))
    for r, why in not_written:
        prods = products_of(r.section)
        detail = "".join(f", {x}" for x in ((f"payout {r.comm!r}" if r.comm else ""), (f"states {r.states!r}" if r.states else "")) if x)
        review.flag(_short(f"{why} ({r.where()}{detail})"), (lambda d, p=prods: np.array(d["_product"].isin(p), dtype=bool)) if prods else None)
        warnings.append(f"not written - {why} ({r.where()}{', payout ' + repr(r.comm) if r.comm else ''})")
    masters = load_masters(ask)
    check_names(df, review, masters, log)                   # every RTO / make group written must be in the master lists
    master_checks(df, review, masters, annex_by, annex4, seven, groups)     # ... and hold what the circular says
    review.report(df, log)                                  # fills the remarks column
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


def _norm_rto(s):
    """'HR,KA,RJ' and 'RJ,HR,KA' are the same list of states; anything else (an RTO group name, ALLINDIA) is compared as it is"""
    parts = [p.strip() for p in str(s).split(",")]
    return ",".join(sorted(set(parts))) if parts and all(re.fullmatch(r"[A-Z]{2}", p) for p in parts) else str(s)


def diff_against_reference(df, ref_path, log=say):
    """Compare with an earlier upload CSV. Lists of states are compared as sets; the remarks column is ignored."""
    ref = pd.read_csv(ref_path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")
    mine = to_csv_frame(df)
    missing = [c for c in KEY_COLUMNS if c not in ref.columns]
    if missing:
        raise ValueError(f"the earlier upload has no column(s) {missing} - it does not look like an upload file")
    mine["new_rto_list"], ref["new_rto_list"] = mine["new_rto_list"].map(_norm_rto), ref["new_rto_list"].map(_norm_rto)
    case_only = 0                                           # a make name that differs from the reference only in capitals is the same group: it is counted, not reported as new + removed
    for col in ("new_vehicle_makes", "new_rto_list"):
        known = set(ref[col])
        case_only += int((~mine[col].isin(known) & mine[col].str.lower().isin({x.lower() for x in known})).sum())
        mine[col], ref[col] = mine[col].str.lower(), ref[col].str.lower()
    if case_only:
        log(f"  {case_only} row(s) spell a make or RTO group name differently from the reference only in capitals (compared as the same name; the masters' spelling is written)")

    def key(d):
        d = d.copy()
        for c in ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max"):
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
    detail, masks = {}, {}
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
            detail[c], masks[c] = int(d.sum()), d
        changed |= d
    log(f"  vs {os.path.basename(ref_path)}: {len(only_new)} new rows, {len(only_ref)} removed rows, "
        f"{int(changed.sum())} rows with changed values (of {len(both)} matching keys)")
    for c, n in detail.items():
        ex = both[masks[c]][["_k", c, c + "_ref"]].head(3).values.tolist()
        log(f"    column {c}: {n} differ, e.g. {ex}")
    for label, frame, col in (("new rows", only_new, "product"), ("removed rows", only_ref, "product_ref" if "product_ref" in only_ref else "product")):
        if len(frame):
            by = frame.groupby(col).size()
            log(f"    {label} by product: " + "; ".join(f"{n} x {p}" for p, n in by.items()))
    return len(only_new), len(only_ref), int(changed.sum())


def report(df, warnings, log=say, ask=None):
    """Print what is about to be written; rows that repeat a key keep the lowest payin (resolve_duplicates). Returns the frame to write."""
    ask = ask or Asker()
    df = resolve_duplicates(df, KEY_COLUMNS, ask)
    log(f"\nRows to write: {len(df):,}   ({df['product'].nunique()} products, fuels {', '.join(sorted(df['fuel_type'].unique()))})")
    for (prod, cls, sub), n in df.groupby(["product", "make_model_class", "sub_product"]).size().items():
        log(f"  {prod:<8} {cls:<28} {sub:<5} {n:>6,}")
    log(f"Duplicate keys: {int(df.duplicated(KEY_COLUMNS).sum())}")
    pi = df[["pi_od_rate", "pi_tp_rate", "pi_net_rate"]].max(axis=1)
    po = df[["po_od_rate", "po_tp_rate", "po_net_rate"]].max(axis=1)
    log(f"PO floored to 0 (pi > 0 but pi <= {PO_CUT:g}): {int(((pi > 0) & (po == 0)).sum())}")
    for w in warnings:
        log(f"WARNING: {w}")
    return df


def main(pdf_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None):
    ask = ask or Asker()
    df, warnings = build(pdf_path, from_date, to_date, log, ask)
    df = report(df, warnings, log, ask)
    diff = compare_safely(ask, diff_against_reference, df, ref_path, log)
    ask.summary(log)
    if ask.interactive:
        notes = []
        if warnings:
            notes.append("some payouts of the PDF are not in the output (see WARNING above)")
        if diff and (diff[0] + diff[1]) > 0.25 * len(df):
            notes.append(f"{diff[0]} rows are new and {diff[1]} rows are gone compared with the earlier upload")
        question = ("Heads-up: " + "; ".join(notes) + ". Write the file anyway?" if notes
                    else "Everything look right? Write the file now?")
        if not ask.confirm(question, True):
            raise GridError("stopped by you - nothing was written")
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"UNITED_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
    log(f"\nWrote {out_path}")
    return out_path


# %% ---------------------------------------------------------------- ENTRY POINTS
def collect_uploads(ask):
    """Colab: upload the files; asks again if nothing usable came up. Returns (PDF, earlier upload or None)."""
    while True:
        uploaded = colab_upload(ask)
        pdfs, csvs, ignored = [], [], []
        for name, data in (uploaded or {}).items():
            try:
                with open(name, "wb") as fh:
                    fh.write(data)
            except OSError as e:
                raise GridError(f"cannot save the uploaded file {name}: {e}")
            low = name.lower()
            (csvs if low.endswith(".csv") else pdfs if low.endswith(PDF_EXTS) else ignored).append(name)
        if ignored:
            say(f"Ignored (neither a PDF nor a CSV): {ignored}")
        if pdfs:
            break
        if not ask.confirm("No PDF came with that upload. Upload again?", True):
            raise GridError("no PDF was uploaded")
    pdf = pdfs[0] if len(pdfs) == 1 else ask.choose(
        "more than one PDF was uploaded", [(n, n) for n in pdfs], question="You uploaded more than one PDF. Which one is the United commission structure?", short="PDF")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return pdf, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the United commission structure PDF and, optionally, an earlier upload (.csv) to compare with")
    try:
        pdf, ref = collect_uploads(ask)
        say(f"\nFiles received: PDF = {pdf}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(pdf, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("united_commission_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="United commission structure PDF -> United upload CSV")
    ap.add_argument("--grid", help="the United commission PDF - asked for if left out")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        pdf = a.grid or ask_file(ask, "no PDF given - pass --grid <commission.pdf>",
                                 "Path of the United commission PDF - you can drag the file into this window:", exts=PDF_EXTS)
        pdf = clean_path(pdf)
        if not os.path.isfile(pdf):
            raise GridError(f"PDF not found: {pdf}")
        ref = a.ref
        if ref is None and ask.interactive:
            try:
                ref = ask_file(ask, "", "Earlier upload CSV to compare with (path), or press Enter to skip:", exts=(".csv",), blank_ok=True) or None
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
        main(pdf, from_date, to_date, a.out, ref, ask=ask)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("united_commission_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
    