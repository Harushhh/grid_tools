"""
Go Digit General Insurance agency grid -> Go Digit upload CSV
=============================================================

Builds the rate-config upload file (the same 42 columns as "rates_export (NN).csv") from the workbook Go Digit circulates for the agency channel
("Delhi_PAN_India_Agency.xls", password protected).  Rates come only from that workbook.

What the workbook holds and how it becomes rows (checked against the user's October 2026 upload, 47,532 rows, from_date 15/10/2026)
-----------------------------------------------------------------------------------------------------------------------------------
Hidden sheets are older versions or helpers and are never read; the visible sheets are the grid of the month.

How the workbook is read (10 Nov 2026)
--------------------------------------
Nothing is found by a sheet's NAME or by counting cells from a header.  Go Digit renamed every sheet of the November workbook ("LATEST CV COMBINED GRID" -> "CV Grid", "Latest 2W 1+1 & SATP" ->
"New 2W Comp & SATP wef 1st Nov", "PVT Car Comp+SAOD" -> "New 4W Comp_SAOD", " PVT Car TP" -> "4W TP Consolidated" ...) and put new columns in the middle of tables, so every table is found by what its
header row SAYS (Spec / find_table: aliases per field, a typo is read as the field and said so, the sheet name only breaks a tie) and every column inside it by its own header (block_ranges: from a
'Cluster' header to the next one).  Titles above the columns ('1+1' / 'SATP', 'With CPA' / 'Without CPA', 'SAOD' / 'Comp', 'COMPREHENSIVE' / 'THIRD-PARTY') tell the groups apart, never their order.
Two payout columns ('Max CD2' beside 'Avg CD2') are decided by PAYOUT_MEASURE (the user's answer of 10 Nov 2026: 'Avg CD2'; None = a numbered question, choose_payout), the private-car volume slab is the first of PC_VOLUME_SLABS the sheet has (a later one is a warning; none of them is a question), a table that is not there stops the run with what was expected and
what the workbook has (table_missing), a header nobody reads is listed in the warnings (warn_unread).  The sheet names in the text below are those of the October workbook.

* "LATEST CV COMBINED GRID"  (commercial vehicles; one grid row = one cluster x segment x body type x make)
    Cluster segment | Segment | Body Type | RTO Cluster | State | Make / Variant | CD1 (OD-disc) | Comprehensive CD2 by vehicle age (New, 1 Yr ... 11+ Yr) | Third-party / SATP CD2 by age
    CD1 is the OD discount the payout is valid for, CD2 is the payout in percent (a fraction in the cell: 0.325 = 32.5).
    Cluster segment -> product / RTO group / make group:
      CV HCV -> GCV 4W (12 t and above; class Truck / Dumper Tipper / Tanker / Trailer from the body type), CV LCV, CV MCV -> GCV 4W, CV GCV3 -> GCV 3W (E-Loaders = Electric, with/without CPA),
      CV MiscD / CV Tractor -> MISCD, CV PCV2W(All) 3W Non-electric -> PCV 2W and PCV 3W (the same rates for both), PCV 3W Electric -> PCV 3W, CV PCV4 (Upto 5 seating) -> PCV 4W Taxi,
      Staff Bus -> PCV 4W Other Bus.  (School Bus: see WRITE_SCHOOL_BUS.)
    The RTO group is  GO-DIGIT_OCT26_<segment>_<cluster>  (spaces -> '_'; capitals as the portal's master spells it); a cluster whose group the master lacks is flagged and listed with its RTO codes.
    One row per age column and fuel:  New = age 0-1 (add_tnc 'New'), 1 Yr = 1-2 ... 5 Yr = 5-6, 6-10 Yr = 6-10.01, 11+ Yr = 10.01-99.  Comprehensive = 1+1 / On Net, SATP = STP / On TP, po = pi - 7.
    Weight band of the segment text = cc_min / cc_max in kg ('GCV4 12 to 20T' = 12000.01-20000.01).  PO of a 'D' (decline), a blank cell or an error cell (#VALUE!) is 0: a zero card is written so the
    entry is declined rather than falling through to a wider card (a blank cell is a placeholder that never beats a real rate for the same entry).
    CD1 -> tariff band:  '0-60%' / '60%' / 0.85 = tariff_max CD1 + 0.01 (no CD1 = 100.01); 'New/1yr: D | 2-5yr: 80% | 6yr+: 85%/90%' = a cap per age group ('D' = declined = 100.01, an age group the text
    does not name continues the previous cap); '85%/90%' with a CD2 cell '29%/26%' = two bands (0-85.01 at 29, 85.01-90.01 at 26); two grid rows of one entry chain their bands (a higher cap starts where
    the lower one ends); SATP rows are always 0-100.01.  'With Addon: 85%/90% Without Addon: 60%' = is_zd YES / NO; 'with NCB/break in > 90 days : 90%, without NCB : 80%' = is_ncb YES (add_tnc 'Break in > 90 days') / NO.
    Notes of the sheet 'CV Remarks' that the script applies:  'Volvo, Scania to block' (make group without Volvo) and, for Non-Dumper/Tipper (Truck), 'Daimler, Bharat Benz and Mahindra to operate at 70% CD1' (their own rows, cap 70).
    Taxi: 'With Add on cover' / 'Without Add on cover' = is_zd YES / NO on comprehensive rows; SATP rows carry no NCB and no ZD (NA).
* Two-wheelers and Private Car: see the sections further down (TW / PC).
* Whatever text this script does not understand is NEVER guessed at: the rows carry  Manual Review Required: [text]  in the remarks column.
* Two grid rows that give one entry (the same card key) different payins: the LOWEST is written (the user, 27 Oct 2026); each such entry is listed in the sheet 'Lowest rate chosen' of the review workbook.

The workbook is password protected (the file is called .xls but is really an encrypted .xlsx): give the password with --password (or the environment variable GRID_PASSWORD, or type it when asked: the typing
is hidden); it is never stored.  Reading it needs the small package msoffcrypto-tool (a genuine old .xls also needs xlrd); an .xlsx saved without the password needs neither.

Interactive
-----------
The script checks the workbook while it reads it.  Whenever something about the GRID it needs is missing, unclear or odd - a sheet or header that is not where it should be, dates that look wrong,
a file that will not open or write - it stops, asks you a specific question (type the number of an option, or q to stop, or ? for the details), remembers the answer and carries on.  Every answer is
listed at the end of the run, and you confirm before the file is written.  It never asks you for a rate.  With --no-prompt (or when there is no keyboard) it asks nothing and stops with the
question as the error message instead.  If something goes wrong that it did not foresee it says so in one line and saves the technical details to a *_error_*.txt file.

Google Colab
------------
Paste this whole file into one cell (or upload it and `%run godigit_agency_to_config.py`) and run it.  Upload the workbook (and, optionally, an earlier upload CSV to get a diff report); it asks for
the password, from_date and to_date (DD/MM/YYYY), writes the dates into every row, and downloads GODIGIT_UPLOAD_<yyyy-mm>.csv.  The master workbooks (RTO / make-model) must be in a `master` folder next to the script.

Command line
------------
    python godigit_agency_to_config.py [--grid <workbook.xls>] [--password <pw>] [--from-date 15/10/2026 --to-date 31/03/2030] [--ref <old upload.csv>] [--out file.csv] [--pc-slab "> 5 Lacs"] [--no-prompt]
(anything left out - the workbook, the password, the dates, the earlier upload - is asked for; the private-car volume slab is the first of PC_VOLUME_SLABS the sheet has, --pc-slab names another)
"""
import argparse
import datetime as dt
import difflib
import getpass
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
INSURANCE_COMPANY = "GO DIGIT GENERAL INSURANCE LTD"
USER_ID = 2966
ROW_ID = 1                                       # the portal's export carries id = 1 on every row
PO_CUT = 7.0                                     # po rate = pi rate - PO_CUT, never below 0
RATE_DECIMALS = 2
CC_OPEN_END = 99999
AGE_OPEN_END = 99
SC_RANGE = (0, 999)
TARIFF_FULL = 100.01                             # no discount band / a declined entry / SATP rows
MAX_NOTE_CHARS = 500
HEADER_SCAN_ROWS = 12

GROUP_PREFIX = "GO-DIGIT_OCT26_"                 # the month the portal's groups were created (like Liberty's APR26): change it when the master gets groups under a new prefix
CV_SHEET_WORDS = ("latest", "cv", "combined")    # the visible commercial-vehicle grid: a name with these words, else the sheet whose header looks like it
CV_REMARKS_SHEET_WORDS = ("cv", "remarks")
CV_MAPPING_SHEET_WORDS = ("latest", "cv", "rto", "mapping")
PAYOUT_MEASURE = "avg"                           # the user, 10 Nov 2026: where a table gives BOTH 'Max CD2' and 'Avg CD2' the payin is 'Avg CD2' (it holds the figures of the earlier grids). "max" = Max CD2; None = ask in every run.
                                                 # A table with ONE payout column uses it, whatever its heading (the commercial-vehicle grid has only 'Max CD2').

WRITE_SCHOOL_BUS = False                         # School Bus rows are not in the user's October upload and give two rates per card by premium volume (<= 3 L / > 3 L): listed in 'Not written'
STAFF_BUS_SC = (10.01, 999)                      # the staff bus table is written for MORE than 10 seats (the note 'up to 10-seater' has its own rates, see SEAT_LIMIT_NOTE)
SEAT_LIMIT_NOTE = re.compile(r"seating capacity up to (\d+)\s*-?\s*seater", re.I)
STAFF_BUS_FUELS = ["CNG", "Diesel", "LPG", "Petrol"]    # the sheet says 'Above Grid is applicable for Non-Electric Bus' (the October upload also had Electric rows)
NCB_BREAK_TNC = "Break in > 90 days"
HCV_BLOCKED_MAKES_GROUP = "GCV_4W_ALL_EX_VOLVO"  # 'Volvo, Scania to block' (CV Remarks) -> every HCV row uses the make group without Volvo

STANDING_NOTES = [                               # texts that need no action (the rule is already inside the grid's cells, or the portal handles it)
    "Short Term Policies - CD2 reduction",       # short-term policies are not uploaded
    "CD2 for Short-term policies will be 5% lesser",
    "Refer to the attached excel for RTO Cluster Definition",
    "Discount as per system",
    "System guidelines will be applicable",
    "Buses which are blocked in exception table",
    "Documents required",                        # what the customer must hand in, not a rate rule
    "Permit Copy",
    "Self-declaration from customer",
    "Contract Agreement copy",
    "permit copy will not be required",
    "vehicle invoice/ pre- invoice with confirmation of seating capacity",
    "Above Grid is applicable for Non-Electric Bus",   # applied: STAFF_BUS_FUELS has no Electric
]
STANDING_WHY = {                                 # why each standing note needs no action - shown in the review sheet 'Notes read', so no sentence of the remarks sheet is invisible
    "Short Term Policies - CD2 reduction": "short-term policies are not uploaded (standing decision of the earlier runs)",
    "CD2 for Short-term policies will be 5% lesser": "short-term policies are not uploaded (standing decision of the earlier runs)",
    "Refer to the attached excel for RTO Cluster Definition": "the RTO clusters are read from the workbook's mapping sheets",
    "Discount as per system": "a disclaimer: the discount is the system's",
    "System guidelines will be applicable": "a disclaimer: the system's own guidelines apply",
    "Buses which are blocked in exception table": "a decline the portal's own exception table handles",
    "Documents required": "what the customer must hand in, not a rate rule",
    "Permit Copy": "what the customer must hand in, not a rate rule",
    "Self-declaration from customer": "what the customer must hand in, not a rate rule",
    "Contract Agreement copy": "what the customer must hand in, not a rate rule",
    "permit copy will not be required": "a document rule, not a rate rule",
    "vehicle invoice/ pre- invoice with confirmation of seating capacity": "a document rule, not a rate rule",
    "Above Grid is applicable for Non-Electric Bus": "applied: the staff bus rows are written for the non-electric fuels only",
}
NOTES_READ = []                                  # the sentences of the remarks sheet / the CV sheet's notes and what became of each: the review sheet 'Notes read' (cleared by build)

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

# a row identical (key and payin) to a row of the earlier upload given with --ref keeps that row's from_date
KEEP_REF_DATES = True


OUTPUT_FOLDER = "godigit"            # the folder of this insurer under output\ (default_output)


# %% ---------------------------------------------------------------- SHARED CORE (grid_core)
# The question layer, the cell readers, ManualReview, the CSV writer, the masters ... are ONE copy, grid_core/engine.py (PLAN_90_AUTOMATION.md, section 11); install() executes it
# inside THIS module's namespace, so every name below behaves as when the block was pasted here. `python -I` leaves this script's folder off sys.path: it is put first by hand.
_core_dir = os.path.dirname(os.path.abspath(globals().get("__file__", "scripts")))   # a notebook cell has no __file__: the working folder then
if sys.path[:1] != [_core_dir]:
    sys.path.insert(0, _core_dir)
del _core_dir
import grid_core
grid_core.install(globals(), insurer="godigit", script="godigit")


# %% ---------------------------------------------------------------- READING THE WORKBOOK
class EmptySheet(GridError):
    """A sheet that cannot be used at all (no header, no rate rows): the caller leaves it out or asks."""


class PasswordNeeded(GridError):
    """The workbook is encrypted and no (or a wrong) password was given."""


def _text(v):
    return "" if v is None else str(v).replace("\xa0", " ").replace("​", "").strip()


def norm(v):
    """A cell as one line of text: no line breaks, no double spaces, no non-breaking spaces."""
    return re.sub(r"\s+", " ", _text(v)).strip()


def label_key(s):
    """A label without spaces, punctuation and capitals: 'NCB Status' and 'ncb  status' are the same."""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def num(v):
    """A cell as a float, or None when it is not a plain number ('D', blank, '#VALUE!')."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*%?\s*", _text(v))
    return float(m.group(1)) if m else None


def round_half_up(x, places=RATE_DECIMALS):
    q = 10 ** places
    return math.floor(float(x) * q + 0.5 + 1e-9) / q


def rnd(x):
    """a percent value from a cell: 0.07500000000000001 * 100 -> 7.5"""
    return round(float(x) + 1e-9, 4)


# ---- the workbook as plain values (the same for .xlsx and the old .xls)
class Sheet:
    """One worksheet as plain values: rows[r][c] (0-based) and whether the sheet is visible (hidden sheets are older versions or helpers)."""

    def __init__(self, name, rows, visible=True, whole_pct=None):
        self.name, self.rows, self.visible = name, rows, visible
        self.whole_pct = whole_pct          # {(row, column) 1-based} of the cells formatted as a whole percent ('0%'); None = the formats are not known (an old .xls)

    def shows_whole(self, r, c):
        """True: the sheet SHOWS this cell as a whole percent ('0%': 0.499915 appears as 50%); False: it shows decimals ('0.00%': 0.675 appears as 67.50%); None: not known"""
        return None if self.whole_pct is None else (r, c) in self.whole_pct

    def cell(self, r, c):
        """1-based, like Excel"""
        try:
            return self.rows[r - 1][c - 1]
        except IndexError:
            return None


class Book:
    def __init__(self, sheets):
        self.sheets = list(sheets)

    @property
    def sheetnames(self):
        return [s.name for s in self.sheets]

    def __getitem__(self, name):
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(name)


NEED_LIBS = ("a password-protected workbook needs the small package msoffcrypto-tool (a genuine old .xls would also need xlrd): in the grid_tools folder run  "
             ".venv\\Scripts\\python.exe -m pip install msoffcrypto-tool  (or save the workbook as .xlsx without the password and use that)")


def _sniff(data):
    if data[:4] == b"PK\x03\x04":
        return "zip"
    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "ole"
    return "unknown"


def _decrypt(data, password):
    """The decrypted bytes of an encrypted workbook (needs msoffcrypto-tool)."""
    try:
        import msoffcrypto
    except ImportError:
        raise GridError(NEED_LIBS)
    if not password:
        raise PasswordNeeded("the workbook is password protected")
    try:
        f = msoffcrypto.OfficeFile(io.BytesIO(data))
        f.load_key(password=password)
        out = io.BytesIO()
        f.decrypt(out)
    except Exception as e:
        if "password" in str(e).lower() or "key" in type(e).__name__.lower() or "verif" in str(e).lower():
            raise PasswordNeeded("the password does not open the workbook")
        raise
    return out.getvalue()


def _book_openpyxl(data):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)

    def whole(ws):
        if ws.sheet_state != "visible":
            return set()
        return {(c.row, c.column) for row in ws.iter_rows() for c in row if isinstance(c.value, (int, float)) and c.number_format in ("0%", "0 %")}
    return Book(Sheet(ws.title, [list(r) for r in ws.iter_rows(values_only=True)], ws.sheet_state == "visible", whole(ws)) for ws in wb.worksheets)


def _book_xlrd(data):
    import xlrd
    wb = xlrd.open_workbook(file_contents=data)
    sheets = []
    for i in range(wb.nsheets):
        sh = wb.sheet_by_index(i)
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                t = cell.ctype
                if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    v = None
                elif t == xlrd.XL_CELL_BOOLEAN:
                    v = bool(cell.value)
                elif t == xlrd.XL_CELL_ERROR:
                    v = xlrd.error_text_from_code.get(cell.value, "#ERR")
                else:
                    v = cell.value
                row.append(v)
            rows.append(row)
        sheets.append(Sheet(sh.name, rows, sh.visibility == 0))
    return Book(sheets)


def book_from_bytes(data, password=None):
    """A workbook from its bytes.  An .xlsx is a zip.  An OLE container is either an ENCRYPTED workbook (the file this script is made for is called .xls but is an encrypted .xlsx: it holds the streams
    EncryptionInfo / EncryptedPackage) - decrypted with msoffcrypto-tool and read as the .xlsx it is - or a genuine old .xls, read with xlrd."""
    kind = _sniff(data)
    if kind == "zip":
        return _book_openpyxl(data)
    if kind != "ole":
        raise GridError("this does not look like an Excel workbook (.xlsx or .xls)")
    try:
        import msoffcrypto
    except ImportError:
        msoffcrypto = None
    if msoffcrypto is not None:
        try:
            encrypted = bool(msoffcrypto.OfficeFile(io.BytesIO(data)).is_encrypted())
        except Exception:
            encrypted = False
        if encrypted:
            return book_from_bytes(_decrypt(data, password), password)
    try:
        return _book_xlrd(data)
    except ImportError:
        raise GridError(NEED_LIBS)
    except Exception as e:
        if msoffcrypto is None:
            raise GridError(f"{NEED_LIBS} ({type(e).__name__}: {e})")
        raise


def read_workbook(path, password=None):
    """Open a workbook (values only). An encrypted file needs the password (and the package msoffcrypto-tool)."""
    with open(path, "rb") as fh:
        data = fh.read()
    return book_from_bytes(data, password)


def make_opener(ask, password=None):
    """The function open_file() calls: it asks for the password (hidden typing) when the workbook is protected and none, or a wrong one, was given."""
    state = {"pw": password or os.environ.get("GRID_PASSWORD") or None}

    def opener(path):
        for attempt in range(3):
            try:
                return read_workbook(path, state["pw"])
            except PasswordNeeded as e:
                if not ask.interactive:
                    raise GridError(f"{e} - give it with --password <pw> (or set the environment variable GRID_PASSWORD)")
                try:
                    state["pw"] = getpass.getpass(f"{e}. Password (typing is hidden; q = stop): ")
                except (EOFError, KeyboardInterrupt):
                    raise GridError("stopped by you - no password given")
                if state["pw"].strip().lower() == "q":
                    raise GridError("stopped by you - no password given")
        raise GridError("the password was wrong three times")
    return opener


# ---- finding the sheets and the columns
def visible_sheets(book):
    return [s for s in book.sheets if s.visible]


def find_sheet(book, words, header_keys, what, ask, optional=False, skip=()):
    """The visible sheet whose name has all `words` (letters/digits only, capitals ignored); failing that the visible sheet whose header row has all `header_keys`; several = ask."""
    names = [s for s in visible_sheets(book) if s.name not in skip]
    hit = [s for s in names if all(w in label_key(s.name) for w in words)]
    if not hit and header_keys:
        hit = [s for s in names if find_header_row(s, header_keys)]
    if len(hit) == 1:
        return hit[0]
    if not hit:
        if optional:
            return None
        raise GridError(f"{what}: no visible sheet has a name with {', '.join(words)}"
                        f"{' or a header with ' + ', '.join(header_keys) if header_keys else ''} (visible sheets: {[s.name for s in visible_sheets(book)]})")
    pick = ask.choose(f"{what}: more than one sheet fits", [(s.name, s.name) for s in hit], question=f"More than one visible sheet looks like {what}. Which one is this month's?", short=what)
    return book[pick]


def find_header_row(sheet, keys, scan=HEADER_SCAN_ROWS):
    """1-based number of the first row (within `scan` rows) whose cells contain every label key in `keys`, else None"""
    for r in range(1, min(scan, len(sheet.rows)) + 1):
        have = {label_key(v) for v in sheet.rows[r - 1] if v is not None}
        if all(k in have for k in keys):
            return r
    return None


# ---- finding a table and its columns by what the headers SAY - never by a sheet's name or by counting cells from a header (the user, 10 Nov 2026).
# Go Digit renamed every sheet of the November workbook, put a new 'Avg CD2' column in front of 'Max CD2' and redesigned the car sheets: a reader that takes "the 5th cell after Cluster" read the wrong
# column without a word.  A table is described by a Spec: its fields, and for each field the headers it may carry (an alias is compared by its label key, exactly, or is a compiled pattern matched
# against the label key; a typo of an alias of 6+ letters is read as the alias and the log says so).  The finder looks at every VISIBLE sheet and takes the best header row; a sheet's NAME only
# breaks a tie.  A table that is not there, or is there twice, is never skipped in silence: it is asked about, or the run stops with what was expected and what the workbook has.
TABLE_SCAN_ROWS = 25                   # a table's header row is looked for in the first rows of a sheet (title rows and blank rows above it are fine)
FUZZY_HEADER = 0.88                    # similarity at which a header that is no alias of a field is read as a typo of one ('Segement' -> Segment, 'Volumn Slab' -> Volume Slab)
PAYOUT_HEAD = re.compile(r"^(max|avg|average)?cd2$")      # the headers of a payout column: 'CD2', 'Max CD2' (also 'MaxCD2'), 'Avg CD2'
MISSING_TABLES = "ask"                 # a table that is not in the workbook: "ask" = stop with what was expected / found unless the person says to write the file without it; "skip" = warn and go on (tests)
KNOWN_PAYOUT_LABELS = ("cd2", "maxcd2")  # the payout headers the accepted uploads were built from (October 2026: 'CD2'; the November commercial-vehicle grid says 'Max CD2'); any other label is reported


def header_hit(cell, aliases, typo=False):
    """True when a header cell says one of the aliases (same label key, or a pattern matching it); with typo=True also a near-miss of an alias of 6+ letters"""
    k = label_key(cell)
    if not k:
        return False
    for a in aliases:
        if hasattr(a, "match"):
            if a.match(k):
                return True
        elif k == label_key(a):
            return True
    if typo and len(k) >= 6:
        return any(not hasattr(a, "match") and len(label_key(a)) >= 6 and difflib.SequenceMatcher(None, k, label_key(a)).ratio() >= FUZZY_HEADER for a in aliases)
    return False


class Spec:
    """What a table says about itself.  fields = {field: [alias, ...]}; required = the fields its header row must say; forbid = fields that make a sheet ANOTHER table; many = fields that may sit
    in several columns (blocks side by side, Max / Avg payouts); show = {field: the header as the grid writes it} for the messages; usual = the sheet's name last month (a tie-breaker, and said when
    the table is found under another name)."""

    def __init__(self, what, usual, fields, required, forbid=(), many=(), show=None):
        self.what, self.usual, self.fields = what, usual, fields
        self.required, self.forbid, self.many = tuple(required), tuple(forbid), tuple(many)
        self.show = {f: (show or {}).get(f) or next((a for a in aliases if isinstance(a, str)), f) for f, aliases in fields.items()}


class Hit:
    """A table found on a sheet: its header row (1-based) and, for every field, the columns (0-based, left to right) whose header says it"""

    def __init__(self, sheet, hr, cols, typos=()):
        self.sheet, self.hr, self.cols, self.typos = sheet, hr, cols, list(typos)

    @property
    def head(self):
        return self.sheet.rows[self.hr - 1]

    def first(self, field):
        c = self.cols.get(field)
        return c[0] if c else None

    def within(self, field, lo, hi):
        """the columns of a field inside [lo, hi)"""
        return [c for c in self.cols.get(field, []) if lo <= c < hi]

    def ncols(self):
        return max([len(r) for r in self.sheet.rows[:80]] + [len(self.head)])

    def label(self, c):
        return norm(self.head[c]) if c < len(self.head) else ""


def cell_at(raw, c):
    return raw[c] if c is not None and 0 <= c < len(raw) else None


def col_name(c):
    """0-based column -> Excel letters"""
    s, c = "", c + 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def scan_header_rows(sheet, spec):
    """The best header row of a sheet for a spec: (row number 1-based, {field: [columns]}, [(typo, field)]), or None.  Every required field must be said, no forbidden one; the row that says
    most fields wins, the upper one when two say the same."""
    best = None
    for r in range(1, min(TABLE_SCAN_ROWS, len(sheet.rows)) + 1):
        row = sheet.rows[r - 1]
        cols, typos, taken = {}, [], set()
        for typo in (False, True):                       # exact labels first; a near-miss is read only for a header nothing else claimed
            for c, v in enumerate(row):
                if c in taken or not label_key(v):
                    continue
                for field, aliases in spec.fields.items():
                    if field in cols and field not in spec.many:
                        continue
                    if header_hit(v, aliases, typo):
                        cols.setdefault(field, []).append(c)
                        taken.add(c)
                        if typo:
                            typos.append((norm(v), field))
                        break
        for f in cols:
            cols[f].sort()
        if all(f in cols for f in spec.required) and not any(f in cols for f in spec.forbid):
            if best is None or len(cols) > len(best[1]):
                best = (r, cols, typos)
    return best


def name_ratio(a, b):
    a, b = label_key(a), label_key(b)
    return difflib.SequenceMatcher(None, a, b).ratio() if a and b else 0.0


def expected_found(book, spec):
    """The message of a table that is not there: what was expected, the closest sheet and what it lacks, the sheets there are"""
    need = ", ".join(spec.show[f] for f in spec.required)
    seen = None
    for s in visible_sheets(book):
        for r in range(1, min(TABLE_SCAN_ROWS, len(s.rows)) + 1):
            said = [f for f, al in spec.fields.items() if any(header_hit(v, al, True) for v in s.rows[r - 1] if v is not None)]
            named = [f for f in said if any(isinstance(a, str) for a in spec.fields[f])]            # a sheet that only has a 'CD2' somewhere is no near miss
            if len(named) >= 2 and (seen is None or len(named) > seen[3]):
                seen = (s, r, said, len(named))
    near = ""
    if seen:
        s, r, said, _ = seen
        lacks = [spec.show[f] for f in spec.required if f not in said]
        other = [spec.show[f] for f in spec.forbid if f in said]
        near = (f" The closest sheet is '{s.name}' (row {r} says {', '.join(spec.show[f] for f in said)}"
                + (f"; it lacks {', '.join(lacks)}" if lacks else "") + (f"; it also has {', '.join(other)}, which belongs to another table" if other else "") + ").")
    return (f"{spec.what}: expected a header row that says {need} in the first {TABLE_SCAN_ROWS} rows of a visible sheet - no visible sheet has one.{near} "
            f"Visible sheets: {[s.name for s in visible_sheets(book)]}")


def find_table(book, spec, ask, warnings=None, log=say, optional=False, skip=()):
    """The Hit of the visible sheet that holds the table (None when optional and absent; otherwise GridError with what was expected and what was found).  The sheet that says most of the
    table's fields wins, then the one whose name is closest to last month's; two equally good sheets are asked about.  A table found under another name is said on the log and in the warnings."""
    hits = []
    for s in visible_sheets(book):
        if s.name in skip:
            continue
        got = scan_header_rows(s, spec)
        if got:
            hits.append(Hit(s, got[0], got[1], got[2]))
    if not hits:
        if optional:
            return None
        raise GridError(expected_found(book, spec))
    hits.sort(key=lambda h: (-len(h.cols), -name_ratio(h.sheet.name, spec.usual)))
    top = hits[0]
    tie = [h for h in hits if len(h.cols) == len(top.cols) and abs(name_ratio(h.sheet.name, spec.usual) - name_ratio(top.sheet.name, spec.usual)) < 0.05]
    if len(tie) > 1:
        pick = ask.choose(f"{spec.what}: more than one sheet fits", [(h.sheet.name, h.sheet.name) for h in tie],
                          question=f"More than one visible sheet looks like {spec.what}. Which one is this month's?", short=spec.what)
        top = next(h for h in tie if h.sheet.name == pick)
    notes = []
    if label_key(top.sheet.name) != label_key(spec.usual):
        notes.append(f"{spec.what}: found by its column headers on sheet '{top.sheet.name}' (header on row {top.hr}); last month's sheet was called '{spec.usual}'")
    notes += [f"{spec.what}: the header '{typo}' on sheet '{top.sheet.name}' is read as '{spec.show[field]}' (a typo?)" for typo, field in top.typos]
    for msg in notes:
        log("  " + msg)
        if warnings is not None:
            warnings.append(msg)
    return top


def table_missing(book, spec, ask, ctx, lost):
    """A table the workbook does not have is a structural break, not a detail: the run stops with what was expected and what was found, unless the person says to write the file without it
    (`lost` = what the upload then lacks).  MISSING_TABLES = "skip" only warns (the tests build small workbooks without the optional sheets)."""
    msg = expected_found(book, spec)
    if MISSING_TABLES != "skip":
        go = ask.choose(msg, [("Stop - look at the workbook first", False), (f"Write the file without it ({lost})", True)], question=f"{msg} What should I do?",
                        short=f"{spec.what} not found", memo=("missing table", spec.what))
        if not go:
            raise GridError(f"stopped by you - {spec.what} was not found")
    ctx.warnings.append(f"NOT FOUND - {msg} {lost[:1].upper() + lost[1:]}.")


def title_texts(sheet, hr, c):
    """The titles above column c of a header row, nearest row first: in each row the nearest non-empty cell at or to the left of c (a title spans the columns to its right) -> [(row, column, text)]"""
    out = []
    for r in range(hr - 1, 0, -1):
        row = sheet.rows[r - 1]
        for cc in range(min(c, len(row) - 1), -1, -1):
            t = norm(row[cc])
            if t:
                out.append((r, cc, t))
                break
    return out


def window_titles(sheet, hr, lo, hi):
    """The titles above the columns lo..hi (inclusive) of a header row, nearest row first: the first non-empty cell of each row inside that window -> [text]"""
    out = []
    for r in range(hr - 1, 0, -1):
        row = sheet.rows[r - 1]
        for cc in range(lo, min(hi, len(row) - 1) + 1):
            t = norm(row[cc])
            if t:
                out.append(t)
                break
    return out


def classify_title(text):
    """What a title above payout columns says: ('section', 'comp' | 'satp') for '1+1' / 'Comp' / 'Comprehensive' / 'SATP' / 'Third Party', ('cpa', 'with' | 'without') for 'With CPA' / 'Without CPA'"""
    k = label_key(text)
    if "cpa" in k:
        return "cpa", ("without" if k.startswith(("without", "wo")) else "with")
    if "satp" in k or "thirdparty" in k or k in ("tp", "stp", "aotp"):
        return "section", "satp"
    if k == "11" or k.startswith("comp"):
        return "section", "comp"
    return None, None


def measure_of(label):
    k = label_key(label)
    return "max" if k.startswith("max") else "avg" if k.startswith(("avg", "average")) else "plain"


def choose_payout(ask, where, cands):
    """The payout column of one table / section.  cands = [(column, header)] of the payout columns that belong together.  One candidate: it.  A 'Max CD2' AND an 'Avg CD2' (the November grid
    has both in the two-wheeler and car third-party tables): the person says which one is the payin - asked ONCE per run and never guessed, because both are plausible and last month's number sits
    in 'Avg CD2' while 'Max CD2' is the higher figure.  -> (column, header)"""
    if len(cands) == 1:
        return cands[0]
    kinds = {}
    for c, lab in cands:
        kinds.setdefault(measure_of(lab), []).append((c, lab))
    dup = [k for k, v in kinds.items() if len(v) > 1]
    if dup:
        raise GridError(f"{where}: expected one payout column per measure; found {len(kinds[dup[0]])} columns headed {[lab for _, lab in kinds[dup[0]]]}")
    names = {"max": "Max CD2", "avg": "Avg CD2", "plain": "CD2"}
    order = [m for m in ("max", "avg", "plain") if m in kinds]
    remembered = ask.memory.get("payout measure")
    if remembered is not None and remembered not in kinds:
        raise GridError(f"{where}: you chose the '{names[remembered]}' column for the payout, but this table has only {[lab for _, lab in cands]}")
    if remembered is None and PAYOUT_MEASURE in kinds:               # the user's standing answer (10 Nov 2026): applied without asking, said once in the decisions of the run
        if not ask.memory.get("payout rule said"):
            ask.decide(f"payout column: '{names[PAYOUT_MEASURE]}' wherever a table gives both Max CD2 and Avg CD2 (your answer of 10 Nov 2026, PAYOUT_MEASURE in the script's settings)")
            ask.memory["payout rule said"] = True
        return kinds[PAYOUT_MEASURE][0]
    pick = remembered or ask.choose(
        "the grid has two payout columns, 'Max CD2' and 'Avg CD2' (earlier grids had one, 'CD2'): which one is the payin?",
        [(f"{names[m]} - the column headed '{kinds[m][0][1]}'", m) for m in order],
        question=("Go Digit's two-wheeler and private-car third-party tables give TWO payout columns, 'Max CD2' and 'Avg CD2' (the commercial-vehicle grid has only 'Max CD2'). "
                  "The grids before November 2026 had one column, and its figures are the ones the November grid keeps under 'Avg CD2'; 'Max CD2' is the higher figure. Which column is the payin you want in the upload?"),
        short="payout column (Max CD2 or Avg CD2)", memo="payout measure")
    ask.memory["payout measure"] = pick
    return kinds[pick][0]


def unread_headers(hit, used, lo=0, hi=None, ignore=()):
    """The header cells of a table that no rule read: [(column, text)].  Long texts are notes, not headers; `ignore` = patterns for columns this script leaves out on purpose."""
    out = []
    for c in range(lo, hi if hi is not None else len(hit.head)):
        t = hit.label(c)
        if not t or c in used or len(t) > 40:
            continue
        if any(header_hit(t, [p]) for p in ignore):
            continue
        out.append((c, t))
    return out


READ_COLUMNS = {}         # sheet name -> the columns some reader of this run used (filled by warn_unread; cleared by build)
LEFT_OUT = {}             # sheet name -> {column: header} of the columns this script leaves out on purpose (the `ignore` patterns of warn_unread)
WARNED_COLUMNS = {}       # sheet name -> {column: header} of the columns warn_unread already named in a warning
SHEET_ROLES = {}          # sheet name -> 'mapping' | 'remarks': the sheets read for what they are (the RTO codes of a cluster, the notes)
UNREAD_PARTS = []         # what nothing read, as dicts (sheet, where, holds, cells, status, why): the review sheet 'Unread parts' and the run's warnings
LEFT_OUT_REASONS = [      # (pattern on the label key of a header, why this script leaves the column out)
    (re.compile(r"^mincd1$"), "the lowest discount of the band (negative = a loading): your October upload has tariff_min 0 on every two-wheeler SAOD row (380 rows) although that grid had Min CD1 values too, so the band starts at 0"),
    (re.compile(r"^max\d+(st|nd|rd|th)?year"), "a SAOD policy is one year: only the 'Max 1 year SAOD CD2' payout is written"),
]


def warn_unread(hit, used, warnings, lo=0, hi=None, ignore=()):
    """A column nobody reads is a column nobody noticed: say it (a new column is often a new rule).  Also remembers which columns were used / left out on purpose / named, for audit_unread."""
    name = hit.sheet.name
    READ_COLUMNS.setdefault(name, set()).update(used)
    for c in range(lo, hi if hi is not None else len(hit.head)):
        t = hit.label(c)
        if t and c not in used and any(header_hit(t, [p]) for p in ignore):
            LEFT_OUT.setdefault(name, {})[c] = t
    left = unread_headers(hit, used, lo, hi, ignore)
    if left:
        WARNED_COLUMNS.setdefault(name, {}).update({c: t for c, t in left})
        warnings.append(f"sheet '{hit.sheet.name}': the column(s) {', '.join(repr(t) + ' (' + col_name(c) + ')' for c, t in left)} are not read by this script - check what they mean before you use the upload")


def _column_cells(sheet, c):
    return [(r, row[c]) for r, row in enumerate(sheet.rows, 1) if c < len(row) and row[c] is not None and norm(row[c]) != ""]


def _is_key_column(cells):
    """a column nobody labelled whose cells are all different texts ('AndamanBAJAJ3-7 KW'): a helper key the sheet's author concatenated, no data"""
    if len(cells) < 20 or not all(isinstance(v, str) for _, v in cells):
        return False
    texts = [norm(v) for _, v in cells]
    return len(set(texts)) == len(texts) and sorted(len(t) for t in texts)[len(texts) // 2] >= 8


def _describe(sheet, cols):
    """(the header-like texts at the top, the long texts) of some columns: what the person reading the review sheet needs to recognise the part"""
    top, notes = [], []
    cols = [c for c in cols if not _is_key_column(_column_cells(sheet, c))]
    for r, row in enumerate(sheet.rows[:8], 1):                                   # the first rows across the columns: the titles and the header row, not the first column's data
        for c in cols:
            v = row[c] if c < len(row) else None
            t = norm(v)
            if isinstance(v, str) and t and len(t) < 25 and t not in top and len(top) < 10:
                top.append(t[:48])
    for c in cols:
        for r, v in _column_cells(sheet, c):
            t = norm(v)
            if isinstance(v, str) and len(t) >= 25 and len(notes) < 4 and t not in notes:
                notes.append(t[:160])
    return top, notes


def audit_unread(book, warnings):
    """Everything in the visible sheets that no reader used (the user, 18 Nov 2026: conditions 'not applied and not mentioned anywhere'): a whole sheet no table was found on, columns beside or beyond a table that was
    read (the car sheet's new-business blocks), columns left out on purpose.  Mapping sheets and the remarks sheet are read for what they are.  -> UNREAD_PARTS + one warning per unread sheet / block."""
    UNREAD_PARTS.clear()
    for s in visible_sheets(book):
        if SHEET_ROLES.get(s.name):
            continue
        n_all = sum(1 for row in s.rows for v in row if v is not None and norm(v) != "")
        if not n_all:
            continue
        ncols = max((len(r) for r in s.rows), default=0)
        used = READ_COLUMNS.get(s.name)
        if used is None:
            top, notes = _describe(s, range(ncols))
            what = "; ".join(top[:10] + ([f"text: {n}" for n in notes[:2]] if notes else []))
            UNREAD_PARTS.append(dict(sheet=s.name, where="the whole sheet", holds=what, cells=n_all, status="NOT READ", why="no table of this script was found on this sheet: nothing from it is in the upload"))
            warnings.append(f"sheet '{s.name}' ({n_all:,} filled cells; it says {what[:160]}) is not read by this script: nothing from it is in the upload")
            continue
        left, skip = LEFT_OUT.get(s.name, {}), WARNED_COLUMNS.get(s.name, {})
        for c, t in sorted(left.items()):                                            # columns this script leaves out on purpose: listed with the reason, no warning
            if c not in used and _column_cells(s, c):
                why = next((w for p, w in LEFT_OUT_REASONS if p.match(label_key(t))), "left out on purpose")
                UNREAD_PARTS.append(dict(sheet=s.name, where=f"column {col_name(c)}", holds=t, cells=len(_column_cells(s, c)), status="left out on purpose", why=why))
        for c in sorted(skip):                                                       # columns warn_unread named already: in the review sheet too (the warning is not repeated)
            if c not in used and _column_cells(s, c):
                top, notes = _describe(s, [c])
                UNREAD_PARTS.append(dict(sheet=s.name, where=f"column {col_name(c)}", holds="; ".join([skip[c]] + [t for t in top[:3] if t != skip[c]]), cells=len(_column_cells(s, c)), status="NOT READ",
                                         why="a column of the table that was read, named in the run's warnings: nothing from it is in the upload"))
        cand = []
        for c in range(ncols):
            cells = _column_cells(s, c)
            if not cells or c in used or c in skip or c in left or _is_key_column(cells):
                continue
            cand.append(c)
        runs = []
        for c in cand:
            if runs and c == runs[-1][-1] + 1:
                runs[-1].append(c)
            else:
                runs.append([c])
        for cols in runs:
            top, notes = _describe(s, cols)
            where = f"column {col_name(cols[0])}" if len(cols) == 1 else f"columns {col_name(cols[0])}:{col_name(cols[-1])}"
            what = "; ".join(top[:10] + [f"text: {n}" for n in notes[:3]])
            n = sum(len(_column_cells(s, c)) for c in cols)
            UNREAD_PARTS.append(dict(sheet=s.name, where=where, holds=what, cells=n, status="NOT READ", why="beside or beyond the table that was read: nothing from it is in the upload"))
            warnings.append(f"sheet '{s.name}': {where} ({n:,} filled cells; they say {what[:200]}) are not read by this script: nothing from them is in the upload")


def block_ranges(hit, anchors):
    """{anchor column: (first, end)}: a table with ONE anchor header ('Cluster') owns the whole row, whatever order its columns are in; with several side by side, each owns the columns from its anchor
    to the next anchor"""
    anchors = sorted(anchors)
    if len(anchors) == 1:
        return {anchors[0]: (0, max(hit.ncols(), anchors[0] + 1))}
    return {s: (s, anchors[i + 1] if i + 1 < len(anchors) else max(hit.ncols(), s + 1)) for i, s in enumerate(anchors)}


class WorkingCol:
    """The person's RTO working list in one table of a sheet (the user, 31 Oct 2026): the column headed RTO (WORKING_HEADERS) of the table.  A sheet with one cluster column: the nearest RTO
    column (its right-hand side first).  A sheet with several side-by-side blocks (`starts` = their cluster columns): the first RTO column at or to the right of this block's cluster column and
    before the next block, so each block has its own at its right edge.  `span` = how many columns the block's own fields cover (the 1+5 and the private-car TP tables): an RTO column between
    its first and last field would sit in a column the table uses, so it is not used and a warning says to put it to the right of the table.  `name(raw, r)` = the name of a grid row ('' = none:
    the master lookup is used); the rows are counted for the run line and `done()` hands the count to working_table."""

    def __init__(self, sheet, cluster_col, part="", starts=(), span=0, warnings=None, scan=HEADER_SCAN_ROWS):
        self.sheet, self.part = sheet, part
        starts = sorted(set(starts) | {cluster_col})
        nxt = next((x for x in starts if x > cluster_col), None)
        found = []
        for r in range(1, min(max(scan, HEADER_SCAN_ROWS), len(sheet.rows)) + 1):
            for c, v in enumerate(sheet.rows[r - 1]):
                if v is not None and working_header(v):
                    if len(starts) > 1 and not (c >= cluster_col and (nxt is None or c < nxt)):
                        continue
                    found.append((abs(c - cluster_col), 0 if c > cluster_col else 1, r, c))
        best = min(found) if found else None
        if best and span and cluster_col < best[3] < cluster_col + span:
            if warnings is not None:
                warnings.append(f"sheet '{sheet.name}': the RTO column {norm(sheet.rows[best[2] - 1][best[3]])!r} sits inside the columns of a table block (between its 'Cluster' column and its last column, so it "
                                f"would take the place of one of the table's own columns) - it is not used: put it to the right of the table (after its last column) and run again")
            best = None
        self.col = best[3] if best else None
        self.header = norm(sheet.rows[best[2] - 1][best[3]]) if best else None
        self.with_value, self.blank = 0, []

    def name(self, raw, r):
        if self.col is None:
            return ""
        v = working_value(raw[self.col]) if self.col < len(raw) else ""
        if v:
            self.with_value += 1
        else:
            self.blank.append(r)
        return v

    def done(self):
        working_table(self.sheet.name + (f" ({self.part})" if self.part else ""), self.header, self.with_value, self.blank)


AGE_LABELS = ["new", "1yr", "2yr", "3yr", "4yr", "5yr", "610yr", "11yr"]
AGES = [("New", 0, 1), ("1 Yr", 1, 2), ("2 Yr", 2, 3), ("3 Yr", 3, 4), ("4 Yr", 4, 5), ("5 Yr", 5, 6), ("6-10 Yr", 6, 10.01), ("11+ Yr", 10.01, AGE_OPEN_END)]


class CvRow:
    """one row of the commercial-vehicle grid"""
    __slots__ = ("r", "seg", "body_seg", "body", "cluster", "state", "make", "cd1", "comp", "satp", "rto")


SPEC_CV = Spec("the commercial-vehicle grid", "LATEST CV COMBINED GRID",
               fields=dict(seg=["Cluster segment"], body_seg=["Segment"], body=["Body Type", "Body"], cluster=["RTO Cluster"], state=["State"],
                           make=["Make / Variant", "Make", "Variant"], cd1=[re.compile(r"^cd1")]),
               required=("seg", "cluster"), show=dict(cd1="CD1 (OD-disc)"))


def age_group_kind(sheet, hr, cols):
    """('comp' | 'satp' | None, the payout header or '') of a group of age columns, from the titles written above them: 'COMPREHENSIVE ...' / 'Third Party/SATP ...' and 'CD2' / 'Max CD2'"""
    kind, measure = None, ""
    for t in window_titles(sheet, hr, cols[0], cols[-1]):
        what, val = classify_title(t)
        if what == "section" and kind is None:
            kind = val
        if not measure and PAYOUT_HEAD.match(label_key(t)):
            measure = t
    return kind, measure


def read_cv_grid(book, ask, log=say, warnings=None):
    """-> (CvRow list, note texts, the sheet).  The sheet and its columns are found by their header text, never by the sheet's name or a column's place; the comprehensive and the third-party group of age
    columns by the titles above them (the order is only assumed when there are none)."""
    warnings = warnings if warnings is not None else []
    hit = find_table(book, SPEC_CV, ask, warnings, log)
    sheet, hr, head = hit.sheet, hit.hr, hit.head
    col = {f: c[0] for f, c in hit.cols.items()}
    missing = [f for f in ("seg", "body_seg", "body", "cluster", "make", "cd1") if f not in col]
    if missing:
        raise GridError(f"sheet '{sheet.name}': the header row {hr} has no column for {', '.join(SPEC_CV.show[f] for f in missing)} (the row says {[norm(v) for v in head if norm(v)][:10]})")
    ages = [c for c, v in enumerate(head) if label_key(v) in AGE_LABELS]
    labels = [label_key(head[c]) for c in ages]
    if labels != AGE_LABELS + AGE_LABELS:
        raise GridError(f"sheet '{sheet.name}': the age columns are not New, 1 Yr, 2 Yr, 3 Yr, 4 Yr, 5 Yr, 6-10 Yr, 11+ Yr twice (comprehensive, then third-party); "
                        f"found {[norm(head[c]) for c in ages]} - the age bands of this script need a look")
    comp_cols, satp_cols = ages[:8], ages[8:]
    (k1, m1), (k2, m2) = age_group_kind(sheet, hr, comp_cols), age_group_kind(sheet, hr, satp_cols)
    if k1 and k1 == k2:
        raise GridError(f"sheet '{sheet.name}': expected one comprehensive and one third-party group of age columns; the titles above both groups say '{k1}' - the age columns need a look")
    if k1 == "satp" or k2 == "comp":
        comp_cols, satp_cols = satp_cols, comp_cols
        warnings.append(f"sheet '{sheet.name}': the titles above the age columns put the third-party group first - the groups are read by their titles")
    named = sorted({m for m in (m1, m2) if m and label_key(m) != "cd2"})
    if named:
        warnings.append(f"sheet '{sheet.name}': the payout columns are headed {', '.join(repr(m) for m in named)} (earlier grids said 'CD2'): the figures are read as they are"
                        + ("" if all(label_key(m) in KNOWN_PAYOUT_LABELS for m in named) else " - but this script was built for 'CD2' / 'Max CD2': check what the heading means") + " - compare them with last month's upload before you use the file")
    rows, notes = [], []
    wc = WorkingCol(sheet, col["cluster"], scan=hr)
    for r in range(hr + 1, len(sheet.rows) + 1):
        raw = sheet.rows[r - 1]
        get = lambda c: raw[c] if c < len(raw) else None
        if all(get(c) is None or norm(get(c)) == "" for c in range(len(raw))):
            continue
        seg, cluster = norm(get(col["seg"])), norm(get(col["cluster"]))
        if not seg or not cluster:
            notes.extend(norm(get(c)) for c in range(len(raw)) if len(norm(get(c))) >= 25)
            continue
        g = CvRow()
        g.r, g.seg, g.body_seg, g.body, g.cluster = r, seg, norm(get(col["body_seg"])), norm(get(col["body"])), cluster
        g.state, g.make, g.cd1 = norm(get(col["state"])) if "state" in col else "", norm(get(col["make"])), get(col["cd1"])
        g.comp, g.satp = [get(c) for c in comp_cols], [get(c) for c in satp_cols]
        g.rto = wc.name(raw, r)
        rows.append(g)
    wc.done()
    if not rows:
        raise GridError(f"sheet '{sheet.name}': no rate rows below the header")
    for r in range(1, hr):
        notes.extend(norm(v) for v in sheet.rows[r - 1] if len(norm(v)) >= 25 and "COMPREHENSIVE" not in norm(v).upper() and "THIRD-PARTY" not in norm(v).upper())
    warn_unread(hit, set(col.values()) | set(ages) | ({wc.col} if wc.col is not None else set()), warnings)
    log(f"Commercial-vehicle grid: sheet '{sheet.name}', {len(rows):,} rows")
    return rows, notes, sheet


REMARKS_HEAD = re.compile(r"^REMARKS FOR (.+)$", re.I)
AGE_PHRASE = re.compile(r"^(?:up\s*to\s*(?P<hi0>\d+)\s*months?|(?:(?P<y>\d+)\s*years?\s*)?(?P<m>\d+)\s*months?\s*onwards(?:\s*to\s*(?:(?P<y2>\d+)\s*years?\s*)?(?P<m2>\d+)\s*months?)?)$", re.I)


def find_remarks_sheet(book, ask):
    """The visible sheet that holds the 'REMARKS FOR ...' headings (the one with most of them; a tie goes to the name closest to 'CV Remarks'); failing that the sheet whose name has the words cv + remarks"""
    found = []
    for s in visible_sheets(book):
        n = sum(1 for row in s.rows for v in row if REMARKS_HEAD.match(norm(v)))
        if n:
            found.append((n, name_ratio(s.name, "CV Remarks"), s))
    if not found:
        return find_sheet(book, CV_REMARKS_SHEET_WORDS, (), "the CV remarks", ask, optional=True)
    found.sort(key=lambda x: (-x[0], -x[1]))
    tie = [x for x in found if x[0] == found[0][0] and abs(x[1] - found[0][1]) < 0.05]
    if len(tie) > 1:
        pick = ask.choose("the CV remarks: more than one sheet fits", [(x[2].name, x[2].name) for x in tie],
                          question="More than one visible sheet looks like the CV remarks. Which one is this month's?", short="the CV remarks")
        return book[pick]
    return found[0][2]


def read_cv_remarks(book, ask):
    """the text cells of the remarks sheet by section ('REMARKS FOR SCHOOL BUS / STAFF BUS / HCV'): {'schoolbus': [...], 'staffbus': [...], 'hcv': [...]} - {} when the sheet is not there.  The sheet is found by its
    'REMARKS FOR' headings, not by its name.  The table that defines the age bands ('System Age | Age Band': 'Up to 11 months', '12 months onwards to 1 year 11 months' ...) is not a note: its lines are
    returned apart, as '_age_table' = [(system age, phrase)], to be checked against this script's own bands (check_age_table)."""
    sh = find_remarks_sheet(book, ask)
    out, cur, age_lines = {}, "other", []
    if sh is None:
        return out
    SHEET_ROLES[sh.name] = "remarks"
    for row in sh.rows:
        for ci, v in enumerate(row):
            t = norm(v)
            m = REMARKS_HEAD.match(t)
            if m:
                cur = label_key(m.group(1))
            elif AGE_PHRASE.match(t):
                age_lines.append((norm(row[ci - 1]) if ci else "", t))
            elif len(t) >= 20:
                out.setdefault(cur, []).append(t)
    if age_lines:
        out["_age_table"] = age_lines
    return out


def age_phrase_years(text):
    """'Up to 11 months' -> (0, 1.0) ; '12 months onwards to 1 year 11 months' -> (1.0, 2.0) ; '10 years 12 months onwards' -> (11.0, None): the band in years, its upper end exclusive"""
    m = AGE_PHRASE.match(norm(text))
    if not m:
        return None
    if m.group("hi0") is not None:
        return 0.0, (int(m.group("hi0")) + 1) / 12
    lo = (int(m.group("y") or 0) * 12 + int(m.group("m"))) / 12
    hi = (int(m.group("y2") or 0) * 12 + int(m.group("m2")) + 1) / 12 if m.group("m2") is not None else None
    return lo, hi


def check_age_table(table, warnings, log=say):
    """The sheet's own definition of the age bands against this script's AGES (whole years: 10.01 means 'up to 10 years 11 months').  A band that differs is a warning - the rows would carry the wrong ages."""
    if not table:
        return
    bad, seen = [], 0
    for label, phrase in table:
        mine = next((a for a in AGES if label_key(a[0]) == label_key(label)), None)
        years = age_phrase_years(phrase)
        if mine is None or years is None:
            continue
        seen += 1
        lo, hi = years
        if math.ceil(mine[1] - 1e-9) != round(lo) or (hi is not None and math.ceil(mine[2] - 1e-9) != round(hi)):
            bad.append(f"'{label}' = {phrase!r} (years {lo:g} to {'open' if hi is None else format(hi, 'g')}) but this script writes {mine[1]:g} to {mine[2]:g}")
    if bad:
        warnings.append("the sheet's own age-band table differs from the age bands of this script: " + "; ".join(bad) + " - the age ranges of the rows need a look")
    elif seen:
        log(f"  age bands: the sheet's own table ({seen} bands) agrees with the bands of this script")


HCV_NOTE_BLOCK = re.compile(r"\b(volvo|scania)\b.*\bblock", re.I | re.S)
HCV_NOTE_CD1 = re.compile(r"only for\s+([a-z/\- ]+?)\s*:\s*([a-z ,&/]+?)\s+to operate at\s+(\d+(?:\.\d+)?)\s*%\s*CD1", re.I)


def read_hcv_rule(remarks):
    """The CV Remarks note  'Volvo, Scania to block. Only for Non-Dumper/Tipper: Diamler, Bharat Benz and Mahindra to operate at 70% CD1'
    -> dict(blocked=True/False, cap=70.0 or None, body='non-dumper/tipper')."""
    out = dict(blocked=False, cap=None, body=None)
    for t in remarks:
        if HCV_NOTE_BLOCK.search(t):
            out["blocked"] = True
        m = HCV_NOTE_CD1.search(t.replace("\n", " "))
        if m:
            out["body"], out["cap"] = label_key(m.group(1)), float(m.group(3))
    return out


def read_cv_mapping(book, ask):
    """RTO codes of every (cluster segment, cluster) of the CV RTO mapping sheet -> {(segment, cluster upper): [codes]}.  Only used to say which RTOs a missing group would hold.  The sheet is found by what
    it says (a column of RTO codes and a cluster per product), not by its name - see read_all_mappings."""
    return read_all_mappings(book, ask)


# ---- the cells of the grid: CD2 (the payout) and CD1 (the discount band it is valid for)
NUM = r"(\d+(?:\.\d+)?)"
PCT_RX = re.compile(rf"^{NUM}\s*%$")
PAIR_RX = re.compile(rf"^{NUM}\s*%\s*/\s*{NUM}\s*%$")
ADDON_RX = re.compile(r"^With\s*Addon:\s*([\d.%/\s]+?)\s*Without\s*Addon:\s*([\d.%/\s]+)$", re.I)
TATA_CELL_RX = re.compile(rf"^{NUM}\s*%\s*;\s*TATA\s*-?\s*(With\s*Addon:.+)$", re.I)
NCB_RX = re.compile(rf"^with NCB/break in > 90 days\s*:\s*{NUM}\s*%\s*,\s*without NCB\s*:\s*{NUM}\s*%$", re.I)
TATA_CLAUSE_RX = re.compile(r"[;,]\s*TATA age 0\s*-\s*(.+)$", re.I)


def pcts(s):
    return [rnd(x) for x in re.findall(r"\d+(?:\.\d+)?", s)]


def cd2(v):
    """a payout cell -> ('blank',) ('D',) ('err',) ('rate', [a, b?]) ('addon', with, without) ('tata', base, with, without) ('raw', text)"""
    if v is None:
        return ("blank",)
    if isinstance(v, bool):
        return ("raw", str(v))
    if isinstance(v, (int, float)):
        return ("rate", [rnd(v * 100)])
    t = norm(v)
    if t == "":
        return ("blank",)
    if t.upper() == "D":
        return ("D",)
    if t.startswith("#"):
        return ("err",)
    m = PCT_RX.match(t)
    if m:
        return ("rate", [rnd(m.group(1))])
    if re.fullmatch(r"0?\.\d+|0", t):                                         # '0.4' typed as text: the same fraction the number cells hold (0.4 = 40%); '40' / '1' / '1.5' are not guessed
        return ("rate", [rnd(float(t) * 100)])
    m = PAIR_RX.match(t)
    if m:
        return ("rate", [rnd(m.group(1)), rnd(m.group(2))])
    m = ADDON_RX.match(t)
    if m:
        return ("addon", pcts(m.group(1)), pcts(m.group(2)))
    m = TATA_CELL_RX.match(t)
    if m:
        a = ADDON_RX.match(m.group(2).strip())
        if a:
            return ("tata", rnd(m.group(1)), pcts(a.group(1)), pcts(a.group(2)))
    return ("raw", t)


def cap_value(s):
    """'D' | '85%' | '85%/90%' | '0-85%' -> ('D',) | ('cap', [85]) | ('cap', [85, 90]) ; anything else -> None"""
    t = norm(s).replace("–", "-").replace("—", "-")
    if t.upper() == "D":
        return ("D",)
    t = re.sub(r"^0\s*-\s*", "", t)
    m = re.fullmatch(rf"{NUM}\s*%?(?:\s*/\s*{NUM}\s*%?)?", t)
    if m:
        return ("cap", [rnd(m.group(1))] + ([rnd(m.group(2))] if m.group(2) else []))
    return None


def slot_of(s):
    """one age group's CD1 text -> ('cap', [..]) | ('D',) | ('addon', with_caps, without_caps) | ('ncb', yes_cap, no_cap) | ('band', low, high) | None"""
    t = norm(s).replace("–", "-").replace("—", "-")
    one = cap_value(t)
    if one:
        return one
    m = ADDON_RX.match(t)
    if m:
        return ("addon", pcts(m.group(1)), pcts(m.group(2)))
    m = NCB_RX.match(t)
    if m:
        return ("ncb", rnd(m.group(1)), rnd(m.group(2)))
    m = re.fullmatch(rf"{NUM}\s*%?\s*-\s*{NUM}\s*%?", t)                 # '65.01%-80%': a band with its own lower limit
    if m:
        return ("band", rnd(m.group(1)), rnd(m.group(2)))
    return None


# ---- CD1: the discount cap each age group's payout is valid for
# A CD1 text names, per age group, the highest OD discount at which the payout holds.  The grid writes it in many wordings, so this is a small grammar and not a list of known texts:
#   text   := cap                                   one cap for every age: '85%', '0-85%', 'D', '85%/90%', 'With Addon: 85/90%; Without Addon: 60%' (slot_of reads the plain ones)
#           | clause (separator clause)*            one clause per age group
#   clause := ages [separator] cap                  'new, 1 yr cd1 - 60%', '2-5yr: 70%', '0-5 Yr: 0-60%', 'Age 6+ 70%', 'New/1yr: D'
#           | cap 'for' ages                        '0-40% for age 6+ years'
#   ages   := age (separator age)*                  'New/1yr', 'new, 1-5yr'
# EVERY character of the text must belong to a token and every age must be settled, otherwise the text is NOT read (None) and emit_cv flags it: an unknown word, two groups that disagree
# about one age, a column split between two caps, a column the text leaves out although its payout cell HAS a payout, a repair the payout cells do not back - nothing is guessed.
CD1_AGE_TOP = 40                                                            # ages are whole years; 40 stands for 'and above'
CD1_COLUMN_AGES = [{0}, {1}, {2}, {3}, {4}, {5}, set(range(6, 11)), set(range(11, CD1_AGE_TOP + 1))]      # the ages of the eight age columns of the grid (AGES): New, 1 ... 5 Yr, 6-10 Yr, 11+ Yr
_CD1_NUM = r"\d+(?:\.\d+)?"
_CD1_UNIT = r"(?:yrs?|years?)"
CD1_CAPS = [                                                                # (kind, regex), tried in this order at the start of every token
    ("addon", re.compile(r"with\s*add-?on\s*:?\s*(?P<a>[\d.%/\s]+?)\s*[;|,]?\s*without\s*add-?on\s*:?\s*(?P<b>[\d.%/\s]+)", re.I)),
    ("ncb", re.compile(rf"with\s*ncb\s*/\s*break\s*in\s*>\s*90\s*days\s*:?\s*(?P<y>{_CD1_NUM})\s*%?\s*[,;|]?\s*without\s*ncb\s*:?\s*(?P<n>{_CD1_NUM})\s*%?", re.I)),
    ("band", re.compile(rf"(?P<lo>{_CD1_NUM})\s*%?\s*-\s*(?P<hi>{_CD1_NUM})\s*%", re.I)),
    ("pair", re.compile(rf"(?P<a>{_CD1_NUM})\s*%?\s*/\s*(?P<b>{_CD1_NUM})\s*%", re.I)),
    ("glued", re.compile(rf"(?P<a>{_CD1_NUM})\s*%\s*(?P<b>{_CD1_NUM})\s*%", re.I)),
    ("single", re.compile(rf"(?P<a>{_CD1_NUM})\s*%", re.I)),
    ("decline", re.compile(r"d\b", re.I)),
]
CD1_AGE_WORDS = [
    ("new", re.compile(r"(?:for\s+)?new\b", re.I)),
    ("range", re.compile(rf"(?:for\s+)?(?:age\s*)?(?P<lo>\d+)\s*-\s*(?P<hi>\d+)(?![\d.])(?!-\d)\s*(?:{_CD1_UNIT})?(?!\s*%)", re.I)),     # '1 - 0-60%' is the age 1, a dash and the cap 0-60%: never the range 1-0
    ("plus", re.compile(rf"(?:for\s+)?(?:age\s*)?(?:(?P<lo>\d+)\s*(?:{_CD1_UNIT})?\s*\+|>=\s*(?P<ge>\d+))\s*(?:{_CD1_UNIT})?", re.I)),
    ("exact", re.compile(rf"(?:for\s+)?(?:age\s*)?(?P<n>\d+)\s*{_CD1_UNIT}\b", re.I)),
    ("exact0", re.compile(r"(?:for\s+)?age\s*(?P<n>\d+)\b(?!\s*[%./+])", re.I)),
]
CD1_SEP = re.compile(r"\s*[:;|,/&-]\s*|\s+|\band\b", re.I)
CD1_BARE = re.compile(rf"(?P<a>{_CD1_NUM})(?![\d.]|\s*(?:%|-|/|\+|yrs?\b|years?\b))", re.I)       # a cap written without its % sign: only straight after 'age group:'
CD1_AUTO = {}                                                               # text -> [the eight slots, grid rows] of every text the grammar read in this run (the review workbook lists them)


def cd1_normalize(v):
    t = norm(v).replace("–", "-").replace("—", "-")
    t = re.sub(r"-{2,}", "-", t)                                            # '20.1%-–70%'
    t = re.sub(r"%{2,}", "%", t)                                            # '70%%'
    t = re.sub(r"\bcd1\b", " ", t, flags=re.I)                              # the word 'CD1' between an age group and its cap
    return re.sub(r"\s+", " ", t).strip()


def _cd1_cap(kind, m):
    """one cap token -> (slot, repair); (None, None) when the number is not a percent or the band runs backwards"""
    g = m.groupdict()
    if kind == "decline":
        return ("D",), None
    if kind in ("single", "pair", "glued"):
        vals = [rnd(g[k]) for k in ("a", "b") if g.get(k)]
        return (("cap", vals), "pair" if kind == "glued" else None) if max(vals) <= 100 else (None, None)
    if kind == "band":
        lo, hi = rnd(g["lo"]), rnd(g["hi"])
        if not lo < hi <= 100:
            return None, None
        return (("cap", [hi]) if lo == 0 else ("band", lo, hi)), None
    if kind == "ncb":
        y, n = rnd(g["y"]), rnd(g["n"])
        return (("ncb", y, n), None) if max(y, n) <= 100 else (None, None)
    a, b = pcts(g["a"]), pcts(g["b"])                                       # add-on: 'With Addon: 85/90%; Without Addon: 60%'
    return (("addon", a, b), None) if a and b and max(a + b) <= 100 else (None, None)


def _cd1_age(kind, m):
    """one age token -> (first age, last age or None = 'and above'); None for a range that runs backwards"""
    g = m.groupdict()
    if kind == "new":
        return (0, 0)
    if kind == "range":
        lo, hi = int(g["lo"]), int(g["hi"])
        return (lo, hi) if lo <= hi else None
    if kind == "plus":
        return (int(g["lo"] if g["lo"] is not None else g["ge"]), None)
    return (int(g["n"]), int(g["n"]))


def cd1_lex(t):
    """text -> [('age', (first, last), None) | ('cap', slot, repair) | ('sep', text, None)], or None when some part of the text is no token"""
    out, i = [], 0
    while i < len(t):
        tok = None
        for kind, rx in CD1_CAPS:
            m = rx.match(t, i)
            if m:
                slot, rep = _cd1_cap(kind, m)
                if slot is None:
                    return None
                tok = (("cap", slot, rep), m.end())
                break
        if tok is None:
            for kind, rx in CD1_AGE_WORDS:
                m = rx.match(t, i)
                if m:
                    age = _cd1_age(kind, m)
                    if age is None:
                        return None
                    tok = (("age", age, None), m.end())
                    break
        if tok is None and len(out) >= 2 and out[-1][0] == "sep" and ":" in out[-1][1] and out[-2][0] == "age":
            m = CD1_BARE.match(t, i)
            if m:
                tok = (("cap", ("cap", [rnd(m.group("a"))]), None), m.end())
        if tok is None:
            m = CD1_SEP.match(t, i)
            if not m or m.end() == i:
                return None
            tok = (("sep", m.group(), None), m.end())
        out.append(tok[0])
        i = tok[1]
    return out


def cd1_clauses(tokens):
    """tokens -> [(age ranges, (slot, repair))]: 'new, 1 yr - 60%' (ages, then the cap) or '0-40% for age 6+' (the cap, then 'for' its age); None when ages and caps do not pair up"""
    clauses, ages, pending = [], [], None
    for kind, val, rep in tokens:
        if kind == "age":
            if pending is not None and not ages:
                clauses.append(([val], pending))
                pending = None
            else:
                ages.append(val)
        elif kind == "cap":
            if ages:
                clauses.append((ages, (val, rep)))
                ages = []
            elif pending is None:
                pending = (val, rep)
            else:
                return None
    return None if (ages or pending is not None) else clauses


def cd1_columns(clauses):
    """[(age ranges, cap)] -> for each of the eight age columns (slot, repair), or None where the text names nothing for it.  Every age 0..CD1_AGE_TOP takes the cap of the group that names it; where
    a closed range ('6-10yr') and an open one ('10yr+') both name an age, the closed range keeps it (the groups of the text partition the age axis, and a group the next one overwrote entirely would
    be pointless: the payout cells of the grid split exactly there, F-50).  Two closed or two open groups that disagree about one age, a group that names no age the grid has, and a column
    whose named ages take two different caps are refusals (None for the whole text)."""
    claim = {}
    for ages, cap in clauses:
        named = 0
        for first, last in ages:
            for a in range(first, (CD1_AGE_TOP if last is None else min(last, CD1_AGE_TOP)) + 1):
                claim.setdefault(a, []).append((last is not None, cap))
                named += 1
        if not named:
            return None
    cols = []
    for ages in CD1_COLUMN_AGES:
        got = []
        for a in sorted(ages):
            c = claim.get(a)
            if not c:
                continue
            pool = [x for x in c if x[0]] or c
            if any(x[1][0] != pool[0][1][0] for x in pool):
                return None
            got.append(pool[0][1])
        if not got:
            cols.append(None)
        elif any(x[0] != got[0][0] for x in got):
            return None
        else:
            cols.append(got[0])
    return cols


def cd1_read(v, cells=None):
    """the eight slots (one per age column) of a CD1 text with age groups or an unusual wording, or None when the text is not understood.  `cells` are the eight payout cells of the same grid row:
    they back the repair ('85%90%' = '85%/90%' only when the payout cells are pairs) and mark an age group that the text leaves out although its payout cell HAS a payout (slot ('cap', [100.0], 'unnamed'): nothing is guessed for it)."""
    toks = cd1_lex(cd1_normalize(v))
    if not toks:
        return None
    caps = [x for x in toks if x[0] == "cap"]
    if not caps:
        return None
    if not any(x[0] == "age" for x in toks):
        if len(caps) != 1:
            return None
        cols = [(caps[0][1], caps[0][2])] * 8
    else:
        clauses = cd1_clauses(toks)
        cols = cd1_columns(clauses) if clauses else None
        if cols is None:
            return None
    slots, prev = [], None
    for i, c in enumerate(cols):
        if c is None:                                                       # an age group the text does not name: before the first named group = declined, after it = the previous cap continues
            if cells is not None and cd2(cells[i])[0] not in ("blank", "D", "err"):
                slots.append(("cap", [100.0], "unnamed"))                   # ... unless its payout cell HAS a payout: no limit is named for it, so it is written for the whole range and emit_cv says so
                continue
            slots.append(prev if prev is not None else ("D",))
        else:
            slots.append(c[0])
            prev = c[0]
    if any(c and c[1] == "pair" for c in cols):                             # '85%90%': two caps whose slash is missing - read as a pair only where the payout cells are pairs too
        if cells is None:
            return None
        pairs = 0
        for i, c in enumerate(cols):
            if c and c[1] == "pair":
                k = cd2(cells[i])
                if k[0] == "rate" and len(k[1]) == 2:
                    pairs += 1
                elif k[0] not in ("blank", "D", "err"):
                    return None
        if not pairs:
            return None
    return slots


def cd1_show(slot):
    """a slot as text for the review workbook: 'D', '85', '85/90', 'addon(85/90|60)', 'ncb(75|65)', '20.1-70', '100 (no limit named)'"""
    n = lambda xs: "/".join(f"{x:g}" for x in xs)
    if slot[0] == "D":
        return "D"
    if slot[0] == "cap":
        return n(slot[1]) + (" (no limit named)" if len(slot) > 2 else "")
    if slot[0] == "band":
        return f"{slot[1]:g}-{slot[2]:g}"
    if slot[0] == "addon":
        return f"addon({n(slot[1])}|{n(slot[2])})"
    return f"ncb({slot[1]:g}|{slot[2]:g})"


def cd1_readings_frame():
    """the CD1 wordings the age-group grammar read in this run, with the cap of each of the eight age groups (an audit list: nothing in it needs an answer)"""
    return pd.DataFrame([dict(text=t, grid_rows=n, **{AGES[i][0]: cd1_show(sl_) for i, sl_ in enumerate(slots)}) for t, (slots, n) in sorted(CD1_AUTO.items())])


def cd1_slots(v, cells=None):
    """-> (8 slots, the 'TATA age 0 - ...' clause or None); the slots are None when the text is not understood.  `cells` = the row's eight payout cells (see cd1_read)."""
    if v is None or norm(v) == "":
        return [("cap", [100.0])] * 8, None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return [("cap", [rnd(v * 100 if v <= 1 else v)])] * 8, None
    t = norm(v).replace("–", "-").replace("—", "-")
    tata = None
    m = TATA_CLAUSE_RX.search(t)
    if m:
        tata, t = m.group(1).strip(), t[:m.start()].strip()
    one = slot_of(t)
    if one:
        return [one] * 8, tata
    slots = cd1_read(t, cells)
    if slots is not None:
        seen = CD1_AUTO.setdefault(t, [slots, 0])
        seen[1] += 1
    else:
        slots = cd1_learned_slots(t, cells)                                  # a sentence pattern a person approved (below); None = nothing covers the text and emit_cv flags it
    return slots, tata


# ---- LEARNED CD1 READINGS (24 Nov 2026): sentence patterns a PERSON approved for CD1 texts that the grammar above refuses
# The grammar stays the judge.  A rule only says WHERE the age phrases and the cap phrases of a text are (token spans, in the order of the text).  What a phrase MEANS - its kind and every number - is read
# out of the phrase by the grammar's own regexes (CD1_AGE_WORDS / CD1_CAPS); the phrases are written back as one clean text; and cd1_read must read THAT text to the same eight slots that cd1_columns gives
# straight from the phrases.  Anything outside the phrases must be a separator or a filler word, so nothing is skipped and nothing is invented.  No model runs here: the rules file is written offline
# (tools\wording_proposer) after a person approved each reading.  A run without the file, or with GRID_LEARNED_READINGS=off, is exactly the run without this layer.
CD1_RULES_SCHEMA = "cd1.v1"
CD1_RULES_FORMAT = "learned_readings.v1"
CD1_FILLER_WORDS = {"for", "age", "and"}                                     # words that may lie outside every phrase (the grammar's own: 'for 2-5yr', 'age 0', 'new and 1yr')
CD1_FILLER_MARKS = set(":;|,/&-")                                            # the separators of CD1_SEP
CD1_TOKEN = re.compile(r"\d+(?:\.\d+)?|[A-Za-z]+|\S")                        # a number, a word, or any other single character
CD1_UNREAD = {}                                                              # text -> [the eight payout cells as text, grid rows] of every CD1 text nothing read in this run (review sheet 'CD1 unread')
CD1_LEARNED = {}                                                             # text -> [the eight slots, rule id, grid rows] of every text a learned rule read in this run (review sheet 'CD1 learned readings')
CD1_RULES = {"rules": None, "problems": [], "path": None}                    # shape -> rule, loaded once per run by cd1_rules()


def cd1_tokens(v):
    """a CD1 text -> (the text as the grammar sees it, [(start, end)] of every token)"""
    t = cd1_normalize(v)
    return t, [m.span() for m in CD1_TOKEN.finditer(t)]


def cd1_shape(v):
    """the text with every number blanked - the sentence pattern a rule is for ('2-5yr: 80%' and '2-5yr: 85%' are one shape)"""
    return re.sub(r"\d+(?:\.\d+)?", "#", cd1_normalize(v).lower())


def _cd1_phrase(table, t, a, b):
    """(kind, match) of the regex of `table` that starts at offset a of the text and ends exactly at offset b (trailing spaces ignored), or None.  The regex runs on the WHOLE text, not on the span, so its
    look-aheads see what follows: '1 - 70' before a '%' is no age range, exactly as in cd1_lex."""
    for kind, rx in table:
        m = rx.match(t, a)
        if m and len(t[:m.end()].rstrip()) == b:
            return kind, m
    return None


def cd1_age_phrase(t, a, b):
    """text offsets [a, b) -> (first age, last age or None) when they are exactly ONE age phrase of the grammar, else None"""
    hit = _cd1_phrase(CD1_AGE_WORDS, t, a, b)
    return _cd1_age(*hit) if hit else None


def cd1_cap_phrase(t, a, b, bare_ok=False):
    """text offsets [a, b) -> (slot, repair) when they are exactly ONE cap phrase of the grammar (a bare number only straight after 'age group:'), else (None, None)"""
    hit = _cd1_phrase(CD1_CAPS, t, a, b)
    if hit:
        return _cd1_cap(*hit)
    m = CD1_BARE.match(t, a) if bare_ok else None
    return (("cap", [rnd(m.group("a"))]), None) if m and len(t[:m.end()].rstrip()) == b else (None, None)


def cd1_prop_error(prop, ntok):
    """CHECK 1 - the proposal has the cd1.v1 shape and every span lies inside the text: None, or what is wrong"""
    if not isinstance(prop, dict) or set(prop) != {"schema", "groups"} or prop["schema"] != CD1_RULES_SCHEMA:
        return "not a cd1.v1 proposal"
    groups = prop["groups"]
    if not isinstance(groups, list) or not 0 < len(groups) <= 24:
        return "no groups (or far too many)"
    span = lambda s: isinstance(s, list) and len(s) == 2 and all(type(x) is int for x in s) and 0 <= s[0] < s[1] <= ntok
    for g in groups:
        if not isinstance(g, dict) or set(g) != {"ages", "cap"}:
            return "a group has exactly 'ages' and 'cap'"
        if not isinstance(g["ages"], list) or not g["ages"] or not all(span(s) for s in g["ages"]) or not span(g["cap"]):
            return "a phrase is not a [first, end) span inside the text"
    return None


def cd1_residue_error(t, toks, covered):
    """CHECK 2, second half - every token outside the phrases is a separator or a filler word: None, or the first that is not"""
    for i, (a, b) in enumerate(toks):
        w = t[a:b]
        if not covered[i] and w not in CD1_FILLER_MARKS and w.lower() not in CD1_FILLER_WORDS:
            return f"'{w}' lies outside every phrase and is no known filler"
    return None


def cd1_order_ok(prop):
    """CHECK 3 - the groups follow the text from left to right: no group's phrases reach into the next group's"""
    spans = [[tuple(s) for s in g["ages"]] + [tuple(g["cap"])] for g in prop["groups"]]
    lo, hi = [min(a for a, _ in s) for s in spans], [max(b for _, b in s) for s in spans]
    return all(hi[k] <= lo[k + 1] for k in range(len(spans) - 1))


def cd1_check(v, prop):
    """CHECKS 1-3 of a proposal for the text v -> (None, groups) or (what is wrong, None).  CHECK 2 = every span is ONE age / cap phrase of the grammar, no two spans share a word, and every word outside
    the spans is a separator or a filler.  A group = dict(ages=[(first, last)], age_texts=[..], cap=(slot, repair), cap_text=..)."""
    t, toks = cd1_tokens(v)
    err = cd1_prop_error(prop, len(toks))
    if err:
        return err, None
    covered, groups = [False] * len(toks), []
    for g in prop["groups"]:
        ages, age_texts = [], []
        for a, b in sorted(tuple(s) for s in g["ages"]):
            s = t[toks[a][0]:toks[b - 1][1]]
            age = cd1_age_phrase(t, toks[a][0], toks[b - 1][1])
            if age is None:
                return f"'{s}' is not an age phrase of the grammar", None
            if any(covered[a:b]):
                return f"'{s}' shares a word with another phrase", None
            covered[a:b] = [True] * (b - a)
            ages.append(age)
            age_texts.append(s)
        a, b = g["cap"]
        s = t[toks[a][0]:toks[b - 1][1]]
        bare_ok = a >= 2 and t[toks[a - 1][0]:toks[a - 1][1]] == ":" and any(e == a - 1 for _, e in g["ages"])
        cap = cd1_cap_phrase(t, toks[a][0], toks[b - 1][1], bare_ok)
        if cap[0] is None:
            return f"'{s}' is not a cap phrase of the grammar", None
        if any(covered[a:b]):
            return f"'{s}' shares a word with another phrase", None
        covered[a:b] = [True] * (b - a)
        groups.append(dict(ages=ages, age_texts=age_texts, cap=cap, cap_text=s))
    err = cd1_residue_error(t, toks, covered)
    if err:
        return err, None
    if not cd1_order_ok(prop):
        return "the groups do not follow the text from left to right", None
    return None, groups


def cd1_canonical(groups):
    """the groups written as one clean text the grammar reads: 'new, 1yr: D | 2-5yr: 80% | 6yr+: 90%' - every word and number is copied from the phrases"""
    return " | ".join(", ".join(g["age_texts"]) + ": " + g["cap_text"] for g in groups)


def cd1_direct(groups):
    """the eight slots the phrases give by themselves (cd1_columns, then the carry rule of cd1_read, no payout cells); None when the phrases disagree about an age or need payout cells"""
    cols = cd1_columns([(g["ages"], g["cap"]) for g in groups])
    if cols is None or any(c and c[1] == "pair" for c in cols):
        return None
    slots, prev = [], None
    for c in cols:
        if c is None:
            slots.append(prev if prev is not None else ("D",))
        else:
            slots.append(c[0])
            prev = c[0]
    return slots


def cd1_agrees(direct, again):
    """CHECK 4 - the grammar reads the clean text to the very slots the phrases give by themselves"""
    return direct is not None and again is not None and direct == again


def cd1_prove(v, prop, cells=None):
    """all four checks for a proposal (token spans) for the text v -> (the eight slots, the clean text) or (None, why not).  The slots are cd1_read's own, with the payout cells as in a normal read."""
    err, groups = cd1_check(v, prop)
    if err:
        return None, err
    clean = cd1_canonical(groups)
    if not cd1_agrees(cd1_direct(groups), cd1_read(clean)):
        return None, "the grammar does not read the clean text the way the phrases say"
    slots = cd1_read(clean, cells)
    return (slots, clean) if slots is not None else (None, "the payout cells of the row do not back this reading")


def cd1_rules_path():
    """the learned-readings file of this run: GRID_LEARNED_READINGS_FILE, else rules\\learned_readings.json beside this script when it exists; None when the layer is off (GRID_LEARNED_READINGS=off) or there is none"""
    if os.environ.get("GRID_LEARNED_READINGS", "").strip().lower() == "off":
        return None
    p = os.environ.get("GRID_LEARNED_READINGS_FILE", "").strip()
    if p:
        return p
    try:
        here = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rules", "learned_readings.json")
    except NameError:                                                         # run from a notebook: there is no file beside the script
        return None
    return here if os.path.exists(here) else None


def cd1_rule_problem(rule):
    """a rule of the file re-checked against ITS OWN example text: None when it passes all four checks and still gives the slots it was approved with, else why it is not used"""
    try:
        if rule["family"] != "cd1" or rule["schema"] != CD1_RULES_SCHEMA:
            return f"rule {rule.get('id')} is for {rule['family']} / {rule['schema']}, this script reads cd1 / {CD1_RULES_SCHEMA}"
        if cd1_shape(rule["example"]) != rule["shape"]:
            return f"rule {rule['id']}: its shape is not the shape of its example"
        slots, why = cd1_prove(rule["example"], rule["proposal"])
        if slots is None:
            return f"rule {rule['id']}: its own example no longer passes the checks ({why})"
        got = " ".join(cd1_show(s) for s in slots)
        if got != rule["expect"]:
            return f"rule {rule['id']}: its example now reads '{got}', it was approved as '{rule['expect']}'"
    except (KeyError, TypeError, AttributeError, IndexError) as e:
        return f"a rule of the file is incomplete ({type(e).__name__}: {e})"
    return None


def cd1_rules():
    """shape -> rule of the learned-readings file, loaded once per run.  Every rule is re-checked on load (cd1_rule_problem): one that fails is NOT used, and two rules for one shape are both dropped - the run's
    warnings say why.  A rule whose example the grammar reads differently today is kept but never reached: the grammar is asked first and wins."""
    if CD1_RULES["rules"] is not None:
        return CD1_RULES["rules"]
    rules, problems, by_shape = {}, [], {}
    path = cd1_rules_path()
    CD1_RULES["path"] = path
    if path:
        try:
            with open(path, encoding="utf-8") as fh:
                doc = _json.load(fh)
            if doc.get("format") != CD1_RULES_FORMAT:
                raise ValueError(f"format is {doc.get('format')!r}, expected {CD1_RULES_FORMAT!r}")
            found = [r for r in doc["rules"] if isinstance(r, dict) and r.get("family") == "cd1"]
        except (OSError, ValueError, KeyError, TypeError, AttributeError) as e:
            found = []
            problems.append(f"the learned-readings file {path} could not be used ({type(e).__name__}: {e}): no learned rule is applied")
        for r in found:
            why = cd1_rule_problem(r)
            if why:
                problems.append(f"learned reading not used: {why}")
            else:
                by_shape.setdefault(r["shape"], []).append(r)
        for shape, rs in by_shape.items():
            if len(rs) > 1:
                problems.append(f"learned readings not used: {len(rs)} rules ({', '.join(str(r['id']) for r in rs)}) claim the same shape")
                continue
            rules[shape] = rs[0]
            own = cd1_read(rs[0]["example"])
            if own is not None and " ".join(cd1_show(s) for s in own) != rs[0]["expect"]:
                problems.append(f"learned reading {rs[0]['id']} is superseded: the grammar now reads its example differently, and the grammar wins")
    CD1_RULES["rules"], CD1_RULES["problems"] = rules, problems
    return rules


def cd1_rules_reset():
    CD1_RULES["rules"], CD1_RULES["problems"], CD1_RULES["path"] = None, [], None


def cd1_learned_slots(t, cells=None):
    """the slots of a CD1 text the grammar refused but a learned rule covers (the rule's phrases must pass all four checks for THIS text, with its own numbers), else None"""
    rules = cd1_rules()
    rule = rules.get(cd1_shape(t)) if rules else None
    if rule is None:
        return None
    slots, _ = cd1_prove(t, rule["proposal"], cells)
    if slots is None:
        return None
    seen = CD1_LEARNED.setdefault(t, [slots, rule["id"], 0])
    seen[2] += 1
    return slots


def cd1_unread(v, cells):
    """remember a CD1 text that nothing read, with its payout cells: the input of the offline proposer (review sheet 'CD1 unread')"""
    seen = CD1_UNREAD.setdefault(norm(v), [" | ".join(norm(c) for c in cells), 0])
    seen[1] += 1


def cd1_unread_frame():
    """the CD1 texts nothing read in this run (neither the grammar nor a learned rule), with their payout cells: they are flagged on their rows, and this list is what the offline proposer works through"""
    return pd.DataFrame([dict(text=t, grid_rows=n, payout_cells=c) for t, (c, n) in sorted(CD1_UNREAD.items())])


def cd1_learned_frame():
    """the CD1 texts a learned rule read in this run, with the cap of each age group and the rule's id (an audit list: nothing in it needs an answer)"""
    return pd.DataFrame([dict(text=t, rule=rid, grid_rows=n, **{AGES[i][0]: cd1_show(s) for i, s in enumerate(slots)}) for t, (slots, rid, n) in sorted(CD1_LEARNED.items())])


# ---- the segment texts: weight bands, body types, makes
GVW_BANDS = {
    "gcv412to20t": (12000.01, 20000.01), "gcv420to40t": (20000.01, 40000.01), "gcv440to44t": (40000.01, 44000.01), "gcv440t+": (40000.01, CC_OPEN_END), "gcv444t+": (44000.01, CC_OPEN_END),
    "gcv47.5to12t": (7500.01, 12000.01), "gcv43.5to7.5t": (3500.01, 7500.01), "gcv42.5to3.5t": (2500.01, 3500.01), "gcv41.6tto2.5t": (1600.01, 2500.01), "gcv4upto1.6t": (0, 1600.01),
    "gcv4upto2.5t": (0, 2500.01), "gcvupto2.5t": (0, 2500.01), "gcv42tto2.5t": (2000.01, 2500.01), "gcv41.6tto2t": (1600.01, 2000.01),
}


def gvw_of(seg):
    """a weight-band label -> (from kg, to kg): the table above for the labels it knows, else the same convention read from the words ('GCV4 upto 2T' = 0-2000.01, 'GCV4 40T-43T' = 40000.01-43000.01, 'GCV4 43T+' = 43000.01 and above);
    None for any other label (the row is listed in 'Not written')"""
    key = re.sub(r"\s+", "", seg.lower())
    if key in GVW_BANDS:
        return GVW_BANDS[key]
    s = re.sub(r"\s+", " ", seg.lower().strip())                              # the words need the space after 'GCV4' ('GCV 44T+' is not 'GCV4 4T+')
    kg = lambda x: round(float(x) * 1000 + 0.01, 2)
    m = re.fullmatch(r"gcv4? upto ?(\d+(?:\.\d+)?) ?t", s)
    if m:
        return (0, kg(m.group(1)))
    m = re.fullmatch(r"gcv4 (\d+(?:\.\d+)?) ?t? ?(?:to|-) ?(\d+(?:\.\d+)?) ?t", s)
    if m and float(m.group(1)) < float(m.group(2)):
        return (kg(m.group(1)), kg(m.group(2)))
    m = re.fullmatch(r"gcv4 (\d+(?:\.\d+)?) ?t ?\+", s)
    if m:
        return (kg(m.group(1)), CC_OPEN_END)
    return None


WEIGHT_CLAUSE = re.compile(rf"(?:(?P<lo>{_CD1_NUM})\s*(?:t\s*)?(?:to|-)\s*(?P<hi>{_CD1_NUM})\s*t|(?P<plus>{_CD1_NUM})\s*t\s*\+)\s*:\s*(?P<v>d\b|{_CD1_NUM}\s*%)", re.I)


def weight_cell(text, band):
    """A payout cell that names its payout per weight band ('40 to 43T : 2.5% 43T+: D') on the row of ONE band: the clause of that very band is the payout (cd2 of it); None when the text is anything else, a clause
    is not understood, or no clause (or more than one) is for this row's band"""
    t = norm(text)
    pos, found = 0, []
    while pos < len(t):
        m = WEIGHT_CLAUSE.match(t, pos)
        if not m:
            return None
        if m.group("plus") is not None:
            b = (round(float(m.group("plus")) * 1000 + 0.01, 2), CC_OPEN_END)
        else:
            b = (round(float(m.group("lo")) * 1000 + 0.01, 2), round(float(m.group("hi")) * 1000 + 0.01, 2))
        found.append((b, m.group("v")))
        pos = m.end()
        while pos < len(t) and t[pos] == " ":
            pos += 1
    mine = [v for b, v in found if band is not None and (round(b[0], 2), b[1]) == (round(band[0], 2), band[1])]
    return cd2(mine[0]) if len(mine) == 1 else None


def body_class(body, make):
    """body type (and, for medium vehicles, the make column) -> (make_model_class, add_tnc)"""
    b = body.lower()
    if "non-dumper" in b:
        return "Truck", ""
    if "dumper" in b:
        return "Dumper Tipper", ""
    if "oil tanker" in b:
        return "Tanker", "Oil Tanker"
    if "gas tanker" in b:
        return "Tanker", "Gas Tanker"
    if "port trailer" in b:
        return "Trailer", "Port Trailer"
    if make.lower() == "oil tanker":
        return "Tanker", "Oil Tanker"
    return "NA", ""


CLUSTER_NAME_EXCEPTIONS = {"MUMBAI2": "Mumbai_2"}                           # a grid cluster the portal's group spells differently (P-9): the grid's 'Mumbai2' is the group 'Mumbai_2'
FUELS_ALL = ["Petrol", "Diesel", "CNG", "LPG", "Electric"]
FUELS_NON_EV = ["Petrol", "Diesel", "CNG", "LPG"]
TAXI_MAKES = {                                                              # the make column of the taxi rows -> the master's make group
    "all": "TAXI_ALL", "kaali peeli": "TAXI_ALL", "maruti & hyundai (excl wagonr model)": "MARUTI_EX_WAGONR,Hyundai", "other than maruti & hyundai": "TAXI_ALL_EX_MARUTI_HYUNDAI",
    "other thanmaruti & hyundai": "TAXI_ALL_EX_MARUTI_HYUNDAI", "maruti & hyundai": "Maruti,Hyundai", "maruti & hyundai(wagonr included)": "Maruti,Hyundai",
    "maruti & hyundai (wagonr included)": "Maruti,Hyundai", "maruti": "Maruti", "other": "TAXI_ALL_EX_MARUTI_HYUNDAI,Hyundai"}
CNG_FUELS = ("CNG", "LPG")                                                  # a make / body text that says CNG: LPG takes the CNG rate (the user's convention since the October upload: 'PCV3 Petrol/CNG 6+1', car third party)
GOODS_MAKE_READINGS = {                                                     # wnorm(make column of a CV LCV / CV MCV row) -> (make group(s) in the master's spelling, the fuels the text limits it to or None = every fuel)
    "": ("GCV_4W_ALL", None), "all": ("GCV_4W_ALL", None), "all make": ("GCV_4W_ALL", None),
    "tata": ("TATA", None), "non-tata": ("GCV_4W_ALL_EX_TATA", None), "non tata": ("GCV_4W_ALL_EX_TATA", None),
    "tata ace": ("DIGIT_CV_TATAACE", None), "tata intra": ("DIGIT_CV_TATAINTRA", None),
    "mahindra": ("Mahindra", None), "mahindra and al": ("Mahindra,Ashok", None), "non mahindra": ("GCV_4W_ALL_EX_MAHINDRA", None),         # 'AL' = Ashok Leyland = the master's make Ashok
    "all(except tata,mahindra and al)": ("GCV_4W_ALL_EX_TATA_MAHINDRA_ASHOK", None),
    "others": ("GCV_4W_ALL_EX_TATA_MAHINDRA_ASHOK,Ashok", None),
    "all make petrol/cng": ("GCV_4W_ALL", ("Petrol",) + CNG_FUELS), "all make cng": ("GCV_4W_ALL", CNG_FUELS),
    "oil tanker": ("GCV_4W_ALL", None),                                       # October's MCV rows name the body in the make column: body_class makes it class Tanker / T&C Oil Tanker
}
HCV_MAKE_READINGS = {                                                       # wnorm(make column of a CV HCV row) -> 'all' | 'tata' | 'non_tata' (the Volvo / Scania block of the remarks sheet is applied to all of them)
    "": "all", "all": "all", "tata": "tata", "non tata": "non_tata", "non-tata": "non_tata", "all (except tata)": "non_tata", "other makes": "non_tata",
    "all excluding volvo and scania": "all", "all excluding volvo and scania/ non dumper/tipper": "all", "all excluding volvo and scania(non dumper/tipper)": "all",
    "all excluding volvo and scania/ non dumper tipper": "all",
}
HCV_BODIES = {"non-dumper/tipper", "dumper/tipper", "dumper tipper", "oil tanker", "gas tanker", "port trailer"}
PCV23_MAKE_READINGS = {                                                     # wnorm(make of a 'CV PCV2W(All) 3W Non-electric' row) -> {product: make group or None = no row for that product}
    "": {"PCV 2W": "PCV_2W_ALL", "PCV 3W": "PCV_3W_ALL"}, "all": {"PCV 2W": "PCV_2W_ALL", "PCV 3W": "PCV_3W_ALL"}, "all make": {"PCV 2W": "PCV_2W_ALL", "PCV 3W": "PCV_3W_ALL"},
    "all excl piaggio": {"PCV 2W": "PCV_2W_ALL_EX_PIAGGAO", "PCV 3W": "PCV_3W_ALL_EX_PIAGGAO"}, "all excluding piaggio": {"PCV 2W": "PCV_2W_ALL_EX_PIAGGAO", "PCV 3W": "PCV_3W_ALL_EX_PIAGGAO"},
    "other than bajaj": {"PCV 2W": "PCV_2W_ALL_EX_BAJAJ", "PCV 3W": "PCV_3W_ALL_EX_BAJAJ"},
    "bajaj and tvs": {"PCV 2W": "BAJAJ,TVS", "PCV 3W": "PCV_3W_BAJAJ_TVS"}, "bajaj and tvs only": {"PCV 2W": "BAJAJ,TVS", "PCV 3W": "PCV_3W_BAJAJ_TVS"},
    "bajaj re": {"PCV 2W": None, "PCV 3W": "PCV_3W_BAJAJ_RE"},                # the RE is Bajaj's three-wheeler: no two-wheeler row
}
PCV2_SEGMENTS = {"pcv2w"}                                                        # the two-wheeler rows of the combined segment: written for PCV 2W only ('PCV2 - without ZD' too: pcv2_zd)
PCV3_SEGMENTS = {"pcv3w non-diesel", "pcv3w diesel", "pcv3 petrol/cng 6+1"}
PCV23_SEGMENTS = PCV2_SEGMENTS | PCV3_SEGMENTS


def pcv2_zd(b):
    """'pcv2 - without zd' and every other way to say it (the user's rule of 2 Dec 2026: 'PCV2 - Without Zero Dep', 'PCV2 - with ZD', 'PCV2 - with and without ZD') -> NO / YES / BOTH; None for another segment"""
    m = re.fullmatch(r"pcv2\s*-\s*(.+)", b)
    if not m:
        return None
    plain = zd_plain(m.group(1)).strip().lower()
    if ZD_BOTH_RX.fullmatch(plain):
        return "BOTH"
    m = re.fullmatch(r"(?:(without|non)[\s\-]*|with\s+)?nil\s*dep(?:\s+cases)?", plain)
    return None if not m else ("NO" if m.group(1) else "YES")


def is_pcv2(b):
    return b in PCV2_SEGMENTS or pcv2_zd(b) is not None
E3W_MAKE_LIST = "bajaj, tvs, piaggio, omega, hykon, montra electric, mahindra, atul auto, euler motors pvt ltd, greaves electric mobility"   # the list the make groups E3W_ALL / E3W_EX are made for
E3W_ALL = "GCV_3W_ALL_Bajaj_TVS_Piaggio_Omega_Montra_Mahindra_Atul_others"
E3W_EX = "GCV_3W_ALL_EX_Bajaj_TVS_Piaggio_Omega_Montra_Mahindra_Atul_others"
HCV_TRUCK_OTHERS = "GCV_4W_ALL_EX_VOLVO_TATA_MAHINDRA_BHARAT"             # every make but Volvo, Tata, Mahindra and Bharat Benz ('...,TATA' adds Tata back)
HCV_TRUCK_70 = "Mahindra,Bharat_Benz"


MAKE_DEFINITIONS = {"TAXI_ALL_EX_HINDUSTAN": ("TAXI_ALL", ["Hindustan"]),   # 'Others (Other than Hindustan make)': a taxi group the master may lack = every taxi make but Hindustan (how master_builder.py builds it; listed in 'Make groups to create')
                    "GCV_4W_ALL_EX_MAHINDRA": ("GCV_4W_ALL", ["Mahindra"]),                         # 'Non Mahindra' (LCV)
                    "PCV_2W_ALL_EX_BAJAJ": ("PCV_2W_ALL", ["BAJAJ"]),                                # 'Other than Bajaj' (PCV 3W diesel rows, their two-wheeler side)
                    "PCV_3W_BAJAJ_TVS": ("PCV_3W_ALL", ["PCV_3W_ALL_EX_BAJAJ_TVS"]),                  # 'Bajaj and TVS (only)': the three-wheeler models of Bajaj and TVS = PCV_3W_ALL without the group that excludes them
                    "PCV_3W_BAJAJ_RE": ("PCV_3W_ALL", ["PCV_3W_ALL_Ex_BajajRE"])}                    # 'Bajaj RE'
TAXI_MAKE_WORDS = {"maruti": "Maruti", "hyundai": "Hyundai", "hindustan": "Hindustan"}      # the makes the words of a taxi make text may name -> the master's make group
TAXI_INCLUDED_MODELS = {"wagonr", "ertiga", "xl6", "xi6", "eco", "eeco", "invicto"}          # Maruti models a text may say it includes ('Maruti & Hyundai (including Ertiga, Maruti XI6, ECO, Invicto)'): the group Maruti holds them already
_TAXI_MODIFIERS = [                                                           # (regex, what it does) of the words after a make: '(all age)', '(excl WagonR Model)', '(WagonR included)', 'including ...', 'age 0', 'age 1+', 'age 2-5'
    (re.compile(r"\(\s*all\s*ages?\s*\)"), "all"),
    (re.compile(r"\(\s*excl(?:uding|\.)?\s*wagon\s*-?\s*r(?:\s*models?)?\s*\)"), "exwagonr"),
    (re.compile(r"\(?\s*wagon\s*-?\s*r\s+included\s*\)?"), "nop"),
    (re.compile(r"\(?\s*including\s+(?P<models>[^)]*)\)?"), "including"),
    (re.compile(r"age\s*(?P<lo>\d+)\s*\+"), "plus"),
    (re.compile(r"age\s*(?P<lo>\d+)\s*-\s*(?P<hi>\d+)(?![\d.])"), "range"),
    (re.compile(r"age\s*(?P<lo>\d+)(?![\d.+-])"), "exact"),
]


def taxi_age_columns(first, last):
    """the ages first..last (None = and above) -> the set of age-column numbers they cover, or False when a column is only partly inside (None = every column)"""
    ages = set(range(first, (CD1_AGE_TOP if last is None else min(last, CD1_AGE_TOP)) + 1))
    cols = set()
    for i, col in enumerate(CD1_COLUMN_AGES):
        if col <= ages:
            cols.add(i)
        elif col & ages:
            return False
    if not cols:
        return False
    return None if len(cols) == len(CD1_COLUMN_AGES) else frozenset(cols)


def taxi_make_caps(v):
    """'Hyundai: 70%, Maruti 85%' (a cap per make) -> {'hyundai': 70.0, 'maruti': 85.0}; None for any other text"""
    t = cd1_normalize(v).lower() if v is not None else ""
    if not re.fullmatch(r"(?:[a-z]+\s*:?\s*\d+(?:\.\d+)?\s*%\s*[,;&]?\s*)+", t):
        return None
    out = {}
    for word, n in re.findall(r"([a-z]+)\s*:?\s*(\d+(?:\.\d+)?)\s*%", t):
        if word not in TAXI_MAKE_WORDS or word in out or float(n) > 100:
            return None
        out[word] = rnd(n)
    return out


def taxi_make_parts(make_text, cd1_text=None):
    """The make column of a taxi row in words -> {"entries": [(make group, age columns or None = every age)], "slots": {group: 8 slots} or None}, or None when a word is not understood (the row is then
    written for TAXI_ALL and flagged).  'Maruti & Hyundai age 1+' = Maruti and Hyundai from age 1; 'Hyundai Age 0' = new vehicles only; 'Maruti (all age) (excl WagonR Model) & Hyundai age 1+' = the master's
    group MARUTI_EX_WAGONR at every age and Hyundai from age 1; 'Maruti & Hyundai (including Ertiga, ...)' = Maruti and Hyundai; 'Others (Other than Hindustan make)' = TAXI_ALL_EX_HINDUSTAN (a group the
    master may lack: check_names then lists it).  A CD1 text that gives a cap per make ('Hyundai: 70%, Maruti 85%') makes one entry (and one cap) per make."""
    t = re.sub(r"\s+", " ", str(make_text).lower().replace("*", "")).strip()
    m = re.fullmatch(r"others?\s*\(\s*other\s+than\s+(?P<names>[a-z ,&]+?)\s*(?:makes?)?\s*\)", t)
    if m:
        words = [w for w in re.split(r"\s*&\s*|\s*,\s*|\s+and\s+", m.group("names")) if w]
        if not words or any(w not in TAXI_MAKE_WORDS for w in words):
            return None
        return dict(entries=[("TAXI_ALL_EX_" + "_".join(w.upper() for w in words), None)], slots=None)
    hidden = []

    def hide(mm):
        hidden.append(mm.group(0))
        return f"\x00{len(hidden) - 1}\x00"
    t2 = re.sub(r"\([^)]*\)", hide, t)
    pieces = [re.sub(r"\x00(\d+)\x00", lambda mm: hidden[int(mm.group(1))], p).strip() for p in re.split(r"\s*&\s*|\s+and\s+|\s*,\s*", t2) if p.strip()]
    parts = []
    for piece in pieces:
        m = re.match(r"(maruti|hyundai|hindustan)\b\s*(.*)$", piece)
        if not m:
            return None
        word, rest, group, window, explicit = m.group(1), m.group(2).strip(), TAXI_MAKE_WORDS[m.group(1)], None, False
        while rest:
            for rx, what in _TAXI_MODIFIERS:
                mm = rx.match(rest)
                if mm:
                    break
            else:
                return None
            if what == "all":
                explicit = True
            elif what == "exwagonr":
                if word != "maruti":
                    return None
                group = "MARUTI_EX_WAGONR"
            elif what == "including":
                models = [re.sub(r"[^a-z0-9]", "", x.replace("maruti", "")) for x in re.split(r"\s*,\s*|\s*&\s*|\s+and\s+", mm.group("models").strip())]
                if not models or any(x not in TAXI_INCLUDED_MODELS for x in models if x):
                    return None
            elif what in ("plus", "range", "exact"):
                lo = int(mm.group("lo"))
                hi = None if what == "plus" else (int(mm.group("hi")) if what == "range" else lo)
                if hi is not None and hi < lo:
                    return None
                window, explicit = taxi_age_columns(lo, hi), True
                if window is False:
                    return None
            rest = rest[mm.end():].strip()
        parts.append((word, group, window, explicit))
    if not parts or len({p[0] for p in parts}) != len(parts):
        return None
    if len(parts) > 1 and parts[-1][3]:                                          # 'Maruti & Hyundai age 1+': an age window after the last make is for every make of the list that names no ages of its own
        parts = [(w, g, win if ex else parts[-1][2], True) for w, g, win, ex in parts]
    parts = [(w, g, win) for w, g, win, _ in parts]
    caps = taxi_make_caps(cd1_text) if cd1_text is not None else None
    if caps is not None:
        if set(caps) != {w for w, _, _ in parts}:
            return None
        return dict(entries=[(g, win) for _, g, win in parts], slots={g: [("cap", [caps[w]])] * 8 for w, g, _ in parts})
    merged = {}
    for _, g, win in parts:
        merged.setdefault(win, []).append(g)
    return dict(entries=[(",".join(gs), win) for win, gs in merged.items()], slots=None)


# ---- the WORDS of the make / body / segment columns of the commercial-vehicle grid  (the user, 18 Nov 2026: "at some places there is some make or other conditions which is not applied, also it is not
# mentioned anywhere").  Until then a wording the code did not know fell through to a default - all makes, all fuels, no CPA, any cc - in silence.  Now every wording is READ by an exact table or a
# refusing pattern below; one that nothing reads is still written the way the default did, AND flagged on exactly its rows (`unread` of the spec) and listed in the review sheet 'Wording readings'.
# A new wording of a new month: add it to the tables (with a test in tests/godigit_wording_tests.py); until then it is flagged, never silent.
WORDINGS = {}                                    # (cluster segment, segment, body, make) -> dict(rows, written, unread) of this run: the review sheet 'Wording readings' (cleared by build)


def wnorm(text):
    """a make / body / segment wording in one comparable shape: lower case, single spaces, footnote stars dropped, dashes unified; a lone dash (= no text) is ''"""
    t = str(text if text is not None else "").lower().replace("*", "").replace("–", "-").replace("—", "-").replace("\xa0", " ")
    t = re.sub(r"\s+", " ", t).strip()
    return "" if t.strip("- ") == "" else t


CPA_NO = re.compile(r"\b(?:w/o|without|with no|no)\s+cpa\b")
CPA_YES = re.compile(r"\bwith\s+cpa\b")


def cpa_of(body):
    """the CPA a body text names: 'with CPA' / 'With CPA and ...' = YES, 'w/o CPA' / 'without CPA' / 'With No CPA and ...' = NO, None when it names none"""
    t = wnorm(body)
    if CPA_NO.search(t):
        return "NO"
    return "YES" if CPA_YES.search(t) else None


TAXI_SEGMENT = re.compile(r"taxi upto 5 seater(?: (?P<fuel>all|diesel|non-diesel|electric))?"
                          r"(?:\s*(?P<c1>[<>])\s*1000\s*cc(?:\s*&\s*(?P<c2><=)\s*1500\s*cc)?(?:\s*\(wagonr included\))?)?")      # '... > 1000 cc & <=1500 cc' with or without the spaces, '(WagonR Included)'
TAXI_FUEL_WORDS = {"all": list(FUELS_ALL), "diesel": ["Diesel"], "non-diesel": ["CNG", "LPG", "Petrol"], "electric": ["Electric"]}
TAXI_BODY_FUELS = {"diesel": ["Diesel"], "non diesel": ["CNG", "LPG", "Petrol"], "non diesel/ electric": ["CNG", "LPG", "Petrol", "Electric"]}      # the body column of a taxi row that names no fuel in its segment
TAXI_BODIES = {"", "with add on cover", "without add on cover", "with & without add on cover"} | set(TAXI_BODY_FUELS)


def read_wordings(g, sp, ctx):
    """Refine the spec of a grid row (sp, from segment_spec) from the WORDS of its segment / body / make columns, and collect in sp['unread'] what no table or pattern reads: the texts of the remarks column.
    What a wording means is decided here and nowhere else: makes -> sp['goods_make'] / sp['pcv23_makes'] / sp['makes'], fuels, CPA, cc band."""
    s, b, body, mk = g.seg, wnorm(g.body_seg), wnorm(g.body), wnorm(g.make)
    unread = sp.setdefault("unread", [])
    if sp.get("extra_flag"):
        unread.append(sp.pop("extra_flag"))

    def miss(what, text, written):
        unread.append(f"{what} '{norm(text)}' is not read by this script: {written}")

    if s == "CV HCV":
        if body not in HCV_BODIES:
            miss("body", g.body, "written without a body class")
        if mk not in HCV_MAKE_READINGS:
            miss("make", g.make, "written for all makes but Volvo / Scania")
    elif s in ("CV LCV", "CV MCV"):
        if body not in ({"", "lcv"} if s == "CV LCV" else {"", "oil tanker", "oil tanker cng"}):
            miss("body", g.body, "written for every fuel")
        got = GOODS_MAKE_READINGS.get(mk)
        if got is None:
            miss("make", g.make, "written for all makes (GCV_4W_ALL)")
        else:
            sp["goods_make"] = got[0]
        make_fuels, body_fuels = (got[1] if got else None), (list(CNG_FUELS) if body == "oil tanker cng" else None)
        if make_fuels and body_fuels and set(make_fuels) != set(body_fuels):
            miss("fuels in the make and the body text", f"{g.make} / {g.body}", "written for the fuels of the make text")
        pick = make_fuels or body_fuels
        if pick:
            sp["fuels"] = list(pick)
    elif s == "CV GCV3(EV/Non-EV)":
        if body not in {"", "with cpa", "w/o cpa", "without cpa"}:
            miss("body", g.body, "written without a CPA condition")
        if cpa_of(body):
            sp["is_cpa"] = cpa_of(body)
        if mk not in ("", "all", "all make"):
            miss("make", g.make, "written for all makes (GCV_3W_ALL)")
        if b not in ("gcv3", "e-loaders"):
            miss("segment", g.body_seg, "written for every fuel")
    elif s == "CV MiscD":
        known = {"": "MISCD_ALL", "all": "MISCD_ALL", "all make": "MISCD_ALL", "jcb": "JCB_ALL", "all make (except hyundai)": "MISDALL_EX_HYUNDAI"}
        if mk in known:
            sp["makes"] = [(known[mk], None)]
        else:
            miss("make", g.make, "written for all makes (MISCD_ALL)")
        if body:
            miss("body", g.body, "written without a body condition")
        if b not in ("misc d", "jcb", "backhoe loader, forklift, excavator, and loader"):
            miss("segment", g.body_seg, "written for every fuel")
    elif s == "CV Tractor":
        known = {"": "MISCD_ALL", "all": "MISCD_ALL", "all make": "MISCD_ALL", "sonalika make": "SONALIKA", "all - excl sonalika": "MISCD_ALL_EX_SONALIKA"}
        if mk in known:
            sp["makes"] = [(known[mk], None)]
        else:
            miss("make", g.make, "written for all makes (MISCD_ALL)")
        if body:
            miss("body", g.body, "written without a body condition")
        if b == "tractor electric and low hp":
            unread.append(f"segment '{norm(g.body_seg)}': the electric / low-horsepower condition is not applied (the upload has no horsepower field): written for every fuel and horsepower")
        elif b != "tractor":
            miss("segment", g.body_seg, "written for every fuel")
    elif s == "CV PCV2W(All) 3W Non-electric":
        if not (is_pcv2(b) or b in PCV3_SEGMENTS):
            miss("segment", g.body_seg, "written for the non-electric fuels")
        elif is_pcv2(b):
            sp["products"] = ("PCV 2W",)                                             # a row that says PCV2 is for the two-wheeler: it must not pull the PCV 3W cards of its cluster down (Andaman: PCV2W 20% vs PCV3W 64%)
            if pcv2_zd(b):
                sp["is_zd"] = pcv2_zd(b)                                              # 'without ZD' = the comprehensive card without zero dep (the STP rows carry NA, the STP rule); with ZD = YES; with and without = one row each
        elif g.cluster in ctx.pcv2_clusters:
            sp["products"] = ("PCV 3W",)                                              # the cluster has its own PCV2W row: the PCV3W rows are the three-wheeler's alone (they are also written for PCV 2W where the cluster has no row of its own, as in the October upload)
        if body not in {"", "with cpa", "without cpa"}:
            miss("body", g.body, "written without a CPA condition")
        if cpa_of(body):
            sp["is_cpa"] = cpa_of(body)
        got = PCV23_MAKE_READINGS.get(mk)
        if got is None:
            miss("make", g.make, "written for all makes (PCV_2W_ALL / PCV_3W_ALL)")
            got = PCV23_MAKE_READINGS[""]
        sp["pcv23_makes"] = got
    elif s == "PCV 3W Electric":
        if b not in ("e-auto", "e-rickshaw"):
            miss("segment", g.body_seg, "written for Electric")
        lst = E3W_MAKE_LIST
        if mk == lst:
            sp["makes"] = [(E3W_ALL, None)]
        elif mk == f"all make (except {lst})":
            sp["makes"] = [(E3W_EX, None)]
        elif mk == "":
            sp["makes"] = [("PCV_3W_ALL", None)]
        else:
            miss("make", g.make, "written for all makes (PCV_3W_ALL)")
            sp["makes"] = [("PCV_3W_ALL", None)]
        if cpa_of(body):
            sp["is_cpa"] = cpa_of(body)
        if "tppd" in body:
            unread.append(f"body '{norm(g.body)}': the 'TPPD reduction' part is not applied (the upload has no field for it): rows that differ only in it share one card and the lowest payin is written")
        if "consider all rtos" in body:
            unread.append(f"body '{norm(g.body)}': the sentence 'Consider all RTOs as Good UK for E-Rickshaw' is not applied (which RTOs get which cluster's rate is not in the upload)")
        elif body and not cpa_of(body) and "tppd" not in body:
            miss("body", g.body, "written without a CPA condition")
    elif s == "CV PCV4(Upto 5 seating)":
        m = TAXI_SEGMENT.fullmatch(b)
        if m is None:
            miss("segment", g.body_seg, "written with the cc and fuels the default reading gives")
        else:
            c1, c2 = m.group("c1"), m.group("c2")
            sp["cc"] = (0, CC_OPEN_END) if c1 is None else (0, 1000.01) if c1 == "<" else (1000.01, 1500.01) if c2 else (1000.01, CC_OPEN_END)
            fuel, body_fuels = m.group("fuel"), TAXI_BODY_FUELS.get(body)
            if fuel:
                sp["fuels"] = list(TAXI_FUEL_WORDS[fuel])
                if body_fuels and set(body_fuels) != set(sp["fuels"]):
                    miss("fuels in the segment and the body text", f"{g.body_seg} / {g.body}", "written for the fuels of the segment")
            elif body_fuels:
                sp["fuels"] = list(body_fuels)
            else:
                miss("segment", g.body_seg, "names no fuel: written for the non-diesel fuels (CNG, LPG, Petrol)")
        if body not in TAXI_BODIES:
            miss("body", g.body, "written without an add-on cover condition")
    elif s == "Staff Bus":
        if mk != ">10":
            miss("seating text", g.make, f"written for more than {STAFF_BUS_SC[0] - 0.01:g} seats")


def written_text(g, sp, ctx):
    """what the spec makes of a grid row, in words (the review sheet 'Wording readings')"""
    if sp.get("pcv23_makes") is not None:
        makes = "; ".join(f"{p}: {m or 'no row'}" for p, m in sp["pcv23_makes"].items() if p in sp["products"])
    elif sp.get("makes"):
        makes = ", ".join(m for m, _ in sp["makes"])
    else:
        makes = " / ".join(dict.fromkeys(m for sub in ("1+1", "STP") for m, _ in gcv4_makes(g, sp, sub, ctx)))
    parts = [f"makes {makes}"]
    if sorted(sp["fuels"]) != sorted(FUELS_ALL):
        parts.append("fuels " + ",".join(sp["fuels"]))
    for label, key in (("CPA", "is_cpa"), ("zero dep", "is_zd")):
        if sp.get(key, "NA") != "NA":
            parts.append(f"{label} {sp[key]}")
    if sp.get("klass") not in (None, "NA"):
        parts.append(f"class {sp['klass']}")
    if sp.get("tnc"):
        parts.append(f"T&C {sp['tnc']}")
    if sp.get("cc") and tuple(sp["cc"]) != (0, CC_OPEN_END):
        parts.append(f"cc {sp['cc'][0]:g}-{sp['cc'][1]:g}")
    return " | ".join(parts)


def note_wording(g, sp, ctx):
    """remember the reading of this grid row's wording (one entry per distinct wording)"""
    key = (g.seg, g.body_seg, g.body, g.make)
    w = WORDINGS.get(key)
    if w is None:
        w = WORDINGS[key] = dict(rows=0, written=written_text(g, sp, ctx), unread=list(dict.fromkeys(sp.get("unread", []))))
    w["rows"] += 1


def wording_readings_frame():
    """the review sheet 'Wording readings': every distinct (cluster segment, segment, body, make) wording of the commercial-vehicle grid, what it was written as, and - first - the ones nothing read"""
    rows = [dict(cluster_segment=k[0], segment=k[1], body=k[2], make=k[3], grid_rows=w["rows"], status=("NOT APPLIED - flagged on its rows" if w["unread"] else "read"),
                 written_as=w["written"], not_applied=" | ".join(w["unread"])) for k, w in WORDINGS.items()]
    df = pd.DataFrame(rows, columns=["cluster_segment", "segment", "body", "make", "grid_rows", "status", "written_as", "not_applied"])
    df["_read"] = df["status"] == "read"
    return df.sort_values(["_read", "cluster_segment", "segment", "body", "make"], kind="stable").drop(columns="_read").reset_index(drop=True)


def segment_spec(g, ctx):
    """How a grid row becomes upload rows: product(s), RTO-group token, class, weight band, seating, fuels, flags, makes.  None = not written (the reason is in ctx)."""
    s, b, body, mk = g.seg, g.body_seg, g.body, g.make
    low = mk.lower().replace("*", "").strip()
    sp = dict(sc=SC_RANGE, cc=None, fuels=list(FUELS_ALL), is_zd="NA", is_cpa="NA", tnc="", klass="NA", makes=None, products=None, token=None, kind="gcv4")
    if s in ("CV HCV", "CV LCV", "CV MCV"):
        sp.update(products=("GCV 4W",), token={"CV HCV": "HCV", "CV LCV": "LCV", "CV MCV": "MCV"}[s], cc=gvw_of(b))
        sp["klass"], sp["tnc"] = body_class(body, mk)
        if sp["cc"] is None:
            ctx.not_written.append(dict(sheet="CV grid", grid_row=g.r, cluster=g.cluster, segment=b, reason=f"weight band '{b}' is not one this script knows"))
            return None
    elif s == "CV GCV3(EV/Non-EV)":
        electric = b.lower().startswith("e-")
        sp.update(products=("GCV 3W",), token="GCV3W", cc=(0, CC_OPEN_END), klass="Goods Carrying Rickshaw", fuels=["Electric"] if electric else list(FUELS_NON_EV),
                  tnc="Loaders" if electric else "", makes=[("GCV_3W_ALL", None)], kind="plain")
        if body.lower().startswith("with cpa"):
            sp["is_cpa"] = "YES"
        elif body.lower().startswith("w/o cpa"):
            sp["is_cpa"] = "NO"
    elif s == "CV MiscD":
        sp.update(products=("MISCD",), token="MISD", cc=(0, CC_OPEN_END), klass="MISCD-Others", kind="plain")
        sp["makes"] = [("JCB_ALL" if low == "jcb" else "MISDALL_EX_HYUNDAI" if "except hyundai" in low else "MISCD_ALL", None)]
    elif s == "CV Tractor":
        sp.update(products=("MISCD",), token="MISD-TRACTOR", cc=(0, CC_OPEN_END), klass="MISCD-Tractor", kind="plain")
        sp["makes"] = [("SONALIKA" if low.startswith("sonalika") else "MISCD_ALL_EX_SONALIKA" if "excl sonalika" in low else "MISCD_ALL", None)]
    elif s == "CV PCV2W(All) 3W Non-electric":
        sp.update(products=("PCV 2W", "PCV 3W"), token="PCV2W_3W_NON-EV", cc=(0, CC_OPEN_END), fuels=list(FUELS_NON_EV), kind="pcv23")
        if "diesel" in b.lower() and "non" not in b.lower():
            sp["fuels"] = ["Diesel"]
        if "6+1" in b:
            sp.update(sc=(0, 7.01), fuels=["Petrol", "CNG", "LPG"])
    elif s == "PCV 3W Electric":
        sp.update(products=("PCV 3W",), token="PCV3W_EV", cc=(0, CC_OPEN_END), klass="Passenger Carrying Rickshaw", fuels=["Electric"], kind="plain")
        sp["makes"] = [(E3W_EX if low.startswith("all make (except") else E3W_ALL if low.startswith("bajaj") else "PCV_3W_ALL", None)]
    elif s == "CV PCV4(Upto 5 seating)":
        bl = b.lower()
        sp.update(products=("PCV 4W",), token="PCV4W_UPTO-5", klass="Taxi", sc=(0, 5.01), kind="plain")
        sp["cc"] = (1000.01, 1500.01) if "<= 1500" in bl else (1000.01, CC_OPEN_END) if "> 1000" in bl else (0, 1000.01) if "< 1000" in bl else (0, CC_OPEN_END)
        sp["fuels"] = ["Electric"] if "electric" in bl else ["Diesel"] if ("non-diesel" not in bl and "diesel" in bl) else ["CNG", "LPG", "Petrol"]
        c = body.lower()
        sp["is_zd"] = "YES" if c.startswith("with add on") else "NO" if c.startswith("without add on") else "NA"
        if low in TAXI_MAKES:
            sp["makes"] = [(TAXI_MAKES[low], None)]
        else:
            parts = taxi_make_parts(mk, g.cd1)                                   # the words of the make column: makes, 'age 0' / 'age 1+', '(excl WagonR Model)', a cap per make in the CD1 text
            if parts:
                sp.update(makes=[(grp, None) for grp, _ in parts["entries"]], part_ages=dict(parts["entries"]), part_slots=parts["slots"])
            else:
                sp["makes"] = [("TAXI_ALL", None)]
                sp["extra_flag"] = f"taxi make '{mk}' is not one this script knows: written for TAXI_ALL"
        if low == "kaali peeli":
            sp["tnc"] = "Kaali peeli"
    elif s == "Staff Bus":
        sp.update(products=("PCV 4W",), token="STAFF-BUS", cc=(0, CC_OPEN_END), klass="Other Bus", sc=(STAFF_BUS_SC[0], SC_RANGE[1]), makes=[("BUS_ALL", None)], tnc=body.replace("–", "-").replace("—", "-"),
                  fuels=list(STAFF_BUS_FUELS), kind="plain")
    elif s == "School Bus":
        ctx.not_written.append(dict(sheet="CV grid", grid_row=g.r, cluster=g.cluster, segment=f"School Bus - {body}", reason=(
            "School Bus rates depend on the premium volume (<= 3 L / > 3 L) and the portal has no field for it; they are not in the October upload (WRITE_SCHOOL_BUS)")))
        if not WRITE_SCHOOL_BUS:
            return None
        sp.update(products=("PCV 4W",), token="SCHOOL-BUS", cc=(0, CC_OPEN_END), klass="School Bus", sc=(7.01, SC_RANGE[1]), makes=[("BUS_ALL", None)], tnc=body, fuels=list(STAFF_BUS_FUELS), kind="plain")
    else:
        ctx.not_written.append(dict(sheet="CV grid", grid_row=g.r, cluster=g.cluster, segment=f"{s} / {b}", reason=f"cluster segment '{s}' is not one this script knows"))
        return None
    read_wordings(g, sp, ctx)
    return sp


def gcv4_makes(g, sp, sub, ctx):
    """(make group, discount cap override or None) per make column of a goods-vehicle row.  Heavy: 'Volvo, Scania to block' and, for the Truck body, Mahindra / Bharat Benz at 70% CD1 (CV Remarks)."""
    if g.seg in ("CV LCV", "CV MCV"):
        return [(sp.get("goods_make") or "GCV_4W_ALL", None)]                     # read_wordings: GOODS_MAKE_READINGS ('Mahindra and AL', 'Non Mahindra', 'TATA Intra' ...)
    if g.seg != "CV HCV":
        return [("GCV_4W_ALL", None)]
    rule = ctx.hcv
    kind = HCV_MAKE_READINGS.get(wnorm(g.make))
    if kind == "tata":
        return [("TATA", None)]
    non_tata = kind == "non_tata"
    truck = sp["klass"] == "Truck" and rule.get("cap") and label_key(rule.get("body") or "") == label_key("Non-Dumper/Tipper")
    if truck and sub == "1+1":
        return [(HCV_TRUCK_OTHERS if non_tata else HCV_TRUCK_OTHERS + ",TATA", None), (HCV_TRUCK_70, rule["cap"])]
    if non_tata:
        return [("GCV_4W_ALL_EX_TATA_VOLVO", None)]
    return [(HCV_BLOCKED_MAKES_GROUP if rule.get("blocked") else "GCV_4W_ALL", None)]


class Ctx:
    """what the converters share: the masters, the dates, the warnings and the lists for the review workbook"""

    def __init__(self, warnings, dates, masters, mapping, hcv):
        self.warnings, self.dates, self.masters, self.mapping, self.hcv = warnings, dates, masters, mapping, hcv
        self.gaps, self.not_written, self.counts = {}, [], {}
        self.pcv2_clusters = set()                                    # clusters whose grid has its own PCV2W row (read_wordings: the PCV3W rows of such a cluster are for PCV 3W only)
        self._rto = {}
        for n in masters.rto:
            self._rto.setdefault(Masters._fold(n), []).append(n)
        self._mk = {}
        for n in masters.makes:
            self._mk.setdefault(Masters._fold(n), []).append(n)

    def count(self, what, n=1):
        self.counts[what] = self.counts.get(what, 0) + n

    def _find(self, table, known, name):
        if name in known:
            return name
        hits = table.get(Masters._fold(name), [])
        return hits[0] if hits else None

    def rto(self, token, cluster, seg_header, prefix=None, working=""):
        """the master's spelling of  GO-DIGIT_OCT26_<token>_<cluster>  ; a group the master lacks is kept by the name it would have and remembered with the RTO codes it should hold.
        `working` = the name the person typed in the RTO working-list column of the grid row: used exactly as it is, no lookup"""
        if working:
            return working_rto(working)
        cand = (prefix or GROUP_PREFIX) + token + "_" + CLUSTER_NAME_EXCEPTIONS.get(re.sub(r"\s+", "_", cluster.strip()).upper(), re.sub(r"\s+", "_", cluster.strip()))
        hit = self._find(self._rto, self.masters.rto, cand)
        if hit:
            return rto_cluster(hit, cluster)                    # the CSV carries the bare cluster of the grid (apply_cluster_names)
        if cand not in self.gaps:
            self.gaps[cand] = sorted(set(self.mapping.get((label_key(seg_header), label_key(cluster)), [])))
        return rto_cluster(cand, cluster)

    def rto_pc(self, prefix, cluster, working=""):
        """the private-car groups are  GO-DIGIT_PC_1+1_OCT26_<cluster>  /  ..._PC_SAOD_OCT26_  /  ..._PC_TP_OCT26_"""
        return self.rto(prefix, cluster, "4W", prefix="GO-DIGIT_", working=working)

    def makes(self, text):
        """a make group or a comma list of them -> the master's spelling of each name (an unknown name stays as written; check_names flags it)"""
        return ",".join(self._find(self._mk, self.masters.makes, t.strip()) or t.strip() for t in text.split(","))


def emit_cv(g, ctx):
    """All upload rows of one grid row (before fuels are expanded, duplicates settled and the discount bands chained)."""
    sp = segment_spec(g, ctx)
    if sp is None:
        return []
    flags = []
    slots, tata = cd1_slots(g.cd1, g.comp)
    if slots is None and sp.get("part_slots"):
        slots = [("cap", [100.0])] * 8                                            # a cap per make in the CD1 text: taxi_make_parts read it, the caps are applied make by make below
    elif slots is None:
        slots = [("cap", [100.0])] * 8
        flags.append(f"CD1 '{norm(g.cd1)}' is not a discount text this script knows: written for the whole discount range (0-{TARIFF_FULL:g})")
        cd1_unread(g.cd1, g.comp)                                                  # listed for the review workbook (sheet 'CD1 unread'): the offline proposer works through that list
    unnamed = [AGES[i][0] for i, s_ in enumerate(slots) if len(s_) > 2 and s_[2] == "unnamed"]
    if unnamed:
        flags.append(f"CD1 '{norm(g.cd1)}' does not name the age group(s) {', '.join(unnamed)}, whose payout is written for the whole discount range (0-{TARIFF_FULL:g})")
    flags.extend(sp.get("unread", []))                                              # the wordings of the segment / body / make columns that nothing reads (read_wordings)
    note_wording(g, sp, ctx)
    rows = []
    for sub, cells in (("1+1", g.comp), ("STP", g.satp)):
        for a, (lab, lo, hi) in enumerate(AGES):
            cell = cd2(cells[a])
            if cell[0] == "raw" and sp.get("cc"):                                   # '40 to 43T : 2.5% 43T+: D' on the row of the 43T+ band: the clause of this row's own weight band
                cell = weight_cell(cell[1], sp["cc"]) or cell
            sl = slots[a]
            if cell[0] == "raw":
                ctx.not_written.append(dict(sheet="CV grid", grid_row=g.r, cluster=g.cluster, segment=f"{g.body_seg} / {g.body} / {g.make}", reason=f"{sub} {lab}: the cell text '{cell[1]}' is not a payout this script knows"))
                flags.append(f"{sub} {lab} cell '{cell[1]}' not understood: no row written for that age")
                continue
            if cell[0] == "err":
                ctx.count("error cell")
            makes = sp["makes"] or gcv4_makes(g, sp, sub, ctx)
            if sp.get("part_ages"):                                                 # 'Hyundai Age 0', 'Maruti & Hyundai age 1+': a make text that names the ages it is for writes only those age columns
                makes = [(m_, c_) for m_, c_ in makes if sp["part_ages"].get(m_) is None or a in sp["part_ages"][m_]]
            tw = slot_of(tata) if tata else None
            if tata and a == 0 and sub == "1+1" and sp["klass"] == "Truck" and cell[0] == "tata" and g.seg == "CV HCV" and ctx.hcv.get("cap"):
                makes = [(HCV_TRUCK_OTHERS, None), (HCV_TRUCK_70, ctx.hcv["cap"]), ("TATA", "tata")]
            for mk, capov in makes:
                outs = []                                                       # (cap or None, rate, placeholder?, extra)
                sl = sp["part_slots"][mk][a] if sp.get("part_slots") and mk in sp["part_slots"] else slots[a]
                if capov == "tata" and tw and tw[0] == "addon":
                    for i, c in enumerate(tw[1]):
                        outs.append((c, cell[2][min(i, len(cell[2]) - 1)], False, dict(is_zd="YES")))
                    for i, c in enumerate(tw[2]):
                        outs.append((c, cell[3][min(i, len(cell[3]) - 1)], False, dict(is_zd="NO")))
                    capov = None
                elif sub == "STP":
                    if cell[0] == "rate":
                        outs.append((None, cell[1][0], False, {}))
                    elif cell[0] == "blank":
                        outs.append((None, 0.0, True, {}))
                    elif cell[0] in ("D", "err"):
                        outs.append((None, 0.0, False, {}))
                    elif cell[0] in ("addon", "tata"):
                        outs.append((None, (cell[2] if cell[0] == "addon" else cell[3])[0] if (cell[2] if cell[0] == "addon" else cell[3]) else 0.0, False, {}))
                else:
                    base = cell[1] if cell[0] == "tata" else None
                    if cell[0] == "err" or sl[0] == "D":
                        outs.append((100.0, 0.0, False, {}))
                    elif sl[0] == "cap":
                        caps = list(sl[1])
                        if cell[0] == "rate":
                            rs = list(cell[1])
                            if len(caps) >= 2 and len(rs) >= 2:
                                if rs[0] == rs[1]:
                                    outs.append((caps[1], rs[0], False, {}))              # '10%/10%': one band up to the higher cap
                                else:
                                    outs.extend((caps[i], rs[i], False, {}) for i in range(2))
                            else:
                                outs.append((caps[0], rs[0], False, {}))                  # one payout: the first (lower) band only
                        elif cell[0] == "tata":
                            outs.append((caps[0], base, False, {}))
                        elif cell[0] in ("D", "blank"):
                            if len(caps) >= 2:
                                outs.append((100.0, 0.0, False, {}))                       # two bands and no payout: declined for the whole discount range
                            else:
                                outs.append((caps[0], 0.0, cell[0] == "blank", {}))
                        elif cell[0] == "addon":
                            outs.append((caps[0], (cell[2] or cell[1])[0], False, {}))
                    elif sl[0] == "addon":
                        if cell[0] == "addon":                                   # the add-on split is in the cell itself: with / without add-on
                            outs.extend((c, cell[1][min(i, len(cell[1]) - 1)], False, dict(is_zd="YES")) for i, c in enumerate(sl[1]))
                            outs.extend((c, cell[2][min(i, len(cell[2]) - 1)], False, dict(is_zd="NO")) for i, c in enumerate(sl[2]))
                        elif cell[0] == "rate":
                            outs.append((100.0, cell[1][0], False, {}))              # a plain payout under an add-on text: no discount band is named for it
                        else:
                            outs.append((100.0, 0.0, False, {}))                    # no payout for this age: declined
                    elif sl[0] == "ncb":
                        r = cell[1][0] if cell[0] == "rate" else 0.0
                        z = cell[0] == "blank"
                        outs.append((sl[1], r, z, dict(is_ncb="YES", ncb_tnc=NCB_BREAK_TNC)))
                        outs.append((sl[2], r, z, dict(is_ncb="NO")))
                    elif sl[0] == "band":
                        outs.append((sl[2], cell[1][0] if cell[0] == "rate" else 0.0, False, dict(tmin=sl[1])))
                if capov is not None and sub == "1+1" and outs:
                    byflag = {}
                    for o in sorted(outs, key=lambda o: o[0]):                         # 'operate at 70% CD1': that cap, whatever the row says, with the rate of the lowest band (per NCB / add-on variant)
                        byflag.setdefault(tuple(sorted(o[3].items())), o)
                    outs = [(capov, o[1], o[2], o[3]) for o in byflag.values()]
                for cap, rate, z, extra in outs:
                    for prod in sp["products"]:
                        tnc = ",".join(x for x in (("New" if a == 0 else ""), sp["tnc"], extra.get("ncb_tnc", "")) if x)
                        makes_text = ctx.makes(mk)
                        if sp["kind"] == "pcv23":
                            pm = sp["pcv23_makes"].get(prod)
                            if pm is None:
                                continue                                            # a make of the other product only ('Bajaj RE' is a three-wheeler): no row for this product
                            makes_text = ctx.makes(pm)
                        klass = "PCV 2W" if prod == "PCV 2W" else ("Passenger Carrying Rickshaw" if prod == "PCV 3W" and sp["kind"] == "pcv23" else sp["klass"])
                        row = dict(product=prod, sub_product=sub, policy_type="Renew", make_model_class=klass, new_vehicle_makes=makes_text,
                                   new_rto_list=ctx.rto(sp["token"], g.cluster, g.seg, working=g.rto), _grp=sp["token"], vehicle_age_min=lo, vehicle_age_max=hi, cc_min=sp["cc"][0], cc_max=sp["cc"][1],
                                   sc_min=sp["sc"][0], sc_max=sp["sc"][1], is_ncb="NA" if sub == "STP" else extra.get("is_ncb", "NA"), is_cpa=sp["is_cpa"],
                                   is_zd="NA" if sub == "STP" else extra.get("is_zd", sp["is_zd"]), add_tnc=tnc, _r=g.r, _z=z, _fuels=tuple(sp["fuels"]), _flags=tuple(flags),
                                   _d=bool(rate == 0.0 and not z and (cell[0] in ("D", "err") or sl[0] == "D")),                     # a zero card that comes from a D (a decline) - or from a CD1 text that declines this age - not from a number
                                   pi_type="On TP" if sub == "STP" else "On Net", pi_od_rate=0.0, pi_tp_rate=0.0, pi_net_rate=0.0)
                        if sub == "STP":
                            row.update(pi_tp_rate=rate, tariff_max=TARIFF_FULL, _cap=None)
                        else:
                            row.update(pi_net_rate=rate, tariff_max=rnd(cap + 0.01), _cap=cap)
                            if "tmin" in extra:
                                row["_tmin"] = extra["tmin"]
                        rows.append(row)
    return rows


# ---- the other mapping sheets (RTO code -> cluster per product), only used to say which RTOs a missing group would hold
RTO_CODE_SHAPE = re.compile(r"^[A-Za-z]{2}[-\s]?\d{1,3}[A-Za-z]{0,2}$")          # AN01, MH12, DL1C
MAPPING_SKIP = {"city", "state", "district", "rto", "rtocode", "rtoname", "key"}   # columns of a mapping sheet that are not a cluster per product


def read_mapping(sheet):
    """{(column header key, cluster key): [RTO codes]} of a sheet that has a column of RTO codes (header 'RTO Code' / 'RTO_Code' / 'RTO' in its first rows, wherever it sits) and, in its other
    columns, a cluster per product.  A column headed RTO whose cells are not RTO codes (the person's own working-list names) is not a mapping."""
    out = {}
    if sheet is None:
        return out
    for hr in range(1, min(6, len(sheet.rows)) + 1):
        head = sheet.rows[hr - 1]
        codes = [c for c, v in enumerate(head) if label_key(v) in ("rto", "rtocode")]
        if not codes:
            continue
        code_col = codes[0]
        body = [norm(r[code_col]) for r in sheet.rows[hr:hr + 40] if code_col < len(r) and norm(r[code_col])]
        if not body or sum(1 for v in body if RTO_CODE_SHAPE.match(v)) * 2 < len(body):
            continue
        for row in sheet.rows[hr:]:
            code = norm(row[code_col]) if code_col < len(row) else ""
            if not code:
                continue
            for c in range(len(head)):
                key = label_key(head[c])
                if c == code_col or not key or key in MAPPING_SKIP:
                    continue
                cl = norm(row[c]) if c < len(row) else ""
                if cl and cl != "-":
                    out.setdefault((key, label_key(cl)), []).append(code)
        return out
    return out


def read_all_mappings(book, ask):
    """the RTO code -> cluster mapping sheets of the workbook (commercial vehicles, two-wheelers, cars), found by what they say and not by their names"""
    m = {}
    for s in visible_sheets(book):
        got = read_mapping(s)
        if got:
            SHEET_ROLES[s.name] = "mapping"
        m.update(got)
    return m


# ---- Two-wheelers
TW_FUELS = ["Petrol", "Electric"]
MISP_RATE = 17.5                                 # the grid's 'MISP' cells carry no number: the user's October upload wrote On OD 17.5 (po 10.5) and the user accepted the same in November: a standing decision, said in the run's warnings (not flagged per row)
TW_11_SEGMENTS = {                               # 'Agency/PB Seg' (label key) -> (make_model_class, make group, cc band)
    "scev": ("SCOOTER", "SCOOTERALL", (0, CC_OPEN_END)),
    "mc180herohonda": ("BIKE", "HERO,HONDA", (0, 180.01)),
    "mc180herohondatvs": ("BIKE", "HERO,HONDA,TVS", (0, 180.01)),
    "mc180others": ("BIKE", "BIKEALL_EX_HERO_HONDA_TVS_SUZUKI,TVS,SUZUKI", (0, 180.01)),
    "mc180350re": ("BIKE", "ROYAL", (180.01, 350.01)),
    "mc180350hondajawaavenger": ("BIKE", "HONDA_JAVA_AVENGER", (180.01, 350.01)),
    "mc180350others": ("BIKE", "BIKEALL_EX_HONDA_JAVA_AVENGER_ROYAL", (180.01, 350.01)),
    "mc180350otherthanre": ("BIKE", "BIKEALL_EX_ROYAL", (180.01, 350.01)),
    "mc350": ("BIKE", "BIKEALL", (350.01, CC_OPEN_END)),
}
TW_11_OTHERS_EX_TVS = "BIKEALL_EX_HERO_HONDA_TVS_SUZUKI,SUZUKI"
BIKES_OTHER = "BIKEALL_EX_HONDA_SUZUKI_HERO_TVS_BAJAJ_YAMAHA_ROYAL,HERO"
SCOOTERS_OTHER = "SCOOTERALL_EX_HERO_HONDA_TVS_SUZUKI_RE_YAMAHA,HERO"
EV_OTHER_3_7 = "SCOOTERALL_EX_YAMAHA_SUZUKI_BAJAJ,YAMAHA,SUZUKI"
TW_15_MAKES = {"bajaj": "BAJAJ", "honda": "HONDA", "suzuki": "SUZUKI", "tvs": "TVS", "yamaha": "YAMAHA", "royalenfield": "ROYAL"}
CC_LOW, CC_HIGH = (0, 155.01), (155.01, CC_OPEN_END)
TW_15_SEGMENTS = {                               # 'Agency/PB Seg' (label key) -> list of (class, cc band, fuels)
    "mc155": [("BIKE", CC_LOW, TW_FUELS)], "mc155_": [("BIKE", CC_HIGH, TW_FUELS)],
    "mc": [("BIKE", CC_LOW, TW_FUELS), ("BIKE", CC_HIGH, TW_FUELS)],
    "scootermc": [("BIKE", CC_LOW, TW_FUELS), ("BIKE", CC_HIGH, TW_FUELS), ("SCOOTER", (0, CC_OPEN_END), ["Petrol"])],
    "scooter": [("SCOOTER", (0, CC_OPEN_END), ["Petrol"])],
    "350": [("BIKE", (0, 350.01), TW_FUELS)], "350_": [("BIKE", (350.01, CC_OPEN_END), TW_FUELS)],
    "37kw": [("SCOOTER", (3.01, 7.01), ["Electric"])], "3kw": [("SCOOTER", (0, 3.01), ["Electric"])], "kw3": [("SCOOTER", (3.01, CC_OPEN_END), ["Electric"])],
    "kw7": [("SCOOTER", (7.01, CC_OPEN_END), ["Electric"])], "7kw": [("SCOOTER", (0, 7.01), ["Electric"])],
}


def tw15_seg(seg):
    """'MC <=155' -> 'mc155' ; 'MC >155' -> 'mc155_' ; '< =350' -> '350' ; '> 350' -> '350_' ; '< 3 KW' -> '3kw' ; '> 3 KW' -> 'kw3' ; '>7 KW' -> 'kw7' ; '< 7 KW' -> '7kw' ; '3-7 KW' -> '37kw'"""
    t = norm(seg).lower().replace(" ", "")
    if re.fullmatch(r"mc<=?155", t):
        return "mc155"
    if re.fullmatch(r"mc>=?155", t):
        return "mc155_"
    if re.fullmatch(r"<=?350", t):
        return "350"
    if re.fullmatch(r">=?350", t):
        return "350_"
    m = re.fullmatch(r"([<>])=?(\d+)kw", t)
    if m:
        return f"{m.group(2)}kw" if m.group(1) == "<" else f"kw{m.group(2)}"
    return label_key(t)


def tw15_targets(make, seg):
    """-> list of (class, make group, cc band, fuels) for a 1+5 grid row, or [] when the pair is not one this script knows (the row is then listed in 'Not written')"""
    mk, key = label_key(make), tw15_seg(seg)
    segs = TW_15_SEGMENTS.get(key)
    if not segs:
        return []
    out = []
    for klass, cc, fuels in segs:
        if mk in TW_15_MAKES:
            out.append((klass, TW_15_MAKES[mk], cc, fuels))
        elif mk == "others":
            if klass == "BIKE":
                out.append((klass, BIKES_OTHER, cc, fuels))
            elif fuels == ["Electric"]:
                out.append((klass, EV_OTHER_3_7 if cc == (3.01, 7.01) else "SCOOTERALL", cc, fuels))
            else:
                out.append((klass, SCOOTERS_OTHER, cc, fuels))
        else:
            return []
    return out


DISCOUNT_ROUNDING = "sheet"     # the user, 31 Oct 2026 ("it should go as it is written in the sheet"): a discount limit is written as the SHEET SHOWS it. A cell formatted as a whole percent ('0%') shows the
                                # nearest whole percent (49.9915 -> 50, 39.9951 -> 40, 60.2443 -> 60, 67.5 -> 68); a cell with decimals ('0.00%') is written as it is (67.5 stays 67.5).
                                # "nearest" = the first build (every limit to the nearest whole percent, 67.5 -> 68, flagged on the rows), "down" = always the whole percent below (49.79 -> 49)
CD1_ROUNDED = []                # (the grid's percent, the percent written) of every limit rounded in this run: one line in the run's warnings, not a flag on every row


def cd1_cap(v, shows_whole=None):
    """the TW / PC discount limit: a fraction (0.4 = 40%). 0 = no limit named (100.01); a negative value = no discount can be given = the entry is declined.
    A value that is not a whole percent within half a point (0.4979, 0.4000514 - formula noise) is written as the whole percent and said so.  -> (cap or None for declined, note)"""
    x = num(v)
    if x is None:
        return 100.0, ""
    if x < 0:
        return None, ""
    if x == 0:
        return 100.0, ""
    pct = x * 100
    whole = float(round(pct))
    if abs(pct - whole) <= 0.0005:                          # a whole percent (up to float noise: 0.29 * 100 = 28.999999999999996)
        return rnd(pct), ""
    if DISCOUNT_ROUNDING == "sheet":
        if shows_whole is None:                             # the cell's format is not known: a multiple of half a point is a real limit (67.5), anything else is formula noise that the sheet shows as a whole percent
            shows_whole = abs(pct * 2 - round(pct * 2)) > 0.001
        if shows_whole:
            shown = float(math.floor(pct + 0.5))             # Excel rounds half up when it shows a whole percent
            CD1_ROUNDED.append((rnd(pct), shown))
            return shown, ""
        return rnd(pct), ""
    if DISCOUNT_ROUNDING == "down":
        down = float(pct // 1)
        CD1_ROUNDED.append((rnd(pct), down))
        return down, ""
    if abs(pct - whole) <= 0.51:
        return whole, f"discount limit {rnd(pct):g}% in the grid written as {whole:g}%"
    return rnd(pct), ""


def tw_row(ctx, g_r, sub, klass, makes, cluster, cc, fuels, rate, cap, pi_type="On Net", is_cpa="NA", tnc="", z=False, flags=(), group_prefix="2W_1+1_TP_", rto=""):
    return dict(product="TW", sub_product=sub, policy_type="New" if sub == "1+5" else "Renew", make_model_class=klass, new_vehicle_makes=ctx.makes(makes),
                new_rto_list=ctx.rto(group_prefix.rstrip("_"), cluster, "2W SAOD CLUSTER" if "SAOD" in group_prefix else "2W COMP/SATP CLUSTER", working=rto), _grp=group_prefix.rstrip("_"), vehicle_age_min=0, vehicle_age_max=AGE_OPEN_END, cc_min=cc[0], cc_max=cc[1], sc_min=SC_RANGE[0], sc_max=SC_RANGE[1],
                is_ncb="NA", is_cpa=is_cpa, is_zd="NA", add_tnc=tnc, _r=g_r, _z=z, _fuels=tuple(fuels), _flags=tuple(flags), pi_type=pi_type,
                pi_od_rate=rate if pi_type == "On OD" else 0.0, pi_tp_rate=rate if pi_type == "On TP" else 0.0, pi_net_rate=rate if pi_type == "On Net" else 0.0,
                tariff_max=rnd(cap + 0.01) if cap is not None else TARIFF_FULL, _cap=cap)


SPEC_TW11 = Spec("the two-wheeler 1+1 / SATP grid", "Latest 2W 1+1 & SATP",
                 fields=dict(cluster=["Agency/PB Clusters", "Agency/PB Cluster"], seg=["Agency/PB Seg", "Agency/PB Segment"], cd1=["CD1"], cd2=[PAYOUT_HEAD], make=["Make"], formula=["Formula Type"]),
                 required=("cluster", "seg", "cd1", "cd2"), forbid=("make", "formula"), many=("cd2",), show=dict(cd2="CD2 (or Max CD2 / Avg CD2)"))


def emit_tw11(book, ask, ctx, log=say):
    """'Latest 2W 1+1 & SATP': cluster | segment | CD1 | the payouts of 1+1 (comprehensive) and of SATP.  The sheet is found by its headers (it is the one WITHOUT a Make / Formula Type column - those are the 1+5
    sheet's).  The payout columns are told apart by the titles above them ('1+1' / 'SATP', 'With CPA' / 'Without CPA'), never by their order: a second payout column ('Max CD2' beside 'Avg CD2') is asked about,
    and a SATP payout that is no longer split by CPA is one row per entry with is_cpa NA (the schema: separate rows only where the grid splits them)."""
    hit = find_table(book, SPEC_TW11, ask, ctx.warnings, log, optional=True)
    if hit is None:
        table_missing(book, SPEC_TW11, ask, ctx, "no two-wheeler 1+1 / STP rows")
        return []
    sh, hr = hit.sheet, hit.hr
    col = {f: c[0] for f, c in hit.cols.items() if f != "cd2"}
    pays = []                                                       # (column, header, section 'comp' | 'satp', cpa 'with' | 'without' | None)
    for c in hit.cols["cd2"]:
        section = cpa = None
        for _, _, t in title_texts(sh, hr, c):
            what, val = classify_title(t)
            if what == "section" and section is None:
                section = val
            elif what == "cpa" and cpa is None:
                cpa = val
        pays.append((c, hit.label(c), section, cpa))
    if any(s is None for _, _, s, _ in pays):
        raise GridError(f"sheet '{sh.name}': expected the titles '1+1' and 'SATP' above the payout columns, to tell the comprehensive ones from the third-party ones; "
                        f"found no such title above {[lab + ' (' + col_name(c) + ')' for c, lab, s, _ in pays if s is None]}")
    comp = [(c, lab) for c, lab, s, _ in pays if s == "comp"]
    satp = {}
    for c, lab, s, q in pays:
        if s == "satp":
            satp.setdefault(q, []).append((c, lab))
    if not comp or set(satp) not in ({"with", "without"}, {None}):
        raise GridError(f"sheet '{sh.name}': expected a payout column under '1+1' and, under 'SATP', either one column or one 'With CPA' and one 'Without CPA' column; "
                        f"found {[(lab + ' (' + col_name(c) + ')', s, q) for c, lab, s, q in pays]}")
    comp_col = choose_payout(ask, f"sheet '{sh.name}' (1+1)", comp)[0]
    split = set(satp) == {"with", "without"}
    satp_cols = [(choose_payout(ask, f"sheet '{sh.name}' (SATP{' ' + q + ' CPA' if q else ''})", satp[q])[0], yes) for q, yes in ((("with", "YES"), ("without", "NO")) if split else ((None, "NA"),))]
    if not split:
        ctx.warnings.append(f"sheet '{sh.name}': the SATP payout is not split into 'With CPA' / 'Without CPA' (earlier grids had both): one row per entry is written, is_cpa NA")
    rows = []
    wc = WorkingCol(sh, col["cluster"], scan=hr)
    warn_unread(hit, set(col.values()) | {c for c, _, _, _ in pays} | ({wc.col} if wc.col is not None else set()), ctx.warnings)
    tvs_with_hero_honda = {norm(cell_at(x, col["cluster"])) for x in sh.rows[hr:] if label_key(norm(cell_at(x, col["seg"]))) == "mc180herohondatvs"}
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        cluster, seg = norm(cell_at(raw, col["cluster"])), norm(cell_at(raw, col["seg"]))
        if not cluster or not seg:
            continue
        wk = wc.name(raw, r)
        tgt = TW_11_SEGMENTS.get(label_key(seg))
        if tgt is None:
            ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=seg, reason=f"segment '{seg}' is not one this script knows"))
            continue
        klass, makes, cc = tgt
        if label_key(seg) == "mc180others" and cluster in tvs_with_hero_honda:         # a cluster whose Hero / Honda segment also holds TVS: 'Others' there is every make but Hero, Honda and TVS (TVS is not added back)
            makes = TW_11_OTHERS_EX_TVS
        cap, note = cd1_cap(cell_at(raw, col["cd1"]), sh.shows_whole(r, col["cd1"] + 1))
        comp_v = num(cell_at(raw, comp_col))
        rate = 0.0 if (cap is None or comp_v is None) else rnd(comp_v * 100)
        rows.append(tw_row(ctx, r, "1+1", klass, makes, cluster, cc, TW_FUELS, rate, cap if cap is not None else 100.0, z=comp_v is None, flags=[note] if note else [], rto=wk))
        for cpa_col, yes in satp_cols:
            x = num(cell_at(raw, cpa_col))
            rows.append(tw_row(ctx, r, "STP", klass, makes, cluster, cc, TW_FUELS, 0.0 if x is None else rnd(x * 100), None, pi_type="On TP", is_cpa=yes, z=x is None, rto=wk))
    wc.done()
    log(f"Two-wheeler 1+1 / SATP: sheet '{sh.name}'")
    return rows


SPEC_TW15 = Spec("the two-wheeler 1+5 grid", "2W 1+5",
                 fields=dict(cluster=["Agency/PB Clusters", "Agency/PB Cluster"], make=["Make"], seg=["Agency/PB Seg", "Agency/PB Segment"], cd1=["CD1"], cd2=[PAYOUT_HEAD], formula=["Formula Type"]),
                 required=("cluster", "make", "seg", "cd1", "cd2", "formula"), many=("cluster", "make", "seg", "cd1", "cd2", "formula"), show=dict(cd2="Max CD2 (or Avg CD2)"))


def emit_tw15(book, ask, ctx, log=say):
    """'2W 1+5' / '2W Grid 1+5' (new two-wheelers): one or two side-by-side blocks of  cluster | make | segment | CD1 | payout | formula type.  Every column of a block is found by its header inside the
    block (from its 'Agency/PB Clusters' header to the next one), never by counting cells from the cluster column: the November grid put an 'Avg CD2' column in front of 'Max CD2', which a position
    reader took for the payout (and the Max figure for the formula type)."""
    hit = find_table(book, SPEC_TW15, ask, ctx.warnings, log, optional=True)
    if hit is None:
        table_missing(book, SPEC_TW15, ask, ctx, "no 1+5 two-wheeler rows")
        return []
    sh, hr = hit.sheet, hit.hr
    all_starts = sorted(hit.cols["cluster"])
    rng = block_ranges(hit, all_starts)
    starts = list(all_starts)
    titled = [s for s in starts if any(label_key(sh.cell(rr, c + 1)) == "15" for rr in range(1, hr) for c in range(*rng[s]))]       # the block with '1+5' written above it
    if len(starts) > 1 and len(titled) == 1:
        ctx.warnings.append(f"sheet '{sh.name}' holds two blocks of the same columns; only the one titled '1+5' is read (the other block is not titled and gives other rates for the same clusters)")
        starts = titled
    blocks = {}
    for s in starts:
        got = {f: hit.within(f, *rng[s]) for f in ("make", "seg", "cd1", "cd2", "formula")}
        lacking = [SPEC_TW15.show[f] for f, v in got.items() if not v]
        if lacking:
            raise GridError(f"sheet '{sh.name}': the block that starts at column {col_name(s)} has no {', '.join(lacking)} column - expected cluster, make, segment, CD1, payout (CD2) and formula type side by side; "
                            f"the block says {[hit.label(c) for c in range(*rng[s]) if hit.label(c)]}")
        pay = choose_payout(ask, f"sheet '{sh.name}' (1+5, block at {col_name(s)})", [(c, hit.label(c)) for c in got["cd2"]])[0]
        used = {s, got["make"][0], got["seg"][0], got["cd1"][0], got["formula"][0]} | set(got["cd2"])
        blocks[s] = dict(make=got["make"][0], seg=got["seg"][0], cd1=got["cd1"][0], pay=pay, formula=got["formula"][0], used=used)
    rows, misp = [], 0
    wcs = {s: WorkingCol(sh, s, f"block {all_starts.index(s) + 1}" if len(all_starts) > 1 else "", starts=all_starts, span=max(0, max(blocks[s]["used"]) - s + 1), warnings=ctx.warnings, scan=hr) for s in starts}
    for s in starts:
        warn_unread(hit, blocks[s]["used"] | ({wcs[s].col} if wcs[s].col is not None else set()), ctx.warnings, lo=rng[s][0], hi=rng[s][1])
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        for s in starts:
            b = blocks[s]
            cluster, make, seg = norm(cell_at(raw, s)), norm(cell_at(raw, b["make"])), norm(cell_at(raw, b["seg"]))
            if not cluster or not make:
                continue
            wk = wcs[s].name(raw, r)
            targets = tw15_targets(make, seg)
            val = cell_at(raw, b["pay"])
            if not targets:
                if label_key(make) in ("heromotocorp", "hero") and (norm(val).upper() == "D" or num(val) == 0):
                    why = ("the grid pays HERO MOTOCORP 0 (declined) for every cluster and segment: no card is written for it; the make group of the 'Others' rows still contains HERO, so Hero is paid the rate "
                           "of 'Others' (as in your October upload) - the decline of the grid is not applied")
                else:
                    why = "make / segment is not one this script knows"
                ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=f"{make} / {seg}", reason=why))
                continue
            flags = []
            formula = label_key(cell_at(raw, b["formula"]))
            pi_type, z = ("On OD" if "addon" in formula else "On Net"), False             # Formula Type 'Slab OD+Add on' = a payout on the OD premium, 'Slab Net 5' = on the net premium
            if isinstance(val, str) and val.strip().upper() == "MISP":
                rate, pi_type = MISP_RATE, "On OD"
                misp += 1
            elif isinstance(val, str) and val.strip().upper() == "D":
                rate = 0.0
            elif num(val) is None:
                rate, z = 0.0, True
            else:
                rate = rnd(num(val) * 100)
            cap, note = cd1_cap(cell_at(raw, b["cd1"]), sh.shows_whole(r, b["cd1"] + 1))
            if note:
                flags.append(note)
            if cap is None:
                rate, cap = 0.0, 100.0
            for klass, makes, cc, fuels in targets:
                rows.append(tw_row(ctx, r, "1+5", klass, makes, cluster, cc, fuels, rate, cap, pi_type=pi_type, z=z, flags=flags, rto=wk))
    if misp:
        ctx.warnings.append(f"{misp} two-wheeler 1+5 grid cell(s) say MISP and carry no number: written as On OD {MISP_RATE:g}, the value of your October upload (setting MISP_RATE; a standing decision, not a grid figure)")
    for w in wcs.values():
        w.done()
    log(f"Two-wheeler 1+5: sheet '{sh.name}'")
    return rows


TW_SAOD_SEGMENTS = {                             # (segment key, make key) -> (class, make group, cc band, fuels)
    ("mc155", "otherthanhondaandbajaj"): ("BIKE", "BIKEALL_EX_HONDA_BAJAJ", (0, 155.01), TW_FUELS),
    ("mc155_", "otherthanhondaandbajaj"): ("BIKE", "BIKEALL_EX_HONDA_BAJAJ", (155.01, CC_OPEN_END), TW_FUELS),
    ("re", "otherthanhondaandbajaj"): ("BIKE", "BIKEALL_EX_HONDA_BAJAJ", (0, CC_OPEN_END), TW_FUELS),
    ("sc", "otherthanhondaandbajaj"): ("SCOOTER", "SCOOTERALL_EX_HONDA_SUZUKI_HERO_TVS_BAJAJ_YAMAHA_ROYAL,SUZUKI,HERO,TVS,YAMAHA", (0, CC_OPEN_END), ["Petrol"]),
    ("scev", "otherthanhondaandbajaj"): ("SCOOTER", "SCOOTERALL_EX_HONDA_SUZUKI_HERO_TVS_BAJAJ_YAMAHA_ROYAL,SUZUKI,HERO,TVS,YAMAHA,HONDA", (0, CC_OPEN_END), ["Electric"]),
    ("scev", "bajaj"): ("SCOOTER", "BAJAJ", (0, CC_OPEN_END), ["Electric"]),
    ("sc", "bajaj"): ("SCOOTER", "BAJAJ", (0, CC_OPEN_END), ["Petrol"]), ("sc", "honda"): ("SCOOTER", "HONDA", (0, CC_OPEN_END), ["Petrol"]),
}
for _mk in ("bajaj", "honda"):
    TW_SAOD_SEGMENTS[("mc155", _mk)] = ("BIKE", _mk.upper(), (0, 155.01), TW_FUELS)
    TW_SAOD_SEGMENTS[("mc155_", _mk)] = ("BIKE", _mk.upper(), (155.01, CC_OPEN_END), TW_FUELS)


SPEC_SAOD = Spec("the two-wheeler SAOD grid", "Latest 2W SAOD",
                 fields=dict(cluster=["Cluster", "Agency/PB Clusters"], segment=["Segment", "Agency/PB Seg"], make=["Make"],
                             nobreak=[re.compile(r"^(?=.*cd1)(?=.*nobreakin)")], break_=[re.compile(r"^(?=.*cd1)(?=.*breakin)(?!.*nobreakin)")], year1=[re.compile(r"^(?=.*1year)(?=.*cd2)")]),
                 required=("cluster", "segment", "make", "nobreak", "break_", "year1"), show=dict(nobreak="Max CD1 for NoBreakIn", break_="Max CD1 for BreakIn", year1="Max 1 year SAOD CD2"))
SAOD_UNREAD_OK = [re.compile(r"^mincd1$"), re.compile(r"^max\d+(st|nd|rd|th)?year")]           # Min CD1 and the 2nd / 3rd / 4th year payouts: left out on purpose (a SAOD policy is one year)


def emit_tw_saod(book, ask, ctx, log=say):
    """'Latest 2W SAOD' / '2W SAOD': cluster | segment | make | Min CD1 | Max CD1 for NoBreakIn | Max CD1 for BreakIn | Max CD2 for the 1st / 2nd / 3rd / 4th SAOD year.  The 1-year payout is written (a SAOD
    policy is a year).  Columns that are in the sheet and that nothing reads (the November sheet's new 'CD2' and 'Status ...' columns) are listed in the warnings."""
    hit = find_table(book, SPEC_SAOD, ask, ctx.warnings, log, optional=True)
    if hit is None:
        table_missing(book, SPEC_SAOD, ask, ctx, "no two-wheeler SAOD rows")
        return []
    sh, hr = hit.sheet, hit.hr
    col = {("break" if f == "break_" else f): c[0] for f, c in hit.cols.items()}
    rows = []
    wc = WorkingCol(sh, col["cluster"], scan=hr)
    warn_unread(hit, set(col.values()) | ({wc.col} if wc.col is not None else set()), ctx.warnings, ignore=SAOD_UNREAD_OK)
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        cluster, seg, make = norm(cell_at(raw, col["cluster"])), norm(cell_at(raw, col["segment"])), norm(cell_at(raw, col["make"]))
        if not cluster or not seg:
            continue
        wk = wc.name(raw, r)
        sk = tw15_seg(seg) if re.match(r"(?i)^mc", seg) else label_key(seg)
        tgt = TW_SAOD_SEGMENTS.get((sk, label_key(make)))
        if tgt is None:
            ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=f"{seg} / {make}", reason="segment / make is not one this script knows"))
            continue
        klass, makes, cc, fuels = tgt
        pay = num(cell_at(raw, col["year1"]))
        for tnc, key in (("No BreakIn", "nobreak"), ("BreakIn", "break")):
            cap, note = cd1_cap(cell_at(raw, col[key]), sh.shows_whole(r, col[key] + 1))
            rate = 0.0 if (cap is None or pay is None) else rnd(pay * 100)
            rows.append(tw_row(ctx, r, "SAOD", klass, makes, re.sub(r"[,\s]+", "_", cluster), cc, fuels, rate, cap if cap is not None else 100.0, pi_type="On OD", tnc=tnc,
                               z=pay is None, group_prefix="2W_SAOD_", flags=[note] if note else [], rto=wk))
    wc.done()
    log(f"Two-wheeler SAOD: sheet '{sh.name}'")
    return rows


# ---- Private Car
PC_VOLUME_SLABS = ("1-3 Lac", "> 5 Lacs")        # the premium-volume slabs of the user's deal in order of preference: the first one the sheet has is written (a later one is said in the warnings, not asked); the other slabs of the grid are not written
SLAB_ARGS = {"pc": None}                          # --pc-slab: a slab named on the command line, used instead of the order above
PC_FUELS = ["Petrol", "Diesel", "CNG", "LPG"]    # the comp / SAOD table names no fuel: all the non-electric fuels (the October upload had Petrol only)
PC_TP_FUELS = {"petrol": ["Petrol", "Electric"], "cng": ["CNG", "LPG"], "diesel": ["Diesel"]}      # SATP table: Electric takes the Petrol rate, LPG the CNG rate (as in the October upload)


def volume_key(s):
    """A volume slab as a key: spaces, capitals and other punctuation do not matter and 'Lacs' / 'Lakh' are 'Lac', but the comparison signs stay ('< 5 Lacs' is another slab than '> 5 Lacs')."""
    return re.sub(r"lakhs?|lacs", "lac", re.sub(r"[^a-z0-9<>=+≤≥]+", "", norm(s).lower()))


def pc_row(ctx, r, sub, cluster, prefix, rate, ncb="NA", cc=(0, CC_OPEN_END), age=(0, AGE_OPEN_END), fuels=PC_FUELS, pi_type="On OD", z=False, flags=(), rto=""):
    return dict(product="Private Car", sub_product=sub, policy_type="Renew", make_model_class="Car", new_vehicle_makes=ctx.makes("Private_Car_ALL"),
                new_rto_list=ctx.rto_pc(prefix, cluster, rto), _grp=prefix, vehicle_age_min=age[0], vehicle_age_max=age[1], cc_min=cc[0], cc_max=cc[1], sc_min=SC_RANGE[0], sc_max=SC_RANGE[1], is_ncb=ncb,
                is_cpa="NA", is_zd="NA", add_tnc="", _r=r, _z=z, _fuels=tuple(fuels), _flags=tuple(flags), pi_type=pi_type,
                pi_od_rate=rate if pi_type == "On OD" else 0.0, pi_tp_rate=rate if pi_type == "On TP" else 0.0, pi_net_rate=rate if pi_type == "On Net" else 0.0,
                tariff_max=TARIFF_FULL, _cap=None)


SPEC_PCC = Spec("the private-car comprehensive / SAOD grid", "PVT Car Comp+SAOD",
                fields=dict(cluster=["Cluster"], volume=["Volume Slab", "Volume"], ncb=[re.compile(r"^(non)?ncb$")]),
                required=("cluster", "volume", "ncb"), many=("cluster", "ncb"), show=dict(ncb="Non NCB / NCB"))


def emit_pc_comp(book, ask, ctx, log=say):
    """'PVT Car Comp+SAOD' / 'New 4W Comp_SAOD': cluster | volume slab | SAOD Non NCB | SAOD NCB | Comp Non NCB | Comp NCB (payouts in percent already).  The cluster column is the one of the SAME block as the
    'Volume Slab' column - the nearest 'Cluster' header to its left - not the first 'Cluster' on the row: the November sheet has a new-business block on the left whose clusters run in another order.
    One slab is written: the --pc-slab one (a GridError when the sheet lacks it), else the first slab of PC_VOLUME_SLABS the sheet has (a later one than the first is a warning, not a question:
    November has only '> 5 Lacs'); a sheet with none of them is asked about - an unknown slab is never guessed."""
    hit = find_table(book, SPEC_PCC, ask, ctx.warnings, log, optional=True)
    if hit is None:
        table_missing(book, SPEC_PCC, ask, ctx, "no private-car 1+1 / SAOD rows")
        return []
    sh, hr, head = hit.sheet, hit.hr, hit.head
    c_vol = hit.first("volume")
    left = [c for c in hit.cols["cluster"] if c <= c_vol]
    if not left:
        raise GridError(f"sheet '{sh.name}': expected a 'Cluster' header at or to the left of the 'Volume Slab' header (the same block); the header row {hr} says {[hit.label(c) for c in range(len(head)) if hit.label(c)]}")
    c_cl = max(left)
    right = [c for c in hit.cols["cluster"] if c > c_vol]
    sections = {}                                  # 'saod' / 'comp' -> columns of Non NCB, NCB
    for c in hit.within("ncb", c_vol + 1, min(right) if right else hit.ncols()):
        titles = title_texts(sh, hr, c)
        t = label_key(titles[0][2]) if titles else ""
        if t in ("saod", "comp"):
            sections.setdefault(t, {}).setdefault(label_key(head[c]), c)
    if not all(set(sections.get(k, {})) == {"nonncb", "ncb"} for k in ("saod", "comp")):
        raise GridError(f"sheet '{sh.name}': could not find the SAOD / Comp columns Non NCB and NCB under the headings (found {sections})")
    slabs = []
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        cl, vol = norm(cell_at(raw, c_cl)), norm(cell_at(raw, c_vol))
        if cl and vol and vol not in slabs:
            slabs.append(vol)
    if not slabs:
        raise GridError(f"sheet '{sh.name}': no row has both a cluster (column {col_name(c_cl)}) and a volume slab (column {col_name(c_vol)}) - the private-car comprehensive / SAOD grid is empty or laid out differently")
    def in_sheet(name):
        return next((s for s in slabs if volume_key(s) == volume_key(name)), None)
    forced = SLAB_ARGS["pc"]
    if forced is not None:
        use = in_sheet(forced)
        if use is None:
            raise GridError(f"--pc-slab '{forced}' is not a volume slab of the sheet '{sh.name}'. It has: {', '.join(repr(s) for s in slabs)}")
    else:
        use = next((s for s in map(in_sheet, PC_VOLUME_SLABS) if s is not None), None)
        first, ours = PC_VOLUME_SLABS[0], ", ".join(repr(s) for s in PC_VOLUME_SLABS)
        if use is None:
            use = ask.choose(f"none of the private-car volume slabs of your deal ({ours}) is in the sheet '{sh.name}': it has {slabs}",
                             [(f"the rows of the volume slab '{s}'", s) for s in slabs] + [("none - leave the private-car 1+1 / SAOD rows out of this file", None)],
                             question=(f"The private-car comprehensive / SAOD grid has none of the volume slabs of your deal ({ours}). The sheet has: {', '.join(repr(s) for s in slabs)}. "
                                       f"Which slab should the private-car 1+1 / SAOD rows be written from?"), short="private-car volume slab", memo="private-car volume slab")
            if use is None:
                ctx.warnings.append(f"sheet '{sh.name}': none of the volume slabs {ours} is in the sheet (slabs: {slabs}) and you chose to leave the private-car 1+1 / SAOD rows out")
                return []
            ctx.warnings.append(f"sheet '{sh.name}': none of the volume slabs {ours} is in the sheet; the rows of '{use}' are written instead (your choice)")
        elif volume_key(use) != volume_key(first):
            ctx.warnings.append(f"sheet '{sh.name}': the volume slab '{first}' is not in the sheet (slabs: {slabs}); the rows of the fallback slab '{use}' are written instead, without asking "
                                f"(the next slab of PC_VOLUME_SLABS; --pc-slab names another)")
            log(f"FALLBACK - {ctx.warnings[-1]}")
    want = volume_key(use)
    rows = []
    wc = WorkingCol(sh, c_cl, starts=hit.cols["cluster"], scan=hr)
    used = {c_cl, c_vol} | {c for sec in sections.values() for c in sec.values()} | ({wc.col} if wc.col is not None else set())
    warn_unread(hit, used, ctx.warnings, lo=c_cl, hi=max(used) + 1)
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        cluster, vol = norm(cell_at(raw, c_cl)), norm(cell_at(raw, c_vol))
        if not cluster or not vol:
            continue
        if volume_key(vol) != want:
            continue
        wk = wc.name(raw, r)
        for sub, key, prefix in (("1+1", "comp", "PC_1+1_OCT26"), ("SAOD", "saod", "PC_SAOD_OCT26")):
            for ncb, name in (("YES", "ncb"), ("NO", "nonncb")):
                x = num(cell_at(raw, sections[key][name]))
                rows.append(pc_row(ctx, r, sub, cluster, prefix, 0.0 if x is None else rnd(x), ncb=ncb, z=x is None, rto=wk))
    wc.done()
    log(f"Private car comprehensive / SAOD: sheet '{sh.name}', volume slab '{use}'")
    return rows


PC_TP_SEGMENT = re.compile(r"^(petrol|diesel|cng)\s*(<\s*1000|<\s*1500|>\s*1000|>\s*1500|1000\s*-\s*1500)?$", re.I)


def pc_cc(fuel, cmp_text):
    t = re.sub(r"\s+", "", cmp_text or "")
    return {"": (0, CC_OPEN_END), "<1000": (0, 1000.01), "<1500": (0, 1500.01), ">1000": (1000.01, CC_OPEN_END), ">1500": (1500.01, CC_OPEN_END), "1000-1500": (1000.01, 1500.01)}[t]


TP_DECLINE_NOTE = re.compile(r"^(?P<cc>more than (?P<over>\d+) ?cc|less than (?P<under>\d+) ?cc|(?P<lo>\d+) ?- ?(?P<hi>\d+) ?cc) and (?P<age>(?P<aplus>\d+) ?\+ ?age|< ?(?P<aunder>\d+) ?age) (?:is|are) declined$", re.I)


def tp_decline_slice(note):
    """'More than 1500CC and 10+age is declined' / '1000-1500CC and <10 age is declined' -> ((cc from, cc to), (age from, age to)) of the declined slice in the table's own numbers; None for any other note
    ('Few RTOs for 10+ age are declined' names no RTOs: not applied)"""
    m = TP_DECLINE_NOTE.match(norm(note))
    if not m:
        return None
    if m.group("over"):
        cc = (round(int(m.group("over")) + 0.01, 2), CC_OPEN_END)
    elif m.group("under"):
        cc = (0, round(int(m.group("under")) + 0.01, 2))
    else:
        cc = (round(int(m.group("lo")) + 0.01, 2), round(int(m.group("hi")) + 0.01, 2))
    age = (round(int(m.group("aplus")) + 0.01, 2), AGE_OPEN_END) if m.group("aplus") else (0, round(int(m.group("aunder")) + 0.01, 2))
    return cc, age


def split_declined(cc, age, dec):
    """the slice (cc band x age band) of one table row minus the declined slice of its note -> [(cc band, age band, pays?)] covering the row exactly once; None when the declined slice does not touch the row
    (the note is then left flagged).  The row's own payout goes to the parts that pay; the declined part gets no card."""
    (c0, c1), (a0, a1), ((d0, d1), (e0, e1)) = cc, age, dec
    if not (max(c0, d0) < min(c1, d1) and max(a0, e0) < min(a1, e1)):
        return None
    cuts = lambda lo, hi, x0, x1: sorted({lo, hi} | {x for x in (x0, x1) if lo < x < hi})
    cs, as_ = cuts(c0, c1, d0, d1), cuts(a0, a1, e0, e1)
    parts = []
    for i in range(len(cs) - 1):
        for j in range(len(as_) - 1):
            inside = d0 <= cs[i] and cs[i + 1] <= d1 and e0 <= as_[j] and as_[j + 1] <= e1
            if parts and parts[-1][0] == (cs[i], cs[i + 1]) and parts[-1][2] == (not inside) and parts[-1][1][1] == as_[j]:
                parts[-1] = (parts[-1][0], (parts[-1][1][0], as_[j + 1]), parts[-1][2])          # the same cc band and the same payout side by side in age: one row
            else:
                parts.append(((cs[i], cs[i + 1]), (as_[j], as_[j + 1]), not inside))
    return [(c, a, pays) for c, a, pays in parts]


SPEC_PCT = Spec("the private-car third-party grid", " PVT Car TP",
                fields=dict(cluster=["Cluster"], segment=["Segment"], age=["Age"], cd2=[PAYOUT_HEAD], note=["Notes", "Note"]),
                required=("cluster", "segment", "age", "cd2"), many=("cluster", "segment", "age", "cd2", "note"), show=dict(cd2="Max CD2 (or Avg CD2)"))


def emit_pc_tp(book, ask, ctx, log=say):
    """' PVT Car TP' / '4W TP Consolidated': cluster | segment (fuel and cc) | age (<10, >10, All) | payout (Max CD2, and from November also Avg CD2) | note.  Every column is found by its header inside its block
    (from a 'Cluster' header to the next one), never by counting cells from 'Cluster': the November sheet put 'Avg CD2' where the note used to be, which a position reader took for a grid note on every row.
    When the sheet holds the table twice side by side, the block of the first header row that names it is read and the copies are compared."""
    hit = find_table(book, SPEC_PCT, ask, ctx.warnings, log, optional=True)
    if hit is None:
        table_missing(book, SPEC_PCT, ask, ctx, "no private-car STP rows")
        return []
    sh, hr = hit.sheet, hit.hr
    starts = sorted(hit.cols["cluster"])
    rng = block_ranges(hit, starts)
    blocks = []
    for s in starts:
        got = {f: hit.within(f, *rng[s]) for f in ("segment", "age", "cd2", "note")}
        lacking = [SPEC_PCT.show[f] for f in ("segment", "age", "cd2") if not got[f]]
        if lacking:
            raise GridError(f"sheet '{sh.name}': the block that starts at column {col_name(s)} has no {', '.join(lacking)} column - expected Cluster, Segment, Age and a payout (Max CD2 / Avg CD2) side by side; "
                            f"the block says {[hit.label(c) for c in range(*rng[s]) if hit.label(c)]}")
        pay = choose_payout(ask, f"sheet '{sh.name}' (private-car third party, block at {col_name(s)})", [(c, hit.label(c)) for c in got["cd2"]])[0]
        used = {s, got["segment"][0], got["age"][0]} | set(got["cd2"]) | set(got["note"][:1])
        blocks.append(dict(start=s, seg=got["segment"][0], age=got["age"][0], pay=pay, note=(got["note"] or [None])[0], used=used))
    scanned = []
    for b in blocks:
        blk = {}
        for r in range(hr + 1, len(sh.rows) + 1):
            raw = sh.rows[r - 1]
            if norm(cell_at(raw, b["start"])) and norm(cell_at(raw, b["seg"])):
                blk[(norm(cell_at(raw, b["start"])).upper(), label_key(cell_at(raw, b["seg"])), label_key(cell_at(raw, b["age"])))] = (r, num(cell_at(raw, b["pay"])), norm(cell_at(raw, b["note"])))
        scanned.append(blk)
    if len(scanned) > 1 and {k: v[1] for k, v in scanned[0].items()} != {k: v[1] for k, v in scanned[1].items()}:
        ctx.warnings.append(f"sheet '{sh.name}': the two copies of the table differ in {sum(1 for k in scanned[0] if scanned[0][k][1] != scanned[1].get(k, (0, None))[1])} entries: the left copy is used")
    rows = []
    b0 = blocks[0]
    s = b0["start"]
    wc = WorkingCol(sh, s, starts=starts, span=max(0, max(b0["used"]) - s + 1), warnings=ctx.warnings, scan=hr)
    warn_unread(hit, b0["used"] | ({wc.col} if wc.col is not None else set()), ctx.warnings, lo=rng[s][0], hi=rng[s][1])
    for r in range(hr + 1, len(sh.rows) + 1):
        raw = sh.rows[r - 1]
        cluster, seg, age, x, note = norm(cell_at(raw, s)), norm(cell_at(raw, b0["seg"])), norm(cell_at(raw, b0["age"])), cell_at(raw, b0["pay"]), norm(cell_at(raw, b0["note"]))
        if not cluster or not seg:
            continue
        wk = wc.name(raw, r)
        m = PC_TP_SEGMENT.match(norm(seg))
        if not m:
            ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=seg, reason=f"segment '{seg}' is not a fuel + cc text this script knows"))
            continue
        fuel, ccx = m.group(1).lower(), m.group(2)
        ages = {"all": (0, AGE_OPEN_END), "<10": (0, 10.01), ">10": (10.01, AGE_OPEN_END)}.get(norm(age).replace(" ", "").lower())
        if ages is None:
            ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=f"{seg} / {age}", reason=f"age '{age}' is not <10, >10 or All"))
            continue
        flags = [f"grid note: {note}"] if note else []
        v = num(x)
        cc = pc_cc(fuel, ccx)
        parts = [(cc, ages, True)]
        dec = tp_decline_slice(note) if note else None
        split = split_declined(cc, ages, dec) if dec else None
        if split:                                                                  # 'More than 1500CC and 10+age is declined': that slice of THIS row gets no card (your October upload has none either), the rest keeps the row's payout (no flag)
            parts, flags = split, []
        for cc_, ages_, pays in parts:
            if not pays:
                ctx.not_written.append(dict(sheet=sh.name, grid_row=r, cluster=cluster, segment=f"{seg} / {age}", reason=f"declined by the grid's own note '{note}' (cc {cc_[0]:g}-{cc_[1]:g}, age {ages_[0]:g}-{ages_[1]:g}): no card is written for that slice"))
                continue
            rows.append(pc_row(ctx, r, "STP", cluster, "PC_TP_OCT26", 0.0 if v is None else rnd(v * 100), cc=cc_, age=ages_, fuels=PC_TP_FUELS[fuel], pi_type="On TP", z=v is None, flags=flags, rto=wk))
    wc.done()
    log(f"Private car third-party: sheet '{sh.name}'")
    return rows


# %% ---------------------------------------------------------------- BUILD
LAST_GAPS = {}            # RTO groups the master lacks for this run: group name -> the RTO codes the grid's mapping sheet puts in it (a sheet of the review workbook, see collect_gaps)
LAST_NOT_WRITTEN = []     # grid rows that gave no upload row: the sheet 'Not written' of the review workbook


def expand_fuels(df):
    """one row per fuel of the row's fuel list"""
    parts = []
    for f in FUELS_ALL:
        d = df[df["_fuels"].map(lambda fs, f=f: f in fs)].copy()
        d["fuel_type"] = f
        parts.append(d)
    return pd.concat(parts, ignore_index=True)


def _short(text):
    t = re.sub(r"\s+", " ", str(text)).strip()
    return t if len(t) <= MAX_NOTE_CHARS else t[:MAX_NOTE_CHARS - 3] + "..."


D_IGNORED = []            # the entries where a D (decline) of one grid row was ignored because another grid row gives a rate for the same entry (the review sheet 'D ignored'; cleared by build)


def drop_d_placeholders(df, key_cols, warnings):
    """A D in a payout cell (or a CD1 text that declines an age) of a row that covers only some ages / makes / discount bands means 'not on this row', not 'declined': Delhi NCR taxi - the row 'Hyundai' pays
    15% for age 0 and says D for age 1+, the row above says 'Hyundai age 1+' = 25%.  The user (18 Nov 2026, 'Yes, fix it'): a D must never beat a real rate of another grid row for the same card.
    So a zero card that comes from a D is dropped when another row gives a rate for the SAME ENTRY (the key without the discount band) at the same discount cap or a higher one - at the same cap it would
    beat the rate (the lowest-rate rule), below it it would turn the discounts under the rate's band into 'no payout' - or when its own band (a CD1 text '30.1-90%') starts below the real cap, i.e. overlaps the
    rate.  A D that lies ABOVE every real band stays (an explicit decline above the cap), an entry whose rows are all D keeps its zero card.  The ignored entries are listed in the review sheet 'D ignored'."""
    global D_IGNORED
    D_IGNORED = []
    if "_d" not in df.columns or not df["_d"].fillna(False).astype(bool).any():
        return df
    d = df["_d"].fillna(False).astype(bool)
    z = df["_z"].fillna(False).astype(bool)
    entry = df[[c for c in key_cols if c != "tariff_max"]].astype(str).agg("|".join, axis=1)
    real = ~d & ~z
    top = df.loc[real].groupby(entry[real])["tariff_max"].max()                      # the highest discount cap of a real card of each entry
    cap_real = entry.map(top).astype(float)
    start = df["_tmin"].astype(float) if "_tmin" in df.columns else pd.Series(np.nan, index=df.index)          # a D row of a CD1 band text ('30.1-90%') starts where its text says: it overlaps a real band when it starts below the real cap
    drop = d & cap_real.notna() & ((df["tariff_max"].astype(float) <= cap_real) | (start.notna() & (start < cap_real)))
    if not drop.any():
        return df
    value = payin_value(df)
    rows_of = df.loc[real].groupby(entry[real])["_r"].agg(lambda x: sorted({int(i) for i in x}))
    paid = df.loc[real].assign(_v=value[real], _e=entry[real]).groupby("_e")[["_v", "tariff_max"]]     # the two columns are picked here, so apply never sees the grouping column and needs no include_groups (pandas below 2.2 has no such argument)
    rates_of = paid.apply(lambda g: ", ".join(f"{fmt(v)} up to {fmt(c)}" for v, c in sorted(set(zip(g["_v"], g["tariff_max"].astype(float))), key=lambda t: t[1])))
    out = {}
    for i in df.index[drop]:
        e = entry[i]
        row = df.loc[i]
        k = (row["product"], row["sub_product"], row["new_rto_list"], row["new_vehicle_makes"], row["make_model_class"], e)
        o = out.setdefault(k, dict(product=row["product"], sub_product=row["sub_product"], rto=row["new_rto_list"], makes=row["new_vehicle_makes"], make_model_class=row["make_model_class"], age=f"{fmt(row['vehicle_age_min'])}-{fmt(row['vehicle_age_max'])}",
                                   cc=f"{fmt(row['cc_min'])}-{fmt(row['cc_max'])}", fuels=set(), d_caps=set(), d_rows=set(), real_rows=rows_of.get(e, []), real_rates=rates_of.get(e, ""), flags=set()))
        o["fuels"].add(row["fuel_type"])
        o["d_caps"].add(fmt(row["tariff_max"]))
        o["d_rows"].add(int(row["_r"]))
        o["flags"].update(row["_flags"])
    for o in out.values():
        D_IGNORED.append(dict(product=o["product"], sub_product=o["sub_product"], rto=o["rto"], makes=o["makes"], make_model_class=o["make_model_class"], fuels=",".join(sorted(o["fuels"])), age=o["age"], cc=o["cc"],
                              d_up_to_discount=", ".join(sorted(o["d_caps"], key=float)), d_grid_rows=", ".join(str(r) for r in sorted(o["d_rows"])), rate_written=o["real_rates"],
                              rate_grid_rows=", ".join(str(r) for r in o["real_rows"]), flags_of_the_ignored_rows=" | ".join(sorted(o["flags"]))))
    warnings.append(f"{len(D_IGNORED)} entries: a D (decline) of one grid row was ignored because another grid row gives a rate for the same entry at the same or a higher discount cap (your answer of "
                    f"18 Nov 2026: a D never beats a real rate); listed in the review workbook next to the upload ('D ignored')")
    return df[~drop]


def settle_duplicates(df, key_cols, warnings):
    """Rows with the same key (the discount band included) are one entry given more than once.
    * A zero row that only stands for a BLANK cell never beats a real rate for the same entry (it is dropped when one exists).
    * The same payin twice is one row; if two grid rows give one entry different payins the LOWEST is written (the user's rule, 27 Oct 2026: "if the rate grid contains two different rates for the
      same entry, always select the lower rate").  Every such entry is listed in LAST_LOWEST (the shared write_csv writes it into the review workbook)."""
    global LAST_LOWEST
    LAST_LOWEST = []
    keys = df[key_cols].astype(str).agg("|".join, axis=1)
    z = df["_z"].fillna(False).astype(bool)
    real = set(keys[~z])
    extra = {}                                                      # key -> the flags of the rows that are dropped: the row that stays carries them (a flag is never lost with a duplicate; 18 Nov 2026)
    gone = z & keys.isin(real)
    for i in df.index[gone]:
        extra.setdefault(keys[i], []).extend(df.at[i, "_flags"])
    df = df[~gone].copy()
    keys = df[key_cols].astype(str).agg("|".join, axis=1)
    value = payin_value(df)
    dup = keys.duplicated(keep=False)
    drop = []
    for key, idx in (df[dup].groupby(keys[dup], sort=False).groups.items() if dup.any() else []):
        idx = list(idx)
        best = min(idx, key=lambda i: (value[i], idx.index(i)))
        drop.extend(i for i in idx if i != best)
        for i in idx:
            if i != best:
                extra.setdefault(key, []).extend(df.at[i, "_flags"])
        found = list(dict.fromkeys(fmt(value[i]) for i in idx))
        if len(found) > 1:
            row = df.loc[best]
            LAST_LOWEST.append(dict(product=row["product"], sub_product=row["sub_product"], rto=row["new_rto_list"], makes=row["new_vehicle_makes"], fuel=row["fuel_type"],
                                    make_model_class=row["make_model_class"], age=f"{fmt(row['vehicle_age_min'])}-{fmt(row['vehicle_age_max'])}", cc=f"{fmt(row['cc_min'])}-{fmt(row['cc_max'])}",
                                    tariff_max=fmt(row["tariff_max"]), grid_rows=", ".join(str(r) for r in sorted({df.at[i, "_r"] for i in idx})), rates_found=" / ".join(found), written=fmt(value[best])))
    if LAST_LOWEST:
        warnings.append(f"{len(LAST_LOWEST)} combinations got two different payins from different grid rows: the LOWEST is written (listed in the review workbook next to the upload)")
    out = df.drop(index=drop)
    if extra:                                                       # the row that stays carries the flags of the rows that were dropped for it
        positions = dict(zip(out[key_cols].astype(str).agg("|".join, axis=1), out.index))
        for k, fl in extra.items():
            i = positions.get(k)
            if i is None:
                continue
            mine = tuple(out.at[i, "_flags"])
            merged = tuple(dict.fromkeys(list(mine) + [f for f in fl if f not in mine]))
            if merged != mine:
                out.at[i, "_flags"] = merged
    return out


def chain_tariffs(df):
    """A higher discount slab of one entry starts where the lower one ends (0-50.01, then 50.01-85.01); SATP rows are always 0-100.01 (the grid names no discount for them)."""
    ck = [c for c in KEY_COLUMNS if c not in ("tariff_min", "tariff_max")]
    comp = df["sub_product"] != "STP"
    slabs = df.loc[comp, ck + ["tariff_max"]].drop_duplicates().sort_values(ck + ["tariff_max"], kind="stable")
    slabs["tariff_min"] = slabs.groupby(ck, sort=False)["tariff_max"].shift(1).fillna(0.0)
    stp = df.loc[~comp, ck + ["tariff_max"]].drop_duplicates().assign(tariff_min=0.0)
    out = df.merge(pd.concat([slabs, stp]), on=ck + ["tariff_max"], how="left")
    if "_tmin" in out.columns:
        out["tariff_min"] = out["_tmin"].where(out["_tmin"].notna(), out["tariff_min"])
    return out


NOTE_SECTIONS = [("schoolbus", "REMARKS FOR SCHOOL BUS"), ("staffbus", "REMARKS FOR STAFF BUS"), ("hcv", "REMARKS FOR HCV"), ("other", "remarks sheet (outside the headings)")]


def notes_table(sections, cv_notes, hcv_applied, seat_notes):
    """Every sentence of the remarks sheet and the notes of the CV sheet with what became of it - applied, not applied (listed), no action (a standing decision, with its reason) or flagged on the rows it
    may affect.  Nothing a sheet says about a rule is invisible any more (the user, 18 Nov 2026)."""
    out = []
    for key, label in NOTE_SECTIONS + [("_cv", "notes on the CV sheet")]:
        for t in (cv_notes if key == "_cv" else sections.get(key, [])):
            t = re.sub(r"\s+", " ", str(t)).strip()
            k = note_key(t)
            standing = next((s for s in STANDING_NOTES if note_key(s) in k), None)
            if key == "hcv" and hcv_applied and (HCV_NOTE_BLOCK.search(t) or HCV_NOTE_CD1.search(t)):
                status, why = "applied", "Volvo and Scania are blocked (the make group without Volvo); for the Non-Dumper/Tipper body Mahindra and Bharat Benz are written at the CD1 of the note"
            elif any(norm(t) == norm(x) for x in seat_notes):
                status, why = "not applied - listed in 'Not written'", "it gives its own rates for buses with up to 10 seats; the staff bus table is written for more than 10 seats only"
            elif standing:
                status, why = "no action (standing decision)", STANDING_WHY.get(standing, "")
            elif len(t) < NOTE_MIN_CHARS:
                status, why = "a label, not a rule", ""
            elif key == "schoolbus":
                status, why = "no rows affected", "School Bus rows are not written (see 'Not written')"
            else:
                status, why = "FLAGGED on the rows it may affect", "see 'Manual review notes'"
            out.append(dict(where=label, text=t[:300], status=status, why=why))
    return out


def build(grid_path, from_date, to_date, log=say, ask=None, book=None, password=None):
    """Read the workbook and return (DataFrame in OUTPUT_COLUMNS order with numeric columns as floats, warnings).
    from_date / to_date are datetime.date values; they are written as DD/MM/YYYY into every row.
    `ask` (an Asker) is consulted whenever the grid itself is missing something. The notes are never asked about: what they say is applied, and
    what cannot be applied is flagged in the remarks column (see ManualReview)."""
    if to_date < from_date:
        raise GridError(f"to_date {to_date:%d/%m/%Y} is before from_date {from_date:%d/%m/%Y}")
    ask = ask or Asker()
    working_reset()
    dates = (from_date.strftime("%d/%m/%Y"), to_date.strftime("%d/%m/%Y"))
    if book is None:
        log(f"Reading {os.path.basename(str(grid_path))}...")
        grid_path, book = open_file(ask, grid_path, "the Go Digit workbook", make_opener(ask, password), EXCEL_EXTS)
    hidden = [s.name for s in book.sheets if not s.visible]
    log(f"Sheets: {len(book.sheets) - len(hidden)} visible, {len(hidden)} hidden (hidden sheets are older versions or helpers and are not read)")
    warnings = []
    masters = load_masters(ask)
    review = ManualReview()
    CD1_ROUNDED.clear()
    CD1_AUTO.clear()
    CD1_UNREAD.clear()
    CD1_LEARNED.clear()
    cd1_rules_reset()
    cd1_rules()                                                                 # the learned-readings file (if any) is loaded and re-checked once, before the first row
    warnings.extend(CD1_RULES["problems"])
    if CD1_RULES["rules"]:
        log(f"{len(CD1_RULES['rules'])} learned CD1 readings (sentence patterns a person approved) are in use: {CD1_RULES['path']}")
    WORDINGS.clear()
    for reg in (READ_COLUMNS, LEFT_OUT, WARNED_COLUMNS, SHEET_ROLES):
        reg.clear()
    UNREAD_PARTS.clear()
    NOTES_READ.clear()
    D_IGNORED.clear()
    rows = []

    cv, cv_notes, _ = read_cv_grid(book, ask, log, warnings)
    sections = read_cv_remarks(book, ask)
    check_age_table(sections.get("_age_table"), warnings, log)
    hcv = read_hcv_rule(sections.get("hcv", []))
    if not hcv["cap"]:
        warnings.append("the CV remarks sheet has no note 'Only for Non-Dumper/Tipper: ... to operate at N% CD1': the Truck rows are written for every make at the grid's own discount band")
    if not hcv["blocked"]:
        warnings.append("the CV remarks sheet has no note 'Volvo, Scania to block': the heavy-vehicle rows use GCV_4W_ALL (Volvo / Scania included)")
    mapping = read_all_mappings(book, ask)
    ctx = Ctx(warnings, dates, masters, mapping, hcv)
    ctx.pcv2_clusters = {g.cluster for g in cv if g.seg == "CV PCV2W(All) 3W Non-electric" and is_pcv2(wnorm(g.body_seg))}
    for g in cv:
        rows.extend(emit_cv(g, ctx))
    if CD1_AUTO:
        log(f"{len(CD1_AUTO)} CD1 wordings (on {sum(n for _, n in CD1_AUTO.values())} grid rows) were read by the age-group grammar: the review workbook lists them (sheet 'CD1 readings')")
    if CD1_LEARNED:
        log(f"{len(CD1_LEARNED)} CD1 wordings (on {sum(v[2] for v in CD1_LEARNED.values())} grid rows) were read by learned sentence patterns: the review workbook lists them (sheet 'CD1 learned readings')")
    if CD1_UNREAD:
        log(f"{len(CD1_UNREAD)} CD1 wordings (on {sum(v[1] for v in CD1_UNREAD.values())} grid rows) were not understood and stay flagged: the review workbook lists them (sheet 'CD1 unread')")
    rows.extend(emit_tw11(book, ask, ctx, log))
    rows.extend(emit_tw15(book, ask, ctx, log))
    rows.extend(emit_tw_saod(book, ask, ctx, log))
    rows.extend(emit_pc_comp(book, ask, ctx, log))
    rows.extend(emit_pc_tp(book, ask, ctx, log))
    not_applied = [k for k, w in WORDINGS.items() if w["unread"]]
    if not_applied:
        warnings.append(f"{len(not_applied)} of the {len(WORDINGS)} wordings of the CV grid's segment / body / make columns are not applied: they are flagged on their rows and listed first in the review sheet "
                        f"'Wording readings' ({'; '.join(' / '.join(x for x in k[1:] if x and x != '—') for k in not_applied[:4])}{' ...' if len(not_applied) > 4 else ''})")
    audit_unread(book, warnings)                                          # sheets / columns no reader used: named, never silent
    note = working_note()
    if note:
        warnings.append(note)
        log(note)
    n_err = ctx.counts.get("error cell", 0)
    if n_err:
        warnings.append(f"{n_err} payout cells of the CV grid show an Excel error (#VALUE!): treated as 'declined' (a zero card, discount range 0-{TARIFF_FULL:g}), as in the October upload - ask Go Digit for the corrected cells")
    if not rows:
        raise GridError("nothing to write - no grid row could be converted")

    df = pd.DataFrame(rows)
    df = expand_fuels(df)
    df["_flags"] = df["_flags"].map(tuple)
    keys = [c for c in KEY_COLUMNS if c != "tariff_min"]
    df = drop_d_placeholders(df, keys, warnings)                           # a D never beats a real rate of another grid row
    df = split_zd_both(df)                                           # 'with and without ZD' = one row with zero dep and one without (the user, 2 Dec 2026)
    df = settle_duplicates(df, keys, warnings)
    df = chain_tariffs(df.reset_index(drop=True)).reset_index(drop=True)
    df = fill_columns(df, dates)

    flag_texts = {}
    for i, fl in enumerate(df["_flags"]):
        for text in fl:
            flag_texts.setdefault(text, []).append(i)
    for text, idx in sorted(flag_texts.items(), key=lambda kv: -len(kv[1])):
        mask = np.zeros(len(df), dtype=bool)
        mask[idx] = True
        review.flag(_short(text), mask)
    in_group = lambda token: (df["new_rto_list"].str.contains(f"_{token}_", regex=False) | df["_grp"].astype(str).map(lambda g: f"_{token}_" in f"_{g}_")).values      # also the rows named by the working list
    hcv_applied = bool(hcv["cap"] and hcv["blocked"])
    seat_notes = []
    for t in sections.get("staffbus", []):                                    # 'For Seating Capacity up to 10-seater, CD1_85% & CD2_20% in all open cohorts': rates for a seat range the staff bus table does not write
        m = SEAT_LIMIT_NOTE.search(t)
        if m and STAFF_BUS_SC[0] > int(m.group(1)):
            seat_notes.append(t)
            ctx.not_written.append(dict(sheet="CV remarks", grid_row="", cluster="all clusters", segment=f"Staff Bus up to {m.group(1)} seats",
                                        reason=f"the note '{norm(t)}' gives its own rates for buses with up to {m.group(1)} seats; the staff bus table of this grid is written for more than {m.group(1)} seats only, so those cards are not written"))
    scoped = [("staffbus", in_group("STAFF-BUS"), STANDING_NOTES + seat_notes), ("hcv", in_group("HCV"), STANDING_NOTES + (["Volvo, Scania to block"] if hcv_applied else []))]
    for section, mask, standing in scoped:                                   # a rule printed in one section of 'CV Remarks' concerns that product's rows
        for t in unknown_notes(sections.get(section, []), standing):
            if hcv_applied and section == "hcv":
                continue                                                      # the HCV note was read and applied
            review.flag(_short(t), mask)
    for t in unknown_notes(sections.get("other", []) + cv_notes, STANDING_NOTES):
        review.flag(_short(t), None)
    NOTES_READ.extend(notes_table(sections, cv_notes, hcv_applied, seat_notes))
    global LAST_GAPS, LAST_NOT_WRITTEN
    LAST_GAPS = dict(ctx.gaps)
    LAST_NOT_WRITTEN = list(ctx.not_written)
    df = df.drop(columns=[c for c in df.columns if c.startswith("_")])
    if CD1_ROUNDED:
        how = {"sheet": "written as the sheet shows them (a cell formatted as a whole percent shows the nearest whole percent)", "down": "rounded DOWN to the whole percent"}.get(DISCOUNT_ROUNDING, "rounded")
        warnings.append(f"{len(CD1_ROUNDED)} discount limit(s) that are not a whole percent in the file were {how} (your rule of 31 Oct 2026, DISCOUNT_ROUNDING = '{DISCOUNT_ROUNDING}'), "
                        f"for example {CD1_ROUNDED[0][0]:g}% -> {CD1_ROUNDED[0][1]:g}%")
    check_names(df, review, masters, log)                                # every RTO / make group written must be in the master lists
    review.report(df, log)                                               # fills the remarks column
    return df[OUTPUT_COLUMNS], warnings


def fill_columns(df, dates):
    """the constant columns, the payout (pi - 7, never below 0) and the column order"""
    df = df.copy()
    for c in ("pi_od_rate", "pi_tp_rate", "pi_net_rate"):
        df[c] = df[c].astype(float).map(lambda x: round_half_up(x))
        df[c.replace("pi_", "po_")] = df[c].map(lambda x: round_half_up(max(x - PO_CUT, 0.0)) if x > 0 else 0.0)
    df["id"], df["insurance_company"], df["insurer_vertical"] = ROW_ID, INSURANCE_COMPANY, "Not Applicable"
    for c in ("pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_flat_amount", "pi_vli", "po_flat_amount"):
        df[c] = 0.0
    df["po_type"], df["from_date"], df["to_date"], df["user_id"], df["veh_use"], df["remarks"] = df["pi_type"], dates[0], dates[1], USER_ID, "", ""
    df["tariff_min"] = df["tariff_min"].astype(float)
    return df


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
        d[c] = d[c].astype(str).str.lower().map(lambda s: ",".join(sorted(t.strip() for t in s.split(","))))
    d["add_tnc"] = d["add_tnc"].astype(str).str.replace(r"[^\x00-\x7f]", "-", regex=True).str.replace(" - ", "-", regex=False)      # the October upload lost the dash of 'CONTRACT CARRIAGE - TRANSPORTER'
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
    cl_new = sorted(set(mine["new_rto_list"]) - set(ref["new_rto_list"]))
    cl_old = sorted(set(ref["new_rto_list"]) - set(mine["new_rto_list"]))
    if cl_new:
        log(f"    RTO lists not in the earlier upload ({len(cl_new)}): {cl_new[:6]}{' ...' if len(cl_new) > 6 else ''} - their RTO groups must exist in the portal")
    if cl_old:
        log(f"    RTO lists in the earlier upload but not in this grid ({len(cl_old)}): {cl_old[:6]}{' ...' if len(cl_old) > 6 else ''}")
    return len(only_new), len(only_ref), int(changed.sum())


def collect_gaps(df):
    """For the review workbook: the RTO groups the master lacks WITH the RTO codes the grid's mapping sheet puts in them, and the grid rows that gave no upload row."""
    sheet = EXTRA_SHEETS.get("RTO groups to create")
    if sheet is not None and len(sheet):
        sheet = sheet.copy()
        sheet["items"] = [",".join(LAST_GAPS.get(g, ())) or ("the workbook's RTO mapping sheet has no RTO under this cluster name" if g in LAST_GAPS else it) for g, it in zip(sheet["group_needed"], sheet["items"])]
        EXTRA_SHEETS["RTO groups to create"] = sheet
    if LAST_NOT_WRITTEN:
        add_sheet("Not written", pd.DataFrame(LAST_NOT_WRITTEN).drop_duplicates())
    sheet = EXTRA_SHEETS.get("Make groups to create")
    if sheet is not None and len(sheet):                                       # a missing group this script knows how to make: its definition goes into the list (nothing for a person to look up)
        sheet = sheet.copy()
        sheet["items"] = [(f"made of {MAKE_DEFINITIONS[g][0]} except {', '.join(MAKE_DEFINITIONS[g][1])}" if g in MAKE_DEFINITIONS else it) for g, it in zip(sheet["group_needed"], sheet["items"])]
        EXTRA_SHEETS["Make groups to create"] = sheet
    if CD1_AUTO:
        add_sheet("CD1 readings", cd1_readings_frame())
    if CD1_LEARNED:
        add_sheet("CD1 learned readings", cd1_learned_frame())
    if CD1_UNREAD:
        add_sheet("CD1 unread", cd1_unread_frame())
    if WORDINGS:
        add_sheet("Wording readings", wording_readings_frame())
    if UNREAD_PARTS:
        add_sheet("Unread parts", pd.DataFrame(UNREAD_PARTS, columns=["sheet", "where", "holds", "cells", "status", "why"]))
    if NOTES_READ:
        add_sheet("Notes read", pd.DataFrame(NOTES_READ, columns=["where", "text", "status", "why"]))
    if D_IGNORED:
        add_sheet("D ignored", pd.DataFrame(D_IGNORED))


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


def main(grid_path, from_date, to_date, out_path=None, ref_path=None, log=say, ask=None, password=None):
    ask = ask or Asker()
    df, warnings = build(grid_path, from_date, to_date, log, ask, password=password)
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
    out_path = write_csv(to_csv_frame(df), out_path or default_output(f"GODIGIT_UPLOAD_{from_date:%Y-%m}.csv"), ask, log)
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
        if not ask.confirm("No workbook (.xls / .xlsx) came with that upload. Upload again?", True):
            raise GridError("no workbook was uploaded")
    grid = books[0] if len(books) == 1 else ask.choose(
        "more than one workbook was uploaded", [(n, n) for n in books],
        question="You uploaded more than one workbook. Which one is this month's Go Digit grid?", short="workbook")
    ref = None
    if csvs:
        ref = csvs[0] if len(csvs) == 1 else ask.choose(
            "more than one CSV was uploaded", [(n, n) for n in csvs] + [("None of them - skip the comparison", None)],
            question="You uploaded more than one CSV. Which one is the earlier upload to compare with?", short="earlier upload")
    return grid, ref


def colab_main():
    ask = Asker(interactive=True)
    say("Upload: the Go Digit agency grid (.xls / .xlsx) and, optionally, an earlier upload (.csv) to compare with")
    try:
        try:
            import msoffcrypto  # noqa: F401
            import xlrd  # noqa: F401
        except ImportError:
            say("Installing the two small packages that read the protected .xls (msoffcrypto-tool, xlrd) ...")
            import subprocess
            subprocess.run([sys.executable, "-m", "pip", "install", "-q", "msoffcrypto-tool", "xlrd"], check=False)
        grid, ref = collect_uploads(ask)
        say(f"\nFiles received: workbook = {grid}" + (f", reference = {ref}" if ref else ""))
        from_date, to_date = ask_date_range(ask=ask)
        out = main(grid, from_date, to_date, ref_path=ref, ask=ask)
    except (GridError, KeyboardInterrupt) as e:
        say(f"\nSTOPPED - {e if isinstance(e, GridError) else 'stopped by you'}\nNo file was written.")      # a plain message: raising SystemExit makes Colab print a long traceback
        return
    except Exception as e:
        saved = crash_report("godigit_agency_to_config")
        say(f"\nSTOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
            + (f"\nThe technical details are in {saved}" if saved else ""))
        return
    colab_download(out)


def cli():
    ap = argparse.ArgumentParser(description="Go Digit agency grid -> Go Digit upload CSV")
    ap.add_argument("--grid", help="Go Digit workbook (.xls / .xlsx) - asked for if left out")
    ap.add_argument("--password", help="the workbook's password (or set GRID_PASSWORD; asked for, hidden, if left out); it is never stored")
    ap.add_argument("--from-date", help="from_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--to-date", help="to_date as DD/MM/YYYY (asked for if left out)")
    ap.add_argument("--ref", help="earlier upload CSV to diff against (asked for if left out)")
    ap.add_argument("--out", help="output CSV path")
    ap.add_argument("--pc-slab", help="the Private Car volume slab to write, as the sheet names it (e.g. \"> 5 Lacs\"); left out, the first slab of PC_VOLUME_SLABS the sheet has is used, and only a sheet with none of them is asked about")
    ap.add_argument("--no-prompt", action="store_true", help="never ask questions: stop with the question as the error")
    a = ap.parse_args()
    SLAB_ARGS["pc"] = a.pc_slab
    ask = Asker(interactive=not a.no_prompt)      # a closed keyboard (EOF) is reported when a question cannot be asked
    try:
        grid = a.grid or ask_file(ask, "no workbook given - pass --grid <workbook.xls>",
                                  "Path of the Go Digit workbook (.xls / .xlsx) - you can drag the file into this window:", exts=EXCEL_EXTS)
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
        main(grid, from_date, to_date, a.out, ref, ask=ask, password=a.password)
    except (GridError, ValueError) as e:
        sys.exit(f"STOPPED - {e}")
    except KeyboardInterrupt:
        sys.exit("STOPPED - stopped by you. No file was written.")
    except Exception as e:
        saved = crash_report("godigit_agency_to_config")
        sys.exit(f"STOPPED - something unexpected went wrong ({type(e).__name__}: {e}). No file was written."
                 + (f" The technical details are in {saved}" if saved else ""))


if __name__ == "__main__":
    colab_main() if IN_COLAB else cli()
