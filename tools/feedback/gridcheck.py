"""Does the raw grid support a tester's change? Evidence is found by labels (or by the grid row the converter built
the upload row from), never by a cell address. It judges; it never decides."""
import datetime
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(ROOT, "tools", "preflight"))
import mom_diff  # noqa: E402
import preflight_check as pf  # noqa: E402

SUPPORTS, OURS, UNSURE, BREAKS, MASTER, NOT_MASTER, NOT_GRID = ("grid supports theirs", "grid shows ours", "cannot tell", "breaks a rule",
                                                                "master name", "not in the master", "not from the grid")
NOT_FROM_GRID = ("id", "remarks", "user_id", "from_date", "to_date", "insurance_company", "insurer_vertical", "veh_use", "po_type", "pi_type")
RATES = ("pi_od_rate", "pi_tp_rate", "pi_net_rate", "pi_flat_amount", "pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_vli")
PAYOUTS = {"po_od_rate": "pi_od_rate", "po_tp_rate": "pi_tp_rate", "po_net_rate": "pi_net_rate"}
RANGES = ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max")
FLAGS = ("is_ncb", "is_cpa", "is_zd")
NUMBER = re.compile(r"(?<![\d.])\d+(?:\.\d+)?(?![\d])")
# words of a group name or T&C that say nothing about the vehicle (a prefix, a month stamp, a filler)
GENERIC = re.compile(r"^(?:ex|all|the|and|or|of|only|except|make|makes|group|shriram|sgic|sbi|liberty|magma|digit|godigit|icici|indusind|royal|united|"
                     r"gcv|pcv|tw|pc|cv|(?:jan|feb|mar|apr|may|june?|july?|aug|sept?|oct|nov|dec)\w*\d*|\d+\w?)$")
NEW_MAPPING = "new changes found"
CHANGE_WORDS = re.compile(r"(?:reduc\w*|less|deduct\w*|lower\w*|minus|increas\w*|addition\w*|extra|plus)\D{0,24}?(\d+(?:\.\d+)?)\s*%?|(\d+(?:\.\d+)?)\s*%\D{0,24}?(?:reduc\w*|less|deduct\w*|lower\w*|increas\w*|addition\w*|extra)", re.I)
DECLINE = re.compile(r"declin|not\s+allowed|blocked|\bnil\b|\bna\b|restricted|stop", re.I)


def fold(text):
    return re.sub(r"[^a-z0-9]+", "", str(text).lower())


def as_number(value):
    try:
        return float(str(value).strip().rstrip("%"))
    except ValueError:
        return None


def numbers_of(values):
    """every number written in the values, a fraction cell (0.35) also as its percentage"""
    out = set()
    for v in values:
        if isinstance(v, bool) or v is None:
            continue
        if isinstance(v, (int, float)):
            out.add(float(v))
            if 0 < v <= 1:
                out.add(round(float(v) * 100, 6))
            continue
        for m in NUMBER.findall(str(v)):
            n = float(m)
            out.add(n)
            if 0 < n < 1:
                out.add(round(n * 100, 6))
    return out


def has(numbers, x):
    return any(abs(n - x) < 1e-6 for n in numbers)


class Evidence:
    def __init__(self, source, values, where=""):
        self.source, self.where = source, where
        self.values = [v for v in values if v not in (None, "")]
        self.text = " | ".join(" ".join(str(v).split()) for v in self.values)
        self.numbers = numbers_of(self.values)

    def snippet(self, limit=260):
        shown = f"{self.where}: {self.text}" if self.where else self.text
        return shown[:limit] + ("..." if len(shown) > limit else "")


class Grid:
    """the visible content of a raw grid (hidden sheets, rows and columns are ignored, as the playbook says)"""

    def __init__(self, path):
        sheets, self.skipped = mom_diff.read(path)
        self.rows, self.index = [], {}
        for title, raw, _ in sheets:
            for values in raw:
                if any(v not in (None, "") for v in values):
                    at = len(self.rows)
                    self.rows.append((title, values))
                    for v in values:
                        if isinstance(v, str) and v.strip():
                            self.index.setdefault(fold(v), set()).add(at)

    def by_labels(self, row, limit=12):
        """Evidence from the grid rows whose cells say this upload row's cluster (and class), or None."""
        names = [t.strip() for t in str(row.get("new_rto_list", "")).split(",") if t.strip()][:1]
        names += [re.sub(r"^[A-Z]+_[A-Z]{3}\d\d_", "", n) for n in names]
        hits = set()
        for name in names:
            hits |= self.index.get(fold(name), set())
        narrow = {i for i in hits if any(fold(row.get(c, "")) and fold(row.get(c, "")) in fold(" ".join(map(str, self.rows[i][1]))) for c in ("make_model_class",))}
        hits = sorted(narrow or hits)[:limit]
        if not hits:
            return None
        values = [v for i in hits for v in self.rows[i][1]]
        return Evidence("label search", values, ", ".join(sorted({self.rows[i][0] for i in hits})))


def evidence_for(row, grid_ids, contents, grid):
    """the traced grid row(s) of an upload row when the converter keeps them, else a label search, else nothing"""
    if grid_ids and contents:
        held = [contents[g] for g in grid_ids if g in contents]
        if held:
            values = [v for d in held for k, v in d.items() if k not in ("r",)]
            return Evidence("traced grid row", values, "grid row(s) " + ", ".join(grid_ids[:4]))
    found = grid.by_labels(row) if grid else None
    return found or Evidence("nothing found", [])


class Masters:
    def __init__(self, folder=None):
        folder = folder or os.path.join(ROOT, "master")
        self.makes = pf.master_names(os.path.join(folder, "make_model_master.xlsx"))
        self.dated = f"{datetime.datetime.fromtimestamp(os.path.getmtime(os.path.join(folder, 'make_model_master.xlsx'))):%d %b %Y}"
        from openpyxl import load_workbook
        wb = load_workbook(os.path.join(folder, "rto_master.xlsx"), read_only=True, data_only=True)
        rows = wb.worksheets[0].iter_rows(values_only=True)
        header = [str(c or "").strip().upper() for c in next(rows)]
        at = header.index("RTO NAME")
        self.rtos = {str(r[at]) for r in rows if len(r) > at and r[at] is not None}
        wb.close()

    def known(self, column, value):
        names = self.makes if column == "new_vehicle_makes" else self.rtos
        tokens = [t.strip() for t in str(value).split(",") if t.strip()]
        return bool(tokens) and (value in names or all(t in names for t in tokens))


def words(text):
    return {w for w in re.findall(r"[a-z0-9]+", str(text).lower()) if len(w) > 2 and not GENERIC.match(w)}


def written(evidence, found):
    """the words of `found` the evidence says, in sorted order"""
    held = set(re.findall(r"[a-z0-9]+", evidence.text.lower()))
    return sorted(w for w in found if w in held)


def judge(column, ours, theirs, row, evidence, masters, names_in_use=frozenset()):
    """(verdict, why) for one changed value of one upload row; `row` is the tester's row. A match found only by searching the
    grid for labels is too coarse to take a side: it stays 'cannot tell'."""
    verdict, why = _judge(column, ours, theirs, row, evidence, masters, names_in_use)
    if evidence.source == "label search" and verdict in (SUPPORTS, OURS):
        return UNSURE, f"{why} - found by labels only: check"
    return verdict, why


def _judge(column, ours, theirs, row, evidence, masters, names_in_use):
    if column in NOT_FROM_GRID:
        return NOT_GRID, "a portal field, not read from the grid"
    if column in PAYOUTS:
        payin = as_number(row.get(PAYOUTS[column], ""))
        value = as_number(theirs)
        if payin is not None and value is not None and abs(value - max(payin - 7, 0)) > 1e-6:
            return BREAKS, f"payout must be payin - 7, floor 0: payin {payin:g} gives {max(payin - 7, 0):g}, theirs {value:g}"
        return NOT_GRID, "the payout follows the payin"
    if column in RATES:
        mine, other = as_number(ours), as_number(theirs)
        if other is None:
            return BREAKS, "not a number"
        if other < 0:
            return BREAKS, "a negative rate"
        in_theirs, in_ours = has(evidence.numbers, other), mine is not None and has(evidence.numbers, mine)
        if other == 0 and DECLINE.search(evidence.text):
            return SUPPORTS, "the grid text declines it"
        if in_theirs and not in_ours:
            return SUPPORTS, f"{other:g} is written there, {mine:g} is not"
        if in_ours and not in_theirs:
            return OURS, f"{mine:g} is written there, {other:g} is not"
        if in_ours and in_theirs:
            return UNSURE, f"both {mine:g} and {other:g} are written there: which applies?"
        mods = [float(a or b) for a, b in CHANGE_WORDS.findall(evidence.text)]
        for m in mods:
            if any(has(evidence.numbers, other + s * m) for s in (1, -1)):
                return UNSURE, f"{other:g} would be a written rate with the note's {m:g}: check the note"
        return UNSURE, "neither value is written in the evidence"
    if column == "new_vehicle_makes":
        if not masters.known(column, theirs):
            return NOT_MASTER, f"their name is not in the make master dated {masters.dated} (a name must be there verbatim; a newer export may hold it)"
        dropped = written(evidence, words(ours) - words(theirs)) if NEW_MAPPING not in ours.lower() else []
        if dropped:
            return OURS, f"the grid row says '{', '.join(dropped)}', which their group leaves out"
        return MASTER, "their name is in the master (their choice of group)"
    if column == "new_rto_list":
        tokens = [t.strip() for t in theirs.split(",") if t.strip()]
        if tokens and all(t in masters.rtos or t in names_in_use or fold(t) in fold(evidence.text) for t in tokens):
            return MASTER, "every name of theirs is in the RTO master, the grid or our upload (their grouping)"
        return NOT_MASTER, "a name of theirs is neither in the RTO master, the grid nor our upload"
    if column in RANGES:
        mine, other = as_number(ours), as_number(theirs)
        if other is None:
            return BREAKS, "not a number"
        lo, hi = column.replace("_max", "_min"), column.replace("_min", "_max")
        a, b = as_number(row.get(lo, "")), as_number(row.get(hi, ""))
        if a is not None and b is not None and not a < b:
            return BREAKS, "min is not below max"
        edge = lambda x: has(evidence.numbers, x) or has(evidence.numbers, round(x - 0.01, 6))
        if edge(other) and not (mine is not None and edge(mine)):
            return SUPPORTS, f"{other:g} is a bound written there"
        if mine is not None and edge(mine) and not edge(other):
            return OURS, f"{mine:g} is a bound written there"
        return UNSURE, "the bound cannot be read from the evidence"
    if column in FLAGS:
        if str(row.get("sub_product", "")).strip().upper() == "STP" and column in ("is_ncb", "is_zd") and theirs.strip().upper() != "NA":
            return BREAKS, "STP rows have NA in is_ncb and is_zd"
        return UNSURE, "a Yes / No condition: read the note"
    added, removed = words(theirs) - words(ours), words(ours) - words(theirs)
    in_added, in_removed = written(evidence, added), written(evidence, removed)
    if added and len(in_added) == len(added) and not in_removed:
        return SUPPORTS, f"the words they added are written there ({', '.join(in_added)[:60]})"
    if in_removed and not in_added:
        return OURS, f"the grid row says '{', '.join(in_removed)[:60]}', which they removed"
    return UNSURE, "the grid row does not settle their text"
