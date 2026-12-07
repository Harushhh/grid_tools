"""schema_ref - what a proposal is checked AGAINST (Phase 3 of PLAN_90_AUTOMATION.md, 6 Dec 2026).  Read-only, standard library only.

  MasterSchema      the upload's columns and the values of its closed columns, read from MASTER_SCHEMA.md (the document is the authority, a test compares the columns it names with the
                    OUTPUT_COLUMNS of every converter).  `problems()` refuses a column the upload does not have, a pricing column (a rate only ever comes from the grid), a value outside a
                    closed column (pi_type, po_type, policy_type, is_ncb / is_cpa / is_zd), a date that is not DD/MM/YYYY, a po_type that does not mirror pi_type and an STP row whose
                    is_ncb / is_zd is not NA.
  Profile           tools\\insurer_review\\profiles\\<insurer>.json: the insurer's converter file(s), the columns only the person writes, how its names are made, where its logic lives.
  approved_examples the approved entries of the registry (one insurer's namespace and the global one) nearest to a note: the few-shot examples of the models and the precedents of a decision.
  load_master_names the portal master of make / model groups or RTO groups as the insurer's OWN converter reads it (its _find_master / _read_master): the list a proposed name must come from.
"""
import datetime
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import common
import guards

ROOT = guards.ROOT
SCHEMA_MD = os.path.join(ROOT, "MASTER_SCHEMA.md")
PROFILES = os.path.join(ROOT, "tools", "insurer_review", "profiles")
PROFILE_FORMAT = "insurer_review_profile.v2"
INSURERS = ("godigit", "icici", "indusind", "liberty", "magma", "rsa", "sbi", "shriram", "united")      # the file names under tools\insurer_review\profiles

# the closed columns of the upload, with the words the document uses for them (a value of this table that MASTER_SCHEMA.md does not name makes `load` refuse the document: the table cannot drift)
ENUMS = {
    "pi_type": ("On TP", "On OD", "On Net"),
    "po_type": ("On TP", "On OD", "On Net"),
    "policy_type": ("Renew", "New"),
    "is_ncb": ("Yes", "No", "NA"),
    "is_cpa": ("Yes", "No", "NA"),
    "is_zd": ("Yes", "No", "NA"),
}
DATE_COLUMNS = ("from_date", "to_date")
DATE = re.compile(r"^\d{2}/\d{2}/\d{4}$")                       # dates are DD/MM/YYYY (guardrail 3)
PRICING = re.compile(r"^(?:pi|po)_")                            # pi_* and po_*: the payin / payout side; tariff_* is the discount band (only a family that reads one may name it)

_TOKEN = re.compile(r"`([^`]+)`")
_NAME = re.compile(r"^[a-z][a-z0-9]*(?:_[a-z0-9]+)*$")
_LEAD = re.compile(r"^- ((?:`[^`]+`(?:\s*(?:/|,|and)\s*)?)+)")  # a top-level bullet that opens with the column(s) it is about


class SchemaError(ValueError):
    pass


def is_pricing(column):
    return bool(PRICING.match(str(column)))


def _expand(token):
    """a `token` of the document -> the column names it stands for: `vehicle_age_min/max` -> both, `pi_tp_2..5` -> four, a plain name -> itself, anything else (a value, a wildcard) -> none"""
    if "/" in token:
        head, *tails = [t.strip() for t in token.split("/")]
        if _NAME.match(head) and "_" in head and all(re.fullmatch(r"[a-z0-9]+", t) for t in tails):
            stem = head.rsplit("_", 1)[0]
            return {head} | {f"{stem}_{t}" for t in tails}
        return set()
    m = re.fullmatch(r"([a-z][a-z0-9_]*?)(\d+)\.\.(\d+)", token)
    if m:
        return {f"{m.group(1)}{n}" for n in range(int(m.group(2)), int(m.group(3)) + 1)}
    return {token} if _NAME.match(token) else set()


class MasterSchema:
    def __init__(self, columns, enums=None):
        self.columns = frozenset(columns)
        self.enums = {c: tuple(v) for c, v in (ENUMS if enums is None else enums).items()}
        self.pricing = frozenset(c for c in self.columns if is_pricing(c))

    @classmethod
    def load(cls, path=SCHEMA_MD):
        try:
            with open(path, encoding="utf-8") as fh:
                text = fh.read()
            part1 = text[text.index("## Part 1"):text.index("## Part 2")]
            part3 = text[text.index("## Part 3"):text.index("## Part 4")]
        except (OSError, ValueError) as e:
            raise SchemaError(f"{path} is not the MASTER_SCHEMA document (Part 1 .. Part 4 not found: {e})")
        columns = set()
        for line in part1.splitlines():
            m = _LEAD.match(line)
            if m:
                for token in _TOKEN.findall(m.group(1)):
                    columns |= _expand(token)
        columns |= set(re.findall(r"`((?:pi|po)_(?:tp|od|net)_rate)`", part1))               # the three rate columns are named inside the pi_type bullets
        for line in part3.splitlines():
            if line.startswith("| `"):
                for token in _TOKEN.findall(line.split("|")[1]):
                    columns |= _expand(token)
        named = set(_TOKEN.findall(part1))
        for column, values in ENUMS.items():
            if column not in columns:
                raise SchemaError(f"{path}: the closed column {column!r} is not named in the schema document")
            missing = [v for v in values if v not in named]
            if missing:
                raise SchemaError(f"{path}: the value(s) {missing} of {column} are not named in the schema document (the enum table of schema_ref.py has drifted)")
        return cls(columns)

    def problems(self, columns=(), values=None, allowed=None):
        """what is wrong with naming these columns (and giving these values) in a proposal; [] = fine.  `allowed` = the columns the proposing family may touch at all"""
        out = []
        names = list(columns) + list((values or {}).keys())
        for c in dict.fromkeys(names):
            if c not in self.columns:
                out.append(f"{c!r} is not a column of the upload (MASTER_SCHEMA.md)")
            elif c in self.pricing:
                out.append(f"{c} is a pricing column: a rate only ever comes from the grid, never from a proposal")
            elif allowed is not None and c not in allowed:
                out.append(f"{c} is not a column this kind of proposal may touch (allowed: {sorted(allowed) or 'none'})")
        v = values or {}
        for c, value in v.items():
            if c in self.enums and str(value).strip().lower() not in {x.lower() for x in self.enums[c]}:
                out.append(f"{c} = {value!r} is not one of {list(self.enums[c])}")
            if c in DATE_COLUMNS and not DATE.match(str(value)):
                out.append(f"{c} = {value!r}: dates are DD/MM/YYYY")
        if "po_type" in v and "pi_type" in v and str(v["po_type"]).strip().lower() != str(v["pi_type"]).strip().lower():
            out.append("po_type must mirror pi_type")
        if str(v.get("sub_product", "")).strip().upper() == "STP":
            out += [f"an STP row has NA in {f}, not {v[f]!r}" for f in ("is_ncb", "is_zd") if f in v and str(v[f]).strip().upper() != "NA"]
        return out


# ------------------------------------------------------------------ the insurer's profile
class Profile:
    def __init__(self, d):
        self.d = d
        self.insurer = d["insurer"]
        self.display_name = d.get("display_name", d["insurer"])
        self.scripts = [s["file"] for s in d["scripts"]]
        self.user_managed = tuple(d.get("user_managed_columns") or ())
        self.naming = d.get("naming") or ""
        self.topics = [t.get("topic", "") for t in d.get("where_logic_lives") or [] if isinstance(t, dict)]
        # an RTO column typed into the grid is written exactly as typed (Go Digit, Shriram): a name in it is never questioned (the user, 2 Dec 2026)
        self.rto_as_typed = bool(re.search(r"exactly as typed", self.naming, re.I))


def load_profile(insurer, folder=PROFILES):
    path = os.path.join(folder, f"{insurer}.json")
    try:
        import json
        with open(path, encoding="utf-8") as fh:
            d = json.load(fh)
    except (OSError, ValueError) as e:
        raise SchemaError(f"the profile of {insurer} cannot be read ({path}: {e})")
    if not (isinstance(d, dict) and d.get("format") == PROFILE_FORMAT and d.get("insurer") == insurer and isinstance(d.get("scripts"), list) and d["scripts"]
            and all(isinstance(s, dict) and isinstance(s.get("file"), str) for s in d["scripts"])):
        raise SchemaError(f"{path} is not a {PROFILE_FORMAT} profile of {insurer}")
    return Profile(d)


# ------------------------------------------------------------------ the approved entries of the registry
def _tokens(text):
    return set(re.findall(r"[a-z0-9]+", str(text).lower()))


def similarity(a, b):
    ta, tb = _tokens(a), _tokens(b)
    return len(ta & tb) / len(ta | tb) if ta | tb else 0.0


def approved_examples(rules, section, actions=None, near="", k=6):
    """The approved entries of one section of a grid_core.rules.Rules (already limited to the insurer's namespace and the global one, approved ones only), the nearest to `near` first,
    ties by id: [{id, namespace, action, text, to, explanation}].  A proposal is never an example: only an entry a person approved is."""
    out = []
    for namespace, e in rules.of(section):
        d = e["data"]
        if actions is not None and d.get("action") not in actions:
            continue
        out.append(dict(id=e["id"], namespace=namespace, action=d.get("action"), text=d.get("text") or d.get("from") or "", to=d.get("to"), explanation=e.get("explanation") or ""))
    out.sort(key=lambda x: (-similarity(near, x["text"]), x["id"]))
    return out[:k]


# ------------------------------------------------------------------ the portal masters
class MasterUnavailable(RuntimeError):
    pass


def load_master_names(profile, kind, folder=None):
    """-> ({group name: entries}, {file, modified, names}) of the make / model master ('makes') or the RTO master ('rto'), read by the insurer's own converter from the exported workbooks
    (never the portal's API: nothing here leaves the machine).  A missing workbook is a MasterUnavailable, never an empty list."""
    mod = common.load_converter(profile.scripts[0])
    where = folder or os.environ.get("GRID_MASTER_DIR") or mod.MASTER_DIR
    words = ("make", "model", "master") if kind == "makes" else ("rto", "master")
    path = mod._find_master(where, words)
    if not path:
        raise MasterUnavailable(f"no {'make / model' if kind == 'makes' else 'RTO'} master workbook in {where}")
    try:
        names = mod._read_master(path)
    except Exception as e:
        raise MasterUnavailable(f"the master workbook {os.path.basename(path)} cannot be read ({type(e).__name__}: {e})")
    modified = datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d")
    return names, {"file": os.path.basename(path), "modified": modified, "names": len(names)}
