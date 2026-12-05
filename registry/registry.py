"""The unified rule registry - Phase 1 of PLAN_90_AUTOMATION.md.

One canonical file, registry\\rules_registry.json, for what the person has decided, in four sections per insurer:

  aliases         a name the master lacks: mapped to master names, or kept as it is
  wording_rules   how a wording is read (the learned CD1 readings) and what holds a flagged note back (the blocker patterns)
  standing_notes  what the person said about a note of a grid: no action, an explanation, keep it flagged, a ruling
  qa_overrides    answers already given: a converter's question, a stop, a tester's correction

What the file never holds: a rate (rates only come from the grid), a cell address (a place in a grid is named by labels),
or anything a model approved (`approved.by` is `user` or `repo`; nothing else passes validate()).

The file is canonical bytes - one entry per line, sorted by id, no clock - so a second migration changes nothing and a
change shows up as a clean diff.  Standard library only.

The key functions (fold_name, note_key, keep_key, fold_note, fold_key) are ports of the web app's (webapp\\src\\memory.js);
tests\\registry_tests.py runs the same strings through Node and through this module and demands equal results."""
import copy
import hashlib
import importlib.util
import json
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DEFAULT_PATH = os.path.join(HERE, "rules_registry.json")
LINT_PATH = os.path.join(ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")

SCHEMA = "rules_registry.v1"
GLOBAL = "*"
INSURERS = ("godigit", "icici", "indusind", "liberty", "magma", "rsa", "sbi", "shriram", "united")   # the file names under tools\insurer_review\profiles
SECTIONS = ("aliases", "wording_rules", "standing_notes", "qa_overrides")
PREFIX = {"aliases": "al", "wording_rules": "wr", "standing_notes": "sn", "qa_overrides": "qa"}
STATUSES = ("approved", "unreviewed", "disabled")
APPROVERS = ("user", "repo")                      # a model is never an approver
STORES = ("webapp_memory", "wording_proposer", "feedback", "preflight", "blockers", "manual")
TEXT_LIMIT = 5000                                 # as webapp\src\memory.js accepts a rule's text
RATE_KEYS = frozenset({"payin", "payout", "pi", "po", "rate", "rates", "commission", "commission_pct", "percent", "percentage"})
ENTRY_KEYS = frozenset({"id", "key", "status", "scope", "data", "explanation", "approved", "created", "sources"})
DATE = re.compile(r"^(\d{4}-\d{2}-\d{2})?$")


class RegistryError(ValueError):
    """a problem with the registry as a whole; `problems` lists each one"""

    def __init__(self, message, problems=()):
        super().__init__(message)
        self.problems = list(problems)


class InvalidEntry(RegistryError):
    """an entry that cannot be added: it breaks the schema or a guardrail"""


class Conflict(RegistryError):
    """the same identity with different data or status: nobody picks silently"""


# ------------------------------------------------------------------ the web app's text keys, ported
_WS = "\t\n\u000b\u000c\r    -     　﻿"       # what JavaScript's trim() and \s mean
_WS_RUN = re.compile("[" + _WS + "]+")
_TRIM = re.compile("^[" + _WS + "]+|[" + _WS + "]+\\Z")                                           # \Z: JavaScript's $ does not stop before a final newline
_STATES = "AN|AP|AR|AS|BR|CG|CH|DD|DL|DN|GA|GJ|HP|HR|JH|JK|KA|KL|LA|LD|MH|ML|MN|MP|MZ|NL|OD|OR|PB|PY|RJ|SK|TG|TN|TR|TS|UA|UK|UP|WB"
_STATE_CODE = re.compile(r"\b(?:" + _STATES + r")[" + _WS + r"]*-?[" + _WS + r"]*[0-9]{1,3}\b", re.ASCII)
_CODE_LIST = re.compile(r"\b[0-9]{1,3}(?:[" + _WS + r"]*[,/&][" + _WS + r"]*[0-9]{1,3}){2,}\b", re.ASCII)
_NUMBER = re.compile(r"[0-9]+(?:\.[0-9]+)?")


def _text(s):
    return "" if s is None else str(s)


def fold_name(s):
    """the master's comparison of names: capitals, stray leading or trailing '_' and spaces ignored"""
    return re.sub(r"^[ _]+|[ _]+\Z", "", _TRIM.sub("", _text(s))).lower()


def note_key(s):
    """a note without spaces, punctuation and capitals"""
    return re.sub(r"[^a-z0-9]+", "", _text(s).lower())


def keep_key(s):
    """a kept note's text: only capitals and runs of spaces ignored, so a changed number is another note"""
    return _TRIM.sub("", _WS_RUN.sub(" ", _text(s))).lower()


def fold_note(text):
    """a note with its numbers folded to '#' (an RTO code and a list of three or more numbers stay: another RTO is another note)"""
    kept = []

    def hold(m):
        kept.append(m.group(0))
        return "\x01" + "k" * len(kept) + "\x01"

    t = _WS_RUN.sub(" ", _text(text))
    t = _CODE_LIST.sub(hold, t)
    t = _STATE_CODE.sub(hold, t)
    t = _NUMBER.sub("#", t)
    return re.sub("\x01(k+)\x01", lambda m: kept[len(m.group(1)) - 1], t)


def fold_key(s):
    return note_key(fold_note(s))


# ------------------------------------------------------------------ identity
def identity(section, data):
    """what a lookup compares: the entry's key (the same text means the same entry, whatever the date or the person's words)"""
    try:
        if section == "aliases":
            parts = [data["action"], data["name_kind"], fold_name(data["from"])]
            if data.get("column"):
                parts.append("column=" + data["column"])
            if data.get("products"):
                parts.append("products=" + ",".join(sorted(data["products"])))
            if data.get("sub_products"):
                parts.append("sub_products=" + ",".join(sorted(data["sub_products"])))
            return "|".join(parts)
        if section == "standing_notes":
            action = data["action"]
            if action == "ignore":
                folded = fold_key(data["text"])
                if not folded:
                    raise InvalidEntry("the note has no words once its numbers are folded: it cannot be told from any other such note")
                return "ignore|" + folded
            if action in ("explain", "standing_reason"):
                return action + "|" + note_key(data["text"])
            if action == "keep_flagged":
                return "keep_flagged|" + keep_key(data["text"])
            if action == "ruling":
                return "ruling|" + data["pattern"].strip().lower()
        elif section == "wording_rules":
            if data["kind"] == "cd1_reading":
                return "cd1_reading|" + data["rule"]["shape"]
            if data["kind"] == "blocker_pattern":
                return "blocker_pattern|" + data["pattern"]
        elif section == "qa_overrides":
            kind = data["kind"]
            if kind == "answer":
                return "answer|" + (data.get("fp") or "") + "|" + data["question"]
            if kind == "failure_note":
                return "failure_note|" + data["match"]
            if kind == "qa_correction":
                return "qa_correction|" + data["id"]
    except (KeyError, TypeError, AttributeError) as e:
        raise InvalidEntry(f"cannot form the identity of a {section} entry: {e!r}")
    raise InvalidEntry(f"unknown {section} entry shape")


def decision(section, data):
    """the part of an entry's data that carries the decision. The rest only spells the identity (capitals, spaces), so another spelling
    of the same entry merges, and another decision under the same identity is a Conflict"""
    if section == "aliases":
        return {"to": data.get("to"), "template": data.get("template")}
    if section == "standing_notes":
        return {k: data.get(k) for k in ("ruling", "resolver", "date", "reason")}
    if section == "wording_rules":
        return {k: data.get(k) for k in ("rule", "category", "order")}
    return {k: data.get(k) for k in ("answer", "decision", "what", "column", "rows", "grid_check", "note")}


def make_id(section, insurer, script, key):
    """stable under edits of the payload: it hashes where the entry applies and what it is about, nothing else"""
    raw = "\x1f".join((section, insurer, script or "", key))
    return PREFIX[section] + "-" + hashlib.sha256(raw.encode("utf-8")).hexdigest()[:12]


# ------------------------------------------------------------------ validation
_LINT = None


def _lint():
    """the cell-reference lint of the project, loaded by path as learn.py and the tests load it; no lint, no registry (fail closed)"""
    global _LINT
    if _LINT is None:
        if not os.path.isfile(LINT_PATH):
            raise RegistryError(f"the cell-reference lint is missing: {LINT_PATH}")
        spec = importlib.util.spec_from_file_location("cellref_lint", LINT_PATH)
        module = importlib.util.module_from_spec(spec)
        sys.modules.setdefault("cellref_lint", module)
        spec.loader.exec_module(module)
        _LINT = module
    return _LINT


def _leaves(value, path=""):
    if isinstance(value, str):
        yield (path or "text"), value
    elif isinstance(value, dict):
        for k in sorted(value, key=str):
            yield from _leaves(value[k], f"{path}.{k}" if path else str(k))
    elif isinstance(value, list):
        for i, v in enumerate(value):
            yield from _leaves(v, f"{path}[{i}]")


def _rate_key_paths(value, path=""):
    if isinstance(value, dict):
        for k in sorted(value, key=str):
            here = f"{path}.{k}" if path else str(k)
            if str(k).lower() in RATE_KEYS:
                yield here
            yield from _rate_key_paths(value[k], here)
    elif isinstance(value, list):
        for i, v in enumerate(value):
            yield from _rate_key_paths(v, f"{path}[{i}]")


def _filled(x):
    return isinstance(x, str) and x.strip() != ""


def _keys(data, allowed, p):
    extra = sorted(set(data) - set(allowed))
    if extra:
        p.append(f"data has fields the schema does not know: {extra}")


def _regex_problem(pattern):
    try:
        re.compile(pattern, re.I)
    except re.error as e:
        return f"the pattern is not a regular expression ({e})"
    return None


def _text_problems(path, text):
    """a text that is too long, or that names a place in a grid by an address (the project's cell-reference lint)"""
    p = []
    if len(text) >= TEXT_LIMIT:
        p.append(f"{path}: a text of {len(text)} characters (the limit is {TEXT_LIMIT})")
    for hit in _lint().find(text):
        p.append(f"{path}: {hit.kind} '{hit.token}' (a place in a grid is named by its labels, never by an address)")
    return p


def data_problems(section, data):
    """what is wrong with the `data` of one entry (its shape, its texts, the guardrails); an empty list = fine"""
    p = []
    if not isinstance(data, dict):
        return ["data is not an object"]
    if section == "aliases":
        _keys(data, {"action", "name_kind", "from", "to", "template", "column", "products", "sub_products"}, p)
        if data.get("action") not in ("map", "keep"):
            p.append("action must be map or keep")
        if data.get("name_kind") not in ("rto", "makes", "text"):
            p.append("name_kind must be rto, makes or text")
        if not _filled(data.get("from")) or not fold_name(data.get("from")):
            p.append("from is empty")
        if data.get("action") == "map":
            if not _filled(data.get("to")):
                p.append("a map needs a to")
            t = data.get("template")
            if t is not None and not (isinstance(t, dict) and set(t) == {"from", "to"} and _filled(t["from"]) and _filled(t["to"])):
                p.append("template must be {from, to}")
        elif "to" in data or "template" in data:
            p.append("a keep has no to and no template")
        if "column" in data and not _filled(data["column"]):
            p.append("column must be a text")
        for k in ("products", "sub_products"):
            v = data.get(k)
            if v is not None and not (isinstance(v, list) and all(_filled(x) for x in v)):
                p.append(f"{k} must be a list of texts")
    elif section == "standing_notes":
        action = data.get("action")
        if action in ("ignore", "explain", "keep_flagged"):
            _keys(data, {"action", "text"}, p)
        elif action == "standing_reason":
            _keys(data, {"action", "text", "reason"}, p)
            if not _filled(data.get("reason")):
                p.append("a standing reason needs a reason")
        elif action == "ruling":
            _keys(data, {"action", "pattern", "ruling", "resolver", "date"}, p)
            if not _filled(data.get("pattern")):
                p.append("a ruling needs a pattern")
            else:
                bad = _regex_problem(data["pattern"])
                if bad:
                    p.append(bad)
            if not _filled(data.get("ruling")):
                p.append("a ruling needs the ruling")
            for k in ("resolver", "date"):
                if not isinstance(data.get(k), str):
                    p.append(f"{k} must be a text")
        else:
            p.append("action must be ignore, explain, keep_flagged, standing_reason or ruling")
        if action != "ruling" and (not _filled(data.get("text")) or not note_key(data.get("text"))):
            p.append("text is empty")
    elif section == "wording_rules":
        kind = data.get("kind")
        if kind == "cd1_reading":
            _keys(data, {"kind", "rule"}, p)
            rule = data.get("rule")
            if not (isinstance(rule, dict) and _filled(rule.get("id")) and _filled(rule.get("shape")) and rule.get("family") == "cd1"):
                p.append("a cd1 reading needs the whole rule (id, family cd1, shape)")
        elif kind == "blocker_pattern":
            _keys(data, {"kind", "pattern", "category", "order"}, p)
            if not _filled(data.get("pattern")):
                p.append("a blocker pattern needs a pattern")
            else:
                bad = _regex_problem(data["pattern"])
                if bad:
                    p.append(bad)
            if not _filled(data.get("category")):
                p.append("a blocker pattern needs a category")
            if type(data.get("order")) is not int or data["order"] < 1:
                p.append("order must be a whole number from 1")
        else:
            p.append("kind must be cd1_reading or blocker_pattern")
    elif section == "qa_overrides":
        kind = data.get("kind")
        if kind == "answer":
            _keys(data, {"kind", "question", "fp", "answer", "problem"}, p)
            if not _filled(data.get("question")):
                p.append("an answer needs the question's text")
            if data.get("fp") is not None and not _filled(data.get("fp")):
                p.append("fp must be a text or null")
            if "problem" in data and not isinstance(data["problem"], str):
                p.append("problem must be a text")
            a = data.get("answer")
            if isinstance(a, dict) and a.get("kind") == "choose" and set(a) == {"kind", "labels"}:
                if not (isinstance(a["labels"], list) and a["labels"] and all(_filled(x) for x in a["labels"])):
                    p.append("a choose answer needs its labels")
            elif isinstance(a, dict) and a.get("kind") == "text" and set(a) == {"kind", "text"}:
                if not isinstance(a["text"], str):
                    p.append("a text answer needs its text")
            else:
                p.append("answer must be {kind: choose, labels} or {kind: text, text}")
        elif kind == "failure_note":
            _keys(data, {"kind", "error", "match"}, p)
            if not _filled(data.get("error")) or not _filled(data.get("match")):
                p.append("a failure note needs the error and its normalised text")
        elif kind == "qa_correction":
            _keys(data, {"kind", "id", "decision", "what", "column", "rows", "grid_check", "note"}, p)
            if not _filled(data.get("id")):
                p.append("a correction needs its review id")
            if data.get("decision") not in ("approve", "slip"):
                p.append("decision must be approve or slip")
            for k in ("what", "column", "grid_check", "note"):
                if not isinstance(data.get(k), str):
                    p.append(f"{k} must be a text")
            if type(data.get("rows")) is not int or data["rows"] < 0:
                p.append("rows must be a whole number")
        else:
            p.append("kind must be answer, failure_note or qa_correction")
    else:
        return [f"unknown section {section!r}"]
    if p:
        return p
    for path, text in _leaves(data):
        p += _text_problems(path, text)
    if not (section == "wording_rules" and data.get("kind") == "cd1_reading"):       # a learned reading is kept verbatim and re-proved by the converter's own loader
        for path in _rate_key_paths(data):
            p.append(f"{path}: a rate key (rates only come from the grid)")
    return p


def entry_problems(insurer, section, e):
    """everything wrong with one entry of the file"""
    if not isinstance(e, dict):
        return ["the entry is not an object"]
    if set(e) != ENTRY_KEYS:
        return [f"the fields differ from the schema: missing {sorted(ENTRY_KEYS - set(e))}, unknown {sorted(set(e) - ENTRY_KEYS)}"]
    p = []
    status, approved = e["status"], e["approved"]
    if status not in STATUSES:
        p.append(f"status {status!r} is not one of {STATUSES}")
    if approved is None:
        if status == "approved":
            p.append("an approved entry says who approved it")
    elif not (isinstance(approved, dict) and set(approved) == {"by", "on"} and approved["by"] in APPROVERS
              and isinstance(approved["on"], str) and DATE.match(approved["on"])):
        p.append(f"approved must be null or {{by: one of {APPROVERS}, on: a date or empty}} (a model never approves)")
    elif status == "unreviewed":
        p.append("an unreviewed entry has no approver")
    scope = e["scope"]
    if not (isinstance(scope, dict) and set(scope) == {"script"} and (scope["script"] is None or _filled(scope["script"]))):
        p.append("scope must be {script: converter id or null}")
    if not (isinstance(e["created"], str) and DATE.match(e["created"])):
        p.append("created must be a date or empty")
    if not isinstance(e["explanation"], str):
        p.append("explanation must be a text")
    else:
        p += _text_problems("explanation", e["explanation"])
    src = e["sources"]
    if not (isinstance(src, list) and src and all(isinstance(s, dict) and set(s) == {"store", "ref", "legacy_kind"} and s["store"] in STORES
                                                  and _filled(s["ref"]) and isinstance(s["legacy_kind"], str) for s in src)):
        p.append(f"sources must be a list of {{store (one of {STORES}), ref, legacy_kind}}, at least one")
    d = data_problems(section, e["data"])
    p += d
    if not d and not p:
        try:
            key = identity(section, e["data"])
        except InvalidEntry as ex:
            p.append(str(ex))
        else:
            if e["key"] != key:
                p.append(f"key {e['key']!r} is not the identity of its data ({key!r})")
            script = scope["script"] if isinstance(scope, dict) else None
            if e["id"] != make_id(section, insurer, script, e["key"]):
                p.append("id does not match insurer, section, script and key")
    return p


def validate(doc):
    """every problem of a whole registry document (a list of sentences); an empty list = valid"""
    if not isinstance(doc, dict):
        return ["the document is not an object"]
    p = []
    if set(doc) != {"schema", "taxonomy", "insurers"}:
        p.append(f"top-level fields differ from the schema: {sorted(doc)}")
    if doc.get("schema") != SCHEMA:
        p.append(f"schema is {doc.get('schema')!r}, this loader reads {SCHEMA!r}")
    cats, tax = {}, doc.get("taxonomy")
    if not (isinstance(tax, dict) and set(tax) == {"blocker_categories"} and isinstance(tax["blocker_categories"], dict)):
        p.append("taxonomy must be {blocker_categories: {...}}")
    else:
        cats = tax["blocker_categories"]
        for cid, c in cats.items():
            if not (isinstance(c, dict) and set(c) == {"label", "next", "resolver"} and all(isinstance(v, str) for v in c.values())):
                p.append(f"taxonomy: category {cid!r} must be {{label, next, resolver}} texts")
    insurers = doc.get("insurers")
    if not isinstance(insurers, dict):
        return p + ["insurers must be an object"]
    ids, keys, orders = set(), set(), {}
    for name, block in insurers.items():
        if name not in (GLOBAL,) + INSURERS:
            p.append(f"{name}: not a namespace of this schema ('*' or one of {INSURERS})")
            continue
        if not (isinstance(block, dict) and set(block) == set(SECTIONS) and all(isinstance(block[s], list) for s in SECTIONS)):
            p.append(f"{name}: must hold exactly the four lists {SECTIONS}")
            continue
        for section in SECTIONS:
            for e in block[section]:
                label = f"{name}/{section}/{e.get('id') if isinstance(e, dict) else '?'}"
                p += [f"{label}: {x}" for x in entry_problems(name, section, e)]
                if not isinstance(e, dict) or set(e) != ENTRY_KEYS:
                    continue
                if e["id"] in ids:
                    p.append(f"{label}: the id is used twice")
                ids.add(e["id"])
                ident = (name, section, (e["scope"] or {}).get("script") if isinstance(e["scope"], dict) else None, e["key"])
                if ident in keys:
                    p.append(f"{label}: two entries for one identity ({e['key']!r})")
                keys.add(ident)
                d = e["data"]
                if section == "wording_rules" and isinstance(d, dict) and d.get("kind") == "blocker_pattern":
                    if d.get("category") not in cats:
                        p.append(f"{label}: category {d.get('category')!r} is not in the taxonomy")
                    if d.get("order") in orders:
                        p.append(f"{label}: order {d.get('order')} is also used by {orders[d['order']]}")
                    orders[d.get("order")] = label
    return p


# ------------------------------------------------------------------ the file
def empty_doc():
    return {"schema": SCHEMA, "taxonomy": {"blocker_categories": {}},
            "insurers": {n: {s: [] for s in SECTIONS} for n in (GLOBAL,) + INSURERS}}


def _compact(o):
    return json.dumps(o, sort_keys=True, ensure_ascii=False, separators=(",", ":"))


def dumps(doc):
    """canonical bytes: every namespace and list present, entries sorted by id, one entry per line, no clock"""
    cats = doc["taxonomy"]["blocker_categories"]
    cat_lines = ",\n".join(f"   {_compact(k)}: {_compact(cats[k])}" for k in sorted(cats))
    taxonomy = '{"blocker_categories": {\n' + cat_lines + "\n  }}" if cats else '{"blocker_categories": {}}'
    blocks = []
    for name in (GLOBAL,) + INSURERS:
        block = doc["insurers"].get(name) or {}
        lists = []
        for section in SECTIONS:
            entries = sorted(block.get(section, []), key=lambda e: e["id"])
            if entries:
                lists.append(f'   "{section}": [\n' + ",\n".join("    " + _compact(e) for e in entries) + "\n   ]")
            else:
                lists.append(f'   "{section}": []')
        blocks.append(f"  {_compact(name)}: {{\n" + ",\n".join(lists) + "\n  }")
    return ('{\n "schema": ' + _compact(doc["schema"]) + ',\n "taxonomy": ' + taxonomy + ',\n "insurers": {\n'
            + ",\n".join(blocks) + "\n }\n}\n")


def _inside(path, folder):
    path, folder = os.path.normcase(os.path.realpath(path)), os.path.normcase(os.path.realpath(folder))
    return path == folder or path.startswith(folder + os.sep)


class Registry:
    def __init__(self, doc=None):
        self.doc = doc if doc is not None else empty_doc()
        if isinstance(self.doc.get("insurers"), dict):                     # a namespace or list missing from a hand-edited file is an empty one
            for name in (GLOBAL,) + INSURERS:
                block = self.doc["insurers"].setdefault(name, {})
                for section in SECTIONS:
                    block.setdefault(section, [])

    @classmethod
    def load(cls, path=DEFAULT_PATH, *, missing_ok=False, check=True):
        if not os.path.exists(path):
            if missing_ok:
                return cls()
            raise RegistryError(f"{path} does not exist")
        with open(path, encoding="utf-8-sig") as fh:
            try:
                doc = json.load(fh)
            except ValueError as e:
                raise RegistryError(f"{path} is not valid JSON ({e})")
        if not isinstance(doc, dict):
            raise RegistryError(f"{path} is not a registry file")
        reg = cls(doc)
        if check:
            problems = reg.validate()
            if problems:
                raise RegistryError(f"{path} is not a valid registry: {problems[0]} (and {len(problems) - 1} more)", problems)
        return reg

    def validate(self):
        return validate(self.doc)

    def dumps(self):
        return dumps(self.doc)

    def save(self, path=DEFAULT_PATH):
        """validate, then write atomically; returns False when the file already holds exactly these bytes. Never into output\\."""
        problems = self.validate()
        if problems:
            raise RegistryError(f"refusing to write an invalid registry: {problems[0]} (and {len(problems) - 1} more)", problems)
        if _inside(path, os.path.join(ROOT, "output")):
            raise RegistryError("refusing to write inside output\\: that folder holds the uploads")
        text = self.dumps()
        if os.path.exists(path):
            with open(path, encoding="utf-8", newline="") as fh:
                if fh.read() == text:
                    return False
        folder = os.path.dirname(os.path.abspath(path))
        os.makedirs(folder, exist_ok=True)
        fd, tmp = tempfile.mkstemp(prefix=".rules_registry-", suffix=".tmp", dir=folder)
        try:
            with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(text)
            os.replace(tmp, path)
        except BaseException:
            if os.path.exists(tmp):
                os.remove(tmp)
            raise
        return True

    def set_blocker_categories(self, categories):
        for cid, c in categories.items():
            if not (isinstance(c, dict) and set(c) == {"label", "next", "resolver"} and all(isinstance(v, str) for v in c.values())):
                raise InvalidEntry(f"category {cid!r} must be {{label, next, resolver}} texts")
        self.doc["taxonomy"]["blocker_categories"] = copy.deepcopy(categories)

    def entries(self, insurer=None, section=None, status=None):
        """(insurer, section, entry) for every entry that matches"""
        for name in (GLOBAL,) + INSURERS:
            if insurer is not None and name != insurer:
                continue
            for sec in SECTIONS:
                if section is not None and sec != section:
                    continue
                for e in self.doc["insurers"][name][sec]:
                    if status is None or e["status"] == status:
                        yield name, sec, e

    def find(self, insurer, section, key, script=None):
        for e in self.doc["insurers"][insurer][section]:
            if e["key"] == key and e["scope"]["script"] == script:
                return e
        return None

    def add(self, insurer, section, data, *, approved, source, status="approved", script=None, explanation="", created=""):
        """-> ('added' | 'merged', entry).  The same identity with the same decision merges the sources (that is the deduplication; the first
        spelling of the text stays); the same identity with another decision or status raises Conflict - nobody picks silently."""
        if insurer not in (GLOBAL,) + INSURERS:
            raise InvalidEntry(f"unknown insurer {insurer!r}")
        if section not in SECTIONS:
            raise InvalidEntry(f"unknown section {section!r}")
        key = identity(section, data)
        entry = {"id": make_id(section, insurer, script, key), "key": key, "status": status, "scope": {"script": script},
                 "data": copy.deepcopy(data), "explanation": explanation or "", "approved": copy.deepcopy(approved),
                 "created": created or "", "sources": [dict(source)]}
        problems = entry_problems(insurer, section, entry)
        if not problems and section == "wording_rules" and data.get("kind") == "blocker_pattern" \
                and data["category"] not in self.doc["taxonomy"]["blocker_categories"]:
            problems.append(f"category {data['category']!r} is not in the taxonomy")
        if problems:
            raise InvalidEntry("; ".join(problems[:3]), problems)
        existing = next((x for x in self.doc["insurers"][insurer][section] if x["id"] == entry["id"]), None)
        if existing is None:
            self.doc["insurers"][insurer][section].append(entry)
            return "added", entry
        if decision(section, existing["data"]) != decision(section, entry["data"]) or existing["status"] != entry["status"]:
            raise Conflict(f"{insurer}/{section}: {key!r} is already there with another decision or status "
                           f"(kept: {_compact(existing['data'])[:160]}; offered: {_compact(entry['data'])[:160]})")
        for s in entry["sources"]:
            if s not in existing["sources"]:
                existing["sources"].append(s)
        existing["sources"].sort(key=lambda s: (s["store"], s["ref"], s["legacy_kind"]))
        if not existing["explanation"] and entry["explanation"]:
            existing["explanation"] = entry["explanation"]
        dates = [d for d in (existing["created"], entry["created"]) if d]
        existing["created"] = min(dates) if dates else ""
        return "merged", existing

    def counts(self):
        by_insurer = {n: {s: len(self.doc["insurers"][n][s]) for s in SECTIONS} for n in (GLOBAL,) + INSURERS}
        by_status, by_section = {}, {s: 0 for s in SECTIONS}
        for _, sec, e in self.entries():
            by_status[e["status"]] = by_status.get(e["status"], 0) + 1
            by_section[sec] += 1
        return {"total": sum(by_section.values()), "by_status": by_status, "by_section": by_section, "by_insurer": by_insurer,
                "blocker_categories": len(self.doc["taxonomy"]["blocker_categories"])}
