"""registry\\: the unified rule registry (Phase 1 of PLAN_90_AUTOMATION.md) - the schema and its guardrails, the identity keys (against the web app's own
JavaScript), deduplication, the canonical file, and the one-way import of the five legacy stores (migrate_legacy.py) on synthetic fixtures.
Everything is written to a temporary folder; nothing under output\\ (the suite checks that too).
Run:  .venv\\Scripts\\python.exe tests\\registry_tests.py"""
import contextlib
import copy
import fnmatch
import hashlib
import io
import json
import os
import pathlib
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import registry as R
from registry import migrate_legacy as ml

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def refused(call, exc=R.RegistryError):
    """the message of the error a call raises, or None when the call is accepted"""
    try:
        call()
    except exc as e:
        return str(e)
    return None


def sha(path):
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def ignored_by(path, lines):
    """a plain reading of .gitignore (no negations): does one of its lines hide this path (relative to the repository, '/' separated)?"""
    parts = path.split("/")
    for g in lines:
        g = g.strip()
        if not g or g.startswith(("#", "!")):
            continue
        dir_only = g.endswith("/")
        g = g.strip("/")
        candidates = ["/".join(parts[:i]) for i in range(1, len(parts) + 1)] if "/" in g else parts      # a line with a '/' inside is anchored to the root
        for i, c in enumerate(candidates):
            if fnmatch.fnmatch(c, g) and (not dir_only or i < len(candidates) - 1):
                return True
    return False


def tree_state(folder):
    """(relative path, size, mtime) of every file under a folder: the proof that nothing was written there"""
    out = []
    for d, _, files in os.walk(folder):
        for f in files:
            p = os.path.join(d, f)
            st = os.stat(p)
            out.append((os.path.relpath(p, folder), st.st_size, st.st_mtime_ns))
    return sorted(out)


OUTPUT_BEFORE = tree_state(os.path.join(ROOT, "output"))
OK = {"by": "user", "on": "2026-11-28"}
SRC = {"store": "manual", "ref": "registry_tests", "legacy_kind": ""}
ADDR = "B" + "12"          # a cell address, built at run time: the lint reads code too, and this file must hold none


def add(reg, insurer, section, data, **kw):
    kw.setdefault("approved", OK)
    kw.setdefault("source", SRC)
    return reg.add(insurer, section, data, **kw)


tmp = tempfile.mkdtemp(prefix="registry-tests-")

# ---------------------------------------------------------------- identity keys: the web app's own functions are the source of truth
GOLDEN = [  # (text, foldName, noteKey, keepKey, foldNote, foldKey) as webapp\src\memory.js gives them (taken from Node on 5 Dec 2026)
    ("  _Hello World_  ", "hello world", "helloworld", "_hello world_", " _Hello World_ ", "helloworld"),
    ("PO will be 5% less", "po will be 5% less", "powillbe5less", "po will be 5% less", "PO will be #% less", "powillbeless"),
    ("EXL RTO codes 03, 06, 18", "exl rto codes 03, 06, 18", "exlrtocodes030618", "exl rto codes 03, 06, 18", "EXL RTO codes 03, 06, 18", "exlrtocodes030618"),
    ("GCV 3W: the grid pays nothing for 'UP - Rest 3'", "gcv 3w: the grid pays nothing for 'up - rest 3'", "gcv3wthegridpaysnothingforuprest3",
     "gcv 3w: the grid pays nothing for 'up - rest 3'", "GCV #W: the grid pays nothing for 'UP - Rest #'", "gcvwthegridpaysnothingforuprest"),
    ("Few RTOs for 1000-1500CC are declined", "few rtos for 1000-1500cc are declined", "fewrtosfor10001500ccaredeclined",
     "few rtos for 1000-1500cc are declined", "Few RTOs for #-#CC are declined", "fewrtosforccaredeclined"),
    ("Delhi NCR 5", "delhi ncr 5", "delhincr5", "delhi ncr 5", "Delhi NCR #", "delhincr"),
    ("Maruti_ ", "maruti", "maruti", "maruti_", "Maruti_ ", "maruti"),
    ("10%", "10%", "10", "10%", "#%", ""),
    ("tn 7", "tn 7", "tn7", "tn 7", "tn #", "tn"),
]
got = [[R.fold_name(t), R.note_key(t), R.keep_key(t), R.fold_note(t), R.fold_key(t)] for t, *_ in GOLDEN]
check("identity keys equal the values the web app's memory.js gives (recorded)", got == [list(g[1:]) for g in GOLDEN],
      [(g[0], a, g[1:]) for g, a in zip(GOLDEN, got) if a != list(g[1:])][:2])
check("a missing text folds to an empty key, like the web app", R.fold_name(None) == "" and R.note_key(None) == "" and R.fold_key("") == "")
node = shutil.which("node")
if node:
    texts = [g[0] for g in GOLDEN] + [None, "", "﻿bom", "tab\there", "Delhi NCR  5", "1 + 5 yrs, 2 + 2 yrs", "DL 1, 2, 3", "WB - 12",
                                      "OD 17.5 & 5 yrs", "RJ-14 and RJ 15", "Dzire/Swift 2018-19", "ทดสอบ 12", "line1\nline2"]
    samples = os.path.join(tmp, "samples.json")
    with open(samples, "w", encoding="utf-8") as fh:
        json.dump(texts, fh)
    mjs = os.path.join(tmp, "fold.mjs")
    with open(mjs, "w", encoding="utf-8") as fh:
        fh.write("import fs from 'node:fs';\nimport { foldName, noteKey, keepKey, foldNote, foldKey } from '" + pathlib.Path(ROOT, "webapp", "src", "memory.js").as_uri() + "';\n"
                 "const s = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));\n"
                 "process.stdout.write(JSON.stringify(s.map((x) => [foldName(x), noteKey(x), keepKey(x), foldNote(x), foldKey(x)])));\n")
    cp = subprocess.run([node, mjs, samples], capture_output=True, text=True, encoding="utf-8")
    js = json.loads(cp.stdout) if cp.returncode == 0 and cp.stdout else None
    py = [[R.fold_name(t), R.note_key(t), R.keep_key(t), R.fold_note(t), R.fold_key(t)] for t in texts]
    check(f"identity keys equal memory.js run live under Node ({len(texts)} texts)", js == py, cp.stderr[-300:] if js is None else [(t, a, b) for t, a, b in zip(texts, js, py) if a != b][:2])
else:
    print("SKIP identity keys against Node: node is not on the PATH (the recorded values above still apply)")

# ---------------------------------------------------------------- the schema, deduplication and the guardrails
reg = R.Registry()
note = {"action": "keep_flagged", "text": "GCV 3W: the grid pays nothing for 'UP - Rest 3'"}
how, first = add(reg, "sbi", "standing_notes", note, script="sbi")
how2, again = add(reg, "sbi", "standing_notes", dict(note, text="gcv 3w:  the grid pays nothing for 'UP - Rest 3'"), script="sbi", source=dict(SRC, ref="again"))
check("a new entry is added, with the id of its identity", how == "added" and first["id"] == R.make_id("standing_notes", "sbi", "sbi", first["key"]) and first["id"].startswith("sn-"), first)
check("the same note in another spelling merges: first spelling stays, both sources kept",
      how2 == "merged" and again is first and first["data"]["text"].startswith("GCV 3W") and [s["ref"] for s in first["sources"]] == ["again", "registry_tests"], first["sources"])
check("the same note for another converter is another entry", add(reg, "sbi", "standing_notes", note, script="sbi_other")[0] == "added")
check("the same identity with another status is a Conflict, nobody picks silently", refused(lambda: add(reg, "sbi", "standing_notes", note, script="sbi", status="disabled"), R.Conflict))
a1 = {"action": "map", "name_kind": "makes", "from": "TATA ACE", "to": "ICICI_CV_TATAACE"}
add(reg, "icici", "aliases", a1)
check("the same name mapped somewhere else is a Conflict", refused(lambda: add(reg, "icici", "aliases", dict(a1, to="ANOTHER")), R.Conflict))
check("the same mapping in another spelling (capitals, edge spaces and underscores) merges", add(reg, "icici", "aliases", dict(a1, **{"from": " tata ace_ "}))[0] == "merged")
check("a name with another inner spacing is another name, exactly as the web app folds it", add(reg, "icici", "aliases", dict(a1, **{"from": "tata  ace"}))[0] == "added")
check("a keep and a map of one name are two entries", add(reg, "icici", "aliases", {"action": "keep", "name_kind": "makes", "from": "TATA ACE"})[0] == "added")

REFUSALS = [
    ("an unknown insurer", lambda: add(reg, "hdfc", "standing_notes", {"action": "ignore", "text": "fine note"}), "unknown insurer"),
    ("an unknown section", lambda: add(reg, "sbi", "rates", {"action": "ignore", "text": "fine note"}), "unknown section"),
    ("a model as the approver", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note"}, approved={"by": "qwen3-4b", "on": ""}), "never approves"),
    ("an approved entry without an approver", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note"}, approved=None), "says who approved"),
    ("an unreviewed entry with an approver", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note"}, status="unreviewed"), "unreviewed entry has no approver"),
    ("a date in another format", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note"}, approved={"by": "user", "on": "28/11/2026"}), "never approves"),
    ("a rate-like field", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note", "payout": 5}), "schema does not know"),
    ("a text with a cell address", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": f"see {ADDR} for the figure"}), "address"),
    ("an explanation with a cell address", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "fine note"}, explanation=f"look at {ADDR}"), "address"),
    ("a text of 5000 characters", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "word " * 1000}), "5000"),
    ("a note that is only a figure (no identity once folded)", lambda: add(reg, "sbi", "standing_notes", {"action": "ignore", "text": "10%"}), "no words"),
    ("an empty text", lambda: add(reg, "sbi", "standing_notes", {"action": "explain", "text": "  "}), "text is empty"),
    ("a ruling with a broken pattern", lambda: add(reg, "sbi", "standing_notes", {"action": "ruling", "pattern": "(", "ruling": "x", "resolver": "", "date": ""}), "regular expression"),
    ("a blocker pattern with a category the taxonomy lacks", lambda: add(reg, "sbi", "wording_rules", {"kind": "blocker_pattern", "pattern": "abc", "category": "made_up", "order": 1}), "taxonomy"),
    ("an alias without its target", lambda: add(reg, "sbi", "aliases", {"action": "map", "name_kind": "rto", "from": "AP"}), "needs a to"),
    ("a keep that carries a target", lambda: add(reg, "sbi", "aliases", {"action": "keep", "name_kind": "rto", "from": "AP", "to": "X"}), "no to"),
    ("an alias of an unknown kind of name", lambda: add(reg, "sbi", "aliases", {"action": "keep", "name_kind": "rates", "from": "AP"}), "name_kind"),
    ("a reading without its whole rule", lambda: add(reg, "godigit", "wording_rules", {"kind": "cd1_reading", "rule": {"id": "x", "shape": "s"}}), "whole rule"),
    ("an answer that is neither a choice nor a text", lambda: add(reg, "sbi", "qa_overrides", {"kind": "answer", "question": "q", "fp": None, "answer": {"kind": "number", "n": 1}}), "answer must be"),
    ("a correction that is neither approve nor slip", lambda: add(reg, "sbi", "qa_overrides", {"kind": "qa_correction", "id": "r-1", "decision": "maybe", "what": "", "column": "", "rows": 1, "grid_check": "", "note": ""}), "approve or slip"),
]
for label, call, needle in REFUSALS:
    msg = refused(call)
    check(f"refused: {label}", msg is not None and needle in msg, msg)
check("a rate-like key anywhere in a nested value is found", sorted(R.registry._rate_key_paths({"a": {"Payout": 1}, "b": [{"rate": 2}], "c": "x"})) == ["a.Payout", "b[0].rate"])

reg.set_blocker_categories({"missing_group": {"label": "l", "next": "n", "resolver": "r"}})
add(reg, "sbi", "wording_rules", {"kind": "blocker_pattern", "pattern": "abc", "category": "missing_group", "order": 1}, approved={"by": "repo", "on": ""})
check("a blocker pattern with a known category is accepted", reg.validate() == [], reg.validate()[:2])
twice = copy.deepcopy(reg.doc)
twice["insurers"]["sbi"]["wording_rules"].append(copy.deepcopy(twice["insurers"]["sbi"]["wording_rules"][0]))
check("two blocker patterns with one order are reported (the order is the order of the rules)", any("order 1" in p for p in R.validate(twice)), R.validate(twice)[:3])
check("a taxonomy category must be {label, next, resolver} texts", refused(lambda: reg.set_blocker_categories({"x": {"label": 1}}), R.InvalidEntry))
check("counts() tells totals by status, section and namespace", reg.counts()["total"] == sum(1 for _ in reg.entries()) and reg.counts()["by_status"] == {"approved": reg.counts()["total"]}, reg.counts())

# the document: every way a hand edit can break it is reported, never repaired
base = copy.deepcopy(reg.doc)


def tampered(change):
    d = copy.deepcopy(base)
    change(d)
    return R.validate(d)


def first_note(d):
    return d["insurers"]["sbi"]["standing_notes"][0]


TAMPER = [
    ("a key that is not the identity of its data", lambda d: first_note(d).update(key="keep_flagged|something else"), "not the identity"),
    ("an id that does not match", lambda d: first_note(d).update(id="sn-000000000000"), "id does not match"),
    ("the same entry twice", lambda d: d["insurers"]["sbi"]["standing_notes"].append(copy.deepcopy(first_note(d))), "used twice"),
    ("a namespace the schema does not know", lambda d: d["insurers"].update(hdfc={s: [] for s in R.SECTIONS}), "not a namespace"),
    ("a missing section list", lambda d: d["insurers"]["sbi"].pop("qa_overrides"), "exactly the four lists"),
    ("another schema name", lambda d: d.update(schema="rules_registry.v2"), "schema is"),
    ("a top-level field the schema does not know", lambda d: d.update(extra=1), "top-level"),
    ("a field of an entry the schema does not know", lambda d: first_note(d).update(rate=5), "fields differ"),
    ("a model as the approver", lambda d: first_note(d).update(approved={"by": "model", "on": ""}), "never approves"),
    ("a status the schema does not know", lambda d: first_note(d).update(status="maybe"), "status"),
    ("an entry without a source", lambda d: first_note(d).update(sources=[]), "sources"),
    ("a source from a store the schema does not know", lambda d: first_note(d).update(sources=[{"store": "sheet", "ref": "x", "legacy_kind": ""}]), "sources"),
    ("a category missing from the taxonomy", lambda d: d["taxonomy"]["blocker_categories"].clear(), "not in the taxonomy"),
]
for label, change, needle in TAMPER:
    problems = tampered(change)
    check(f"validate reports: {label}", any(needle in p for p in problems), problems[:2])
check("validate says a document that is not an object is not one", R.validate([]) == ["the document is not an object"])

# the canonical file
text = reg.dumps()
n_lines = sum(1 for ln in text.splitlines() if '"id":"' in ln)
check("the file ends with a newline and holds every entry on its own line", text.endswith("\n") and n_lines == reg.counts()["total"], (n_lines, reg.counts()["total"]))
in_id_order = copy.deepcopy(reg.doc)
for block in in_id_order["insurers"].values():
    for entries_of_section in block.values():
        entries_of_section.sort(key=lambda e: e["id"])           # the file keeps each list sorted by id; memory keeps the order of adding
check("the file reads back to the same registry (each list in id order)", json.loads(text) == in_id_order, [k for k in in_id_order if json.loads(text).get(k) != in_id_order[k]])
check("a registry read back writes the same bytes", R.Registry(json.loads(text)).dumps() == text)
other = R.Registry()
for insurer, sec, e in sorted(reg.entries(), key=lambda t: t[2]["id"], reverse=True):
    other.doc["insurers"][insurer][sec].append(copy.deepcopy(e))
other.set_blocker_categories(reg.doc["taxonomy"]["blocker_categories"])
check("the file does not depend on the order the entries came in", other.dumps() == text)
check("the empty registry is valid and holds every namespace and every list", R.Registry().validate() == []
      and sorted(R.Registry().doc["insurers"]) == sorted((R.GLOBAL,) + R.INSURERS) and all(set(b) == set(R.SECTIONS) for b in R.Registry().doc["insurers"].values()))

path = os.path.join(tmp, "own", "rules.json")
check("save writes the file the first time", reg.save(path) is True and os.path.isfile(path))
check("save writes nothing when the bytes are already there", reg.save(path) is False)
check("save leaves no temporary file behind", [f for f in os.listdir(os.path.dirname(path)) if f != "rules.json"] == [])
check("load gives the registry back, byte for byte", R.Registry.load(path).dumps() == text)
with open(path, "rb") as fh:
    raw = fh.read()
with open(os.path.join(tmp, "bom.json"), "wb") as fh:
    fh.write(b"\xef\xbb\xbf" + raw)
check("a file saved with a byte-order mark still loads", R.Registry.load(os.path.join(tmp, "bom.json")).dumps() == text)
bad_doc = copy.deepcopy(base)
first_note(bad_doc).update(approved={"by": "model", "on": ""})
before = sha(path)
msg = refused(lambda: R.Registry(bad_doc).save(path))
check("save refuses an invalid registry and leaves the file as it was", msg is not None and "invalid" in msg and sha(path) == before, msg)
junk = os.path.join(tmp, "junk.json")
with open(junk, "w", encoding="utf-8") as fh:
    fh.write(json.dumps(bad_doc))
msg = refused(lambda: R.Registry.load(junk))
check("load refuses an invalid file, with the problems attached", msg is not None and "not a valid registry" in msg, msg)
check("load(check=False) is for tools that repair: it reads the file anyway", R.Registry.load(junk, check=False).validate() != [])
with open(os.path.join(tmp, "notjson.json"), "w", encoding="utf-8") as fh:
    fh.write("{oops")
check("load refuses a file that is not JSON", "not valid JSON" in (refused(lambda: R.Registry.load(os.path.join(tmp, "notjson.json"))) or ""))
check("load refuses a missing file unless asked not to", refused(lambda: R.Registry.load(os.path.join(tmp, "nothing.json"))) is not None
      and R.Registry.load(os.path.join(tmp, "nothing.json"), missing_ok=True).counts()["total"] == 0)
into_output = os.path.join(ROOT, "output", "_registry_test", "rules.json")
msg = refused(lambda: reg.save(into_output))
check("save refuses to write inside output\\ (the uploads live there)", msg is not None and "output" in msg and not os.path.exists(into_output), msg)


# ---------------------------------------------------------------- the import of the five legacy stores
scripts, by_name, by_file = ml.read_scripts(ml.DEFAULTS["webapp_scripts"])
check("the web app's list of converters is read (11 scripts, each placed under an insurer of the registry)", len(scripts) == 11 and {s["slug"] for s in scripts.values()} == set(R.INSURERS), sorted(scripts))
NAME = {s["slug"]: s["insurer"] for s in scripts.values()}
SID = {slug: next(i for i, s in scripts.items() if s["slug"] == slug) for slug in R.INSURERS}
SHRIRAM_BROKER = by_file["shriram_broker_grid_to_config.py"]


def make_fixture(base_dir, dirty=False):
    """the five stores in the shapes the real ones have; dirty adds one of each kind of thing the import must report, never drop"""
    os.makedirs(base_dir)
    p = {"webapp_db": os.path.join(base_dir, "app.db"), "learned": os.path.join(base_dir, "learned_readings.json"), "feedback": os.path.join(base_dir, "feedback_store"),
         "standing": os.path.join(base_dir, "standing_reviewed.json"), "blockers": os.path.join(base_dir, "blockers.json"), "snapshots": os.path.join(base_dir, "snapshots")}
    con = sqlite3.connect(p["webapp_db"])
    con.execute("CREATE TABLE rules (id INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT NOT NULL, scope TEXT NOT NULL, fp TEXT, match_text TEXT NOT NULL, data TEXT NOT NULL, "
                "explanation TEXT, enabled INTEGER NOT NULL DEFAULT 1, uses INTEGER NOT NULL DEFAULT 0, last_used_at TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL, source_job TEXT)")

    def put(kind, scope, match, data, explanation="", enabled=1, fp=None, created="2026-11-20 10:00:00"):
        con.execute("INSERT INTO rules (kind, scope, fp, match_text, data, explanation, enabled, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?,?)",
                    (kind, scope, fp, match, data if isinstance(data, str) else json.dumps(data), explanation, enabled, created, created))

    put("alias", "global", "tata ace", {"kind": "makes", "from": "TATA ACE", "to": "ICICI_CV_TATAACE"})
    put("alias", f"script:{SID['icici']}", "up east", {"kind": "rto", "from": "UP-EAST", "to": "UP_EAST_GROUP", "template": {"from": "UP-EAST", "to": "UP_EAST_GROUP"}})
    put("kept_name", f"insurer:{NAME['godigit']}", "taxi", {"kind": "makes", "name": "TAXI_ALL_EX_HINDUSTAN"}, explanation="Left as it is")
    put("standing_note", "global", "new addtion", {"text": "New Addtion"}, explanation="-")
    put("note_explanation", f"script:{SHRIRAM_BROKER}", "few rtos", {"text": "grid note: Few RTOs are declined"}, explanation="keep it as it is")
    put("kept_note", f"script:{SID['godigit']}", "discount wording", {"text": "discount wording not known: written for the whole range"}, explanation="Left flagged")
    put("kept_note", "global", "an old flagged note", {"text": "An old flagged note"}, enabled=0)
    put("answer", "global", "which sheet fits the grid", {"kind": "choose", "labels": ["Sheet One"], "problem": "which sheet"}, fp="fp0001")
    put("answer", "global", "what to do with the second column", {"kind": "text", "text": "use the average column"})
    put("failure_note", f"script:{SID['sbi']}", "expected three columns found none", {"error": "sheet X: expected three columns; found none"}, explanation="consider the average column")
    if dirty:
        put("alias", "script:nope", "x", {"kind": "makes", "from": "A", "to": "B"})                                   # rejected: no such converter
        put("weird", "global", "x", {"text": "x"})                                                                    # rejected: a kind the registry does not know
        put("kept_note", "global", "x", "{not json")                                                                  # rejected: the data is not JSON
        put("standing_note", "global", "address", {"text": f"see {ADDR} for the figure"})                             # rejected: names a place by its address
        put("kept_note", f"script:{SID['godigit']}", "discount wording", {"text": "DISCOUNT wording  not known: written for the whole range"}, enabled=0)   # conflict: another status
        put("alias", "global", "tata ace", {"kind": "makes", "from": " tata ace_ ", "to": "SOMETHING_ELSE"})          # conflict: another target
        put("standing_note", "global", "new addtion", {"text": "new addtion"}, explanation="-")                      # merged: the same note again
    con.commit()
    con.close()
    rule = {"id": "cd1-001", "family": "cd1", "schema": 1, "shape": "New: With Addon: #/#%|Without Addon: -#%", "example": "New: With Addon: 85/90%|Without Addon: -100%",
            "expect": {}, "proposal": [], "provenance": {"approved_by": "user", "approved_on": "2026-11-25", "tool": "approve.py"}}
    rules = [rule, dict(rule, id="cd1-002", shape="Old: #%", example="Old: 5%")]
    if dirty:
        rules.append({"id": "bad-1", "family": "other", "shape": "x"})
    with open(p["learned"], "w", encoding="utf-8") as fh:
        json.dump({"format": "learned_readings.v1", "rules": rules}, fh)
    os.makedirs(os.path.join(p["feedback"], "rules"))
    os.makedirs(os.path.join(p["feedback"], "memory"))
    os.makedirs(os.path.join(p["feedback"], "cases", "shriram"))
    with open(os.path.join(p["feedback"], "rules", "shriram.json"), "w", encoding="utf-8") as fh:
        json.dump({"rules": [
            {"id": "rev1-c1", "status": "active", "approved_by": "user", "date": "2026-12-01", "note": "renamed", "column": "new_rto_list", "from": "Delhi NCR", "to": "DL_Group_A",
             "products": ["GCV 4W"], "sub_products": ["1+1"]},
            {"id": "rev1-c2", "status": "retired", "approved_by": "user", "date": "2026-12-01", "note": "", "column": "new_vehicle_makes", "from": "Old Make", "to": "New Make",
             "products": [], "sub_products": []}]}, fh)
    if dirty:
        with open(os.path.join(p["feedback"], "rules", "hdfc.json"), "w", encoding="utf-8") as fh:
            json.dump({"rules": [{"id": "z-1", "status": "active", "date": "2026-12-01", "column": "new_rto_list", "from": "A", "to": "B"}]}, fh)
    corrections = [{"id": "rev1-c1", "date": "2026-12-01", "insurer": "shriram", "grid": "g.xlsx", "grid_sha256": "00", "decision": "approve", "approved_by": "user", "note": "",
                    "what": "RTO rename", "column": "new_rto_list", "rows": 4, "grid_check": "the grid agrees", "examples": [{"card": {}, "ours": "a", "theirs": "b", "verdict": "x", "evidence": "payout 5"}]},
                   {"id": "rev1-c3", "date": "2026-12-01", "insurer": "shriram", "grid": "g.xlsx", "grid_sha256": "00", "decision": "slip", "approved_by": "user", "note": "typo",
                    "what": "whole row", "column": "", "rows": 2, "grid_check": "the grid disagrees", "examples": []}]
    with open(os.path.join(p["feedback"], "memory", "corrections.jsonl"), "w", encoding="utf-8") as fh:
        for c in corrections:
            fh.write(json.dumps(c) + "\n")
        if dirty:
            fh.write("this line is not json\n")
    with open(os.path.join(p["feedback"], "cases", "shriram", "rev1-c1.json"), "w", encoding="utf-8") as fh:
        json.dump({"id": "rev1-c1"}, fh)
    notes = {"shriram_broker_grid_to_config.py": {"A reviewed remark": "the user's reason", "A pending remark": "not yet reviewed (listed 30 Nov 2026)"},
             "icici_grid_to_config.py": {"Another reviewed remark": "another reason"}}
    if dirty:
        notes["weird_script.py"] = {"Some remark": "a reason"}
    with open(p["standing"], "w", encoding="utf-8") as fh:
        json.dump({"notes": notes}, fh)
    book = {"categories": {"missing_group": {"label": "A group is missing", "next": "Create it", "resolver": "attempt"}, "code_fix": {"label": "A converter change", "next": "Change it", "resolver": "skip"}},
            "rules": [{"insurer": "*", "pattern": "not in the master", "category": "missing_group"}, {"insurer": "sbi", "pattern": "stp only", "category": "code_fix"}],
            "decisions": [{"insurer": "sbi", "pattern": "Hygiene|Contest", "ruling": "keep flagged", "resolver": "skip: decided", "date": "20 Nov 2026"}]}
    if dirty:
        book["rules"] += [{"insurer": "hdfc", "pattern": "x", "category": "code_fix"}, {"insurer": "sbi", "pattern": "(", "category": "code_fix"}]
        book["decisions"].append({"insurer": "hdfc", "pattern": "x", "ruling": "keep flagged", "resolver": "", "date": ""})
    with open(p["blockers"], "w", encoding="utf-8") as fh:
        json.dump(book, fh)
    return p


def args_for(p, out, *more):
    return ["--out", out, "--webapp-db", p["webapp_db"], "--learned", p["learned"], "--feedback", p["feedback"], "--standing", p["standing"], "--blockers", p["blockers"],
            "--snapshot-dir", p["snapshots"], *more]


def run_ml(argv):
    """(exit code, printed text) of migrate_legacy.main, never a crash of the suite"""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        try:
            code = ml.main(argv)
        except SystemExit as e:
            code = str(e)
    return code, buf.getvalue()


def fixture_hashes(p):
    return {f: sha(f) for f in [p["webapp_db"], p["learned"], p["standing"], p["blockers"]] + [os.path.join(d, n) for d, _, ns in os.walk(p["feedback"]) for n in ns]}


clean = make_fixture(os.path.join(tmp, "clean"))
legacy_before = fixture_hashes(clean)
out = os.path.join(tmp, "clean_out", "rules_registry.json")
rep = os.path.join(tmp, "reports", "dry.md")
code, text = run_ml(args_for(clean, out, "--dry-run", "--report", rep))
dry = json.load(open(os.path.splitext(rep)[0] + ".json", encoding="utf-8")) if os.path.isfile(os.path.splitext(rep)[0] + ".json") else {}
check("a dry run exits 0, says so, and writes no registry", code == 0 and "DRY RUN" in text and not os.path.exists(out), (code, text[:200]))
check("a dry run writes its report, markdown and json", os.path.isfile(rep) and dry.get("dry_run") is True and dry["totals"]["total"] == 22, dry.get("totals"))
EXPECT = {"webapp_memory": (10, 10, 0, 0, 0), "wording_proposer": (2, 2, 0, 0, 0), "feedback": (4, 4, 0, 0, 0), "preflight": (3, 3, 0, 0, 0), "blockers": (3, 3, 0, 0, 0)}


def per_store(report):
    return {n: (s["found"], s["added"], s["merged"], len(s["rejected"]), len(s["conflicts"])) for n, s in report["stores"].items()}


check("the report counts what each store held, added, merged, rejected and left in conflict", per_store(dry) == EXPECT, per_store(dry))
check("a dry run leaves the five legacy stores byte-identical", fixture_hashes(clean) == legacy_before and dry["legacy_unchanged"] is True)

code, text = run_ml(args_for(clean, out, "--report", os.path.join(tmp, "reports", "run1.md")))
check("the real run exits 0 and writes the registry", code == 0 and "written:" in text and os.path.isfile(out), (code, text[:200]))
reg1 = R.Registry.load(out)
c = reg1.counts()
check("the registry holds 22 entries: 19 approved, 2 disabled, 1 unreviewed", c["total"] == 22 and c["by_status"] == {"approved": 19, "disabled": 2, "unreviewed": 1}, c)
check("by section: 5 aliases, 4 wording rules, 8 standing notes, 5 qa overrides",
      (c["by_section"]["aliases"], c["by_section"]["wording_rules"], c["by_section"]["standing_notes"], c["by_section"]["qa_overrides"]) == (5, 4, 8, 5), c["by_section"])
check("both categories of blockers.json are in the taxonomy", sorted(reg1.doc["taxonomy"]["blocker_categories"]) == ["code_fix", "missing_group"])


def entry(insurer, section, data, script=None):
    return reg1.find(insurer, section, R.identity(section, data), script)


e = entry("*", "aliases", {"action": "map", "name_kind": "makes", "from": "TATA ACE"})
check("a global web-app alias lands in the * namespace, approved by the user on its date, with its source",
      e and e["data"]["to"] == "ICICI_CV_TATAACE" and e["approved"] == {"by": "user", "on": "2026-11-20"} and e["status"] == "approved"
      and e["sources"] == [{"store": "webapp_memory", "ref": "rules:1", "legacy_kind": "alias"}], e)
e = entry("icici", "aliases", {"action": "map", "name_kind": "rto", "from": "UP-EAST"}, SID["icici"])
check("a script-scoped alias lands in its insurer with the converter's id and keeps its template", e and e["scope"]["script"] == SID["icici"] and e["data"]["template"] == {"from": "UP-EAST", "to": "UP_EAST_GROUP"}, e)
e = entry("godigit", "aliases", {"action": "keep", "name_kind": "makes", "from": "TAXI_ALL_EX_HINDUSTAN"})
check("an insurer-scoped kept name lands in that insurer for every converter, as a keep", e and e["scope"]["script"] is None and e["explanation"] == "Left as it is", e)
e = entry("godigit", "standing_notes", {"action": "keep_flagged", "text": "discount wording not known: written for the whole range"}, SID["godigit"])
check("a kept note is a keep_flagged standing note of its converter", e and e["status"] == "approved", e)
e = entry("*", "standing_notes", {"action": "keep_flagged", "text": "An old flagged note"})
check("a rule the user switched off (enabled 0) is kept, as disabled", e and e["status"] == "disabled" and e["approved"]["by"] == "user", e)
e = entry("*", "qa_overrides", {"kind": "answer", "question": "which sheet fits the grid", "fp": "fp0001"})
check("an answer keeps its question, fingerprint and the labels chosen", e and e["data"]["answer"] == {"kind": "choose", "labels": ["Sheet One"]} and e["data"]["problem"] == "which sheet", e)
e = entry("sbi", "qa_overrides", {"kind": "failure_note", "match": "expected three columns found none"}, SID["sbi"])
check("a failure note keeps its error and the text it is matched by", e and e["data"]["error"].startswith("sheet X") and e["explanation"] == "consider the average column", e)
e = entry("godigit", "wording_rules", {"kind": "cd1_reading", "rule": {"shape": "New: With Addon: #/#%|Without Addon: -#%"}})
check("an approved Go Digit reading is kept whole, approved on its own date", e and e["data"]["rule"]["id"] == "cd1-001" and e["approved"] == {"by": "user", "on": "2026-11-25"}, e)
e = entry("shriram", "aliases", {"action": "map", "name_kind": "rto", "from": "Delhi NCR", "column": "new_rto_list", "products": ["GCV 4W"], "sub_products": ["1+1"]})
check("a feedback rename rule becomes a map with its column and products", e and e["data"]["to"] == "DL_Group_A" and e["status"] == "approved", e)
e = entry("shriram", "aliases", {"action": "map", "name_kind": "makes", "from": "Old Make", "column": "new_vehicle_makes"})
check("a retired feedback rule is kept, as disabled", e and e["status"] == "disabled", e)
e = entry("shriram", "qa_overrides", {"kind": "qa_correction", "id": "rev1-c1"})
check("a correction drops its examples (they may hold rates) and keeps the decision", e and "examples" not in e["data"] and e["data"]["decision"] == "approve" and e["data"]["rows"] == 4, e)
check("a correction made for the whole row (no column) is imported as it is", entry("shriram", "qa_overrides", {"kind": "qa_correction", "id": "rev1-c3"}) is not None)
e = entry("shriram", "standing_notes", {"action": "standing_reason", "text": "A pending remark"}, SHRIRAM_BROKER)
check("a standing reason 'not yet reviewed' is unreviewed, with no approver, placed under its converter", e and e["status"] == "unreviewed" and e["approved"] is None and e["scope"]["script"] == SHRIRAM_BROKER, e)
e = entry("shriram", "standing_notes", {"action": "standing_reason", "text": "A reviewed remark"}, SHRIRAM_BROKER)
check("a reviewed standing reason is approved by the repo", e and e["status"] == "approved" and e["approved"]["by"] == "repo" and e["data"]["reason"] == "the user's reason", e)
e = entry("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "not in the master"})
check("a blocker pattern of * keeps its category and its order", e and e["data"]["category"] == "missing_group" and e["data"]["order"] == 1, e)
e = entry("sbi", "standing_notes", {"action": "ruling", "pattern": "Hygiene|Contest"})
check("a blockers decision becomes a ruling of its insurer", e and e["data"]["ruling"] == "keep flagged" and e["data"]["date"] == "20 Nov 2026", e)
rep1 = json.load(open(os.path.join(tmp, "reports", "run1.json"), encoding="utf-8"))
check("the report says the feedback case files were listed, not copied", any("case file" in n for n in rep1["stores"]["feedback"]["notes"]), rep1["stores"]["feedback"]["notes"])
check("the report counts the legacy kinds of the web app's rules", rep1["stores"]["webapp_memory"]["by_legacy_kind"] == {"alias": 2, "answer": 2, "failure_note": 1, "kept_name": 1, "kept_note": 2, "note_explanation": 1, "standing_note": 1}, rep1["stores"]["webapp_memory"]["by_legacy_kind"])

h1 = sha(out)
code, text = run_ml(args_for(clean, out, "--report", os.path.join(tmp, "reports", "run2.md")))
rep2 = json.load(open(os.path.join(tmp, "reports", "run2.json"), encoding="utf-8"))
check("a second run changes nothing: unchanged, same bytes, every entry merged", code == 0 and "unchanged:" in text and sha(out) == h1
      and all(s["added"] == 0 and s["merged"] == s["found"] for s in rep2["stores"].values()), (code, text[:160]))
check("the five legacy stores are byte-identical after every run", fixture_hashes(clean) == legacy_before)

manual = R.Registry.load(out)
add(manual, "sbi", "standing_notes", {"action": "ignore", "text": "a note added by hand"})
manual.save(out)
code, _ = run_ml(args_for(clean, out))
check("an import into an existing registry adds to it: an entry made by hand survives", code == 0 and R.Registry.load(out).counts()["total"] == 23)
code, _ = run_ml(args_for(clean, out, "--fresh"))
check("--fresh starts from an empty registry: the same bytes as the first run", code == 0 and sha(out) == h1)

code, text = run_ml(args_for(clean, into_output))
check("--out inside output\\ is refused with exit 3 and nothing is created", code == 3 and "output" in text and not os.path.exists(into_output), (code, text[:160]))
broken = os.path.join(tmp, "broken_registry.json")
with open(broken, "w", encoding="utf-8") as fh:
    fh.write(json.dumps(bad_doc))
broken_sha = sha(broken)
code, text = run_ml(args_for(clean, broken))
check("a registry file that is not valid stops the import with exit 3 and is not overwritten", code == 3 and "cannot be used" in text and sha(broken) == broken_sha, (code, text[:160]))
script_out = os.path.join(tmp, "script_out", "rules_registry.json")
cp = subprocess.run([sys.executable, os.path.join(ROOT, "registry", "migrate_legacy.py"), *args_for(clean, script_out, "--dry-run")], capture_output=True, text=True, encoding="utf-8", cwd=tmp)
check("run as a script from another folder (the way it is used) it imports the package, not registry.py", cp.returncode == 0 and "DRY RUN" in cp.stdout, (cp.returncode, cp.stderr[-300:]))

dirty = make_fixture(os.path.join(tmp, "dirty"), dirty=True)
dirty_before = fixture_hashes(dirty)
dout = os.path.join(tmp, "dirty_out", "rules_registry.json")
code, text = run_ml(args_for(dirty, dout, "--report", os.path.join(tmp, "reports", "dirty.md")))
drep = json.load(open(os.path.join(tmp, "reports", "dirty.json"), encoding="utf-8"))
check("what cannot be imported exits 2 and is listed, while the rest is written", code == 2 and os.path.isfile(dout) and "NOT IMPORTED" in text, (code, text[-300:]))
check("per store: read = added + merged + rejected + conflicts (nothing is dropped silently)",
      all(s["found"] == s["added"] + s["merged"] + len(s["rejected"]) + len(s["conflicts"]) for s in drep["stores"].values()), per_store(drep))
check("the dirty fixture is counted as designed", per_store(drep) == {"webapp_memory": (17, 10, 1, 4, 2), "wording_proposer": (3, 2, 0, 1, 0), "feedback": (6, 4, 0, 2, 0),
                                                                    "preflight": (4, 3, 0, 1, 0), "blockers": (6, 3, 0, 3, 0)}, per_store(drep))
reasons = " | ".join(x["reason"] for s in drep["stores"].values() for x in s["rejected"] + s["conflicts"])
for needle in ("names no converter or insurer", "is not one the registry knows", "not JSON", "address", "another decision or status", "whole rule", "is not an insurer of the registry",
               "is not a regular expression", "the line is not a correction", "is no converter of an insurer"):
    check(f"a reason is given: {needle}", needle in reasons, reasons[:300])
check("the good entries of the dirty run are all in the registry", R.Registry.load(dout).counts()["total"] == 22, R.Registry.load(dout).counts())
check("the dirty run leaves the legacy stores byte-identical too", fixture_hashes(dirty) == dirty_before and drep["legacy_unchanged"] is True)

# ---------------------------------------------------------------- the repository itself
profiles = sorted(os.path.splitext(f)[0] for f in os.listdir(os.path.join(ROOT, "tools", "insurer_review", "profiles")) if f.endswith(".json"))
check("the registry's insurers are the insurer profiles of tools\\insurer_review", list(R.INSURERS) == profiles, profiles)
sources = {f: open(os.path.join(ROOT, "registry", f), encoding="utf-8").read() for f in os.listdir(os.path.join(ROOT, "registry")) if f.endswith(".py")}
banned = re.compile(r"^\s*(?:import|from)\s+(?:urllib|http|socket|requests|httpx|aiohttp|ftplib|smtplib|anthropic|openai|groq|google)\b", re.M)
check("the registry package imports nothing that can reach a network (local only)", all(not banned.search(s) for s in sources.values()), [f for f, s in sources.items() if banned.search(s)])
grid_libs = re.compile(r"^\s*(?:import|from)\s+(?:openpyxl|xlrd|pyxlsb|csv|pandas)\b", re.M)
check("the package is a loader only: it imports nothing that reads grids or writes uploads", all(not grid_libs.search(s) for s in sources.values()), [f for f, s in sources.items() if grid_libs.search(s)])
local = os.path.join(ROOT, "registry", "rules_registry.json")      # the person's own file: git-ignored, so a fresh clone has none until migrate_legacy.py is run
real = None
if os.path.isfile(local):
    real = R.Registry.load(local)
    check("registry\\rules_registry.json is valid and canonical (as migrate_legacy.py writes it)", real.dumps() == open(local, encoding="utf-8", newline="").read(), real.validate()[:2])
    check("every entry of the real registry names where it came from", all(e["sources"] for _, _, e in real.entries()))
    check("in the real registry only an unreviewed entry has no approver (a model is never one)",
          all((e["approved"] is None) == (e["status"] == "unreviewed") and (e["approved"] is None or e["approved"]["by"] in R.APPROVERS)
              for _, _, e in real.entries() if e["status"] != "disabled"))
else:
    print("SKIP the local registry file: registry\\rules_registry.json does not exist in this tree (it is git-ignored; python registry\\migrate_legacy.py builds it)")

# the committed template (dummy values) and what keeps the real file out of git
from registry import make_example as mx
example = os.path.join(ROOT, "registry", "rules_registry.example.json")
example_text = open(example, encoding="utf-8", newline="").read() if os.path.isfile(example) else ""
check("registry\\rules_registry.example.json is exactly what make_example.py writes now (a schema change needs it rewritten)", example_text == mx.build().dumps())
template = None
try:
    template = R.Registry.load(example)
except R.RegistryError as e:
    check("the template loads through the same loader as the real registry", False, str(e)[:200])
if template is not None:
    check("the template is a valid registry through the same loader as the real one", template.validate() == [], template.validate()[:2])
    kinds = {}
    for _, sec, e in template.entries():
        kinds.setdefault(sec, set()).add(e["data"].get("action") or e["data"].get("kind"))
    check("the template shows every kind of entry the schema knows", kinds == {
        "aliases": {"map", "keep"}, "standing_notes": {"ignore", "explain", "keep_flagged", "standing_reason", "ruling"},
        "wording_rules": {"cd1_reading", "blocker_pattern"}, "qa_overrides": {"answer", "failure_note", "qa_correction"}}, kinds)
    check("the template shows every status", {e["status"] for _, _, e in template.entries()} == set(R.STATUSES))
    check("the template's approvers are the person (never a model) and its dates are placeholders",
          all(e["approved"] is None or (e["approved"]["by"] in R.APPROVERS and e["approved"]["on"] == "2000-01-01") for _, _, e in template.entries()))
    if real is not None:
        squash = lambda s: re.sub(r"[^0-9a-z]+", "", str(s).lower())
        flat = squash(example_text)
        leaked = [e["id"] for _, _, e in real.entries() if len(squash(e["key"])) >= 12 and squash(e["key"]) in flat]
        check("nothing of the real registry (no entry's key) appears in the template", not leaked, leaked[:3])
gitignore = open(os.path.join(ROOT, ".gitignore"), encoding="utf-8").read().splitlines()
check(".gitignore keeps the real registry out of git", ignored_by("registry/rules_registry.json", gitignore))
check(".gitignore does not hide the template or the code of the registry",
      not [f for f in ("rules_registry.example.json", "registry.py", "migrate_legacy.py", "make_example.py", "__init__.py", "README.md") if ignored_by("registry/" + f, gitignore)])
check(".gitignore keeps the scratch folder of the 90%-automation work out of git", ignored_by(".tmp_automation90/anything", gitignore))
lint = os.path.join(ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")
files = [os.path.join(ROOT, "registry", f) for f in sorted(os.listdir(os.path.join(ROOT, "registry"))) if f.endswith((".py", ".json", ".md"))]
files += [p for p in (os.path.join(ROOT, "PLAN_90_AUTOMATION.md"), os.path.abspath(__file__)) if os.path.isfile(p)]
cp = subprocess.run([sys.executable, lint, *files], capture_output=True, text=True, encoding="utf-8")
check(f"cellref_lint finds no cell address, row or column reference in the registry, its tests and the plan ({len(files)} files)", cp.returncode == 0, cp.stdout[-400:])
check("nothing under output\\ was written by this suite", tree_state(os.path.join(ROOT, "output")) == OUTPUT_BEFORE)

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
