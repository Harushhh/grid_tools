"""One-way import of the five older rule stores into registry\\rules_registry.json - Phase 1 of PLAN_90_AUTOMATION.md.

    .venv\\Scripts\\python.exe registry\\migrate_legacy.py [--dry-run] [--report FILE] [--snapshot-dir DIR] [--out FILE] [--fresh]

What it reads (nothing there is written, moved or deleted):
  webapp_memory     the `rules` table of webapp\\data\\app.db, from a snapshot (the SQLite backup call on a read-only connection), because the app may be running
  wording_proposer  rules\\learned_readings.json, the approved Go Digit CD1 readings (the file appears with the first approval)
  feedback          tools\\feedback\\store\\: the rename rules and the correction memory (the case files are regression fixtures: listed, not copied)
  preflight         tools\\preflight\\standing_reviewed.json
  blockers          tools\\edge_cases\\blockers.json

Every entry that cannot be imported is listed with its reason (an unknown scope, a text with a cell address, a rule that breaks the schema): nothing is
dropped silently and nothing is guessed.  The import is additive and holds no clock, so running it again changes nothing; --fresh starts from an empty
registry instead of merging into the file.

Exit 0 = every legacy entry is in the registry; 2 = something was rejected or conflicts (read the report); 3 = a problem with the registry file or a wrong --out."""
import argparse
import collections
import hashlib
import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
# run as a script this folder is first on sys.path, and `import registry` would find registry.py instead of the package
sys.path[:] = [ROOT] + [p for p in sys.path if os.path.normcase(os.path.abspath(p or os.curdir)) != os.path.normcase(HERE)]
from registry.registry import DEFAULT_PATH, GLOBAL, INSURERS, Conflict, Registry, RegistryError, _inside

DEFAULTS = {
    "webapp_db": os.path.join(ROOT, "webapp", "data", "app.db"),
    "webapp_scripts": os.path.join(ROOT, "webapp", "src", "registry.js"),
    "learned": os.path.join(ROOT, "rules", "learned_readings.json"),
    "feedback": os.path.join(ROOT, "tools", "feedback", "store"),
    "standing": os.path.join(ROOT, "tools", "preflight", "standing_reviewed.json"),
    "blockers": os.path.join(ROOT, "tools", "edge_cases", "blockers.json"),
}
STORE_ORDER = ("webapp_memory", "wording_proposer", "feedback", "preflight", "blockers")
COLUMN_KIND = {"new_vehicle_makes": "makes", "new_rto_list": "rto"}       # the other renameable columns are plain texts
NOT_REVIEWED = "not yet reviewed"


def sha(path):
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def short(*parts):
    return hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()[:10]


def date10(text):
    m = re.match(r"\d{4}-\d{2}-\d{2}", str(text or ""))
    return m.group(0) if m else ""


def show(path):
    path = os.path.abspath(path)
    return os.path.relpath(path, ROOT) if path.startswith(ROOT + os.sep) else path


class StoreReport:
    def __init__(self, name):
        self.name = name
        self.files = []
        self.notes = []
        self.found = self.added = self.merged = 0
        self.rejected, self.conflicts = [], []
        self.by_kind = collections.Counter()
        self.into = collections.Counter()

    def as_dict(self):
        return {"files": self.files, "notes": self.notes, "found": self.found, "added": self.added, "merged": self.merged,
                "rejected": [{"ref": r, "reason": why} for r, why in self.rejected],
                "conflicts": [{"ref": r, "reason": why} for r, why in self.conflicts],
                "by_legacy_kind": dict(sorted(self.by_kind.items())), "added_into": dict(sorted(self.into.items()))}


def reject(base, reason):
    return dict(base, reason=reason)


# ------------------------------------------------------------------ the web app's list of converters (to place a scope)
def read_scripts(path):
    """-> ({script id: {insurer name, file, slug}}, {insurer name: slug}, {converter file: script id})"""
    scripts, by_name, by_file = {}, {}, {}
    if not os.path.isfile(path):
        return scripts, by_name, by_file
    with open(path, encoding="utf-8") as fh:
        text = fh.read()
    for m in re.finditer(r"id:\s*'([a-z0-9_]+)',\s*insurer:\s*'([^']+)',.*?file:\s*'([A-Za-z0-9_]+\.py)'", text, re.S):
        sid, name, file = m.groups()
        slug = next((i for i in INSURERS if file.startswith(i)), None)
        if slug:
            scripts[sid] = {"insurer": name, "file": file, "slug": slug}
            by_name[name] = slug
            by_file[file] = sid
    return scripts, by_name, by_file


def resolve_scope(scope, scripts, by_name):
    if scope == "global":
        return GLOBAL, None
    kind, _, name = str(scope).partition(":")
    if kind == "script":
        return scripts[name]["slug"], name
    if kind == "insurer":
        return by_name[name], None
    raise KeyError(scope)


# ------------------------------------------------------------------ readers: each returns candidates (or rejects) and notes on the report
def snapshot_rules(db_path, snapshot_dir):
    """the `rules` rows of the live database, through a consistent snapshot: the live file is only ever opened read-only"""
    own = snapshot_dir is None
    folder = tempfile.mkdtemp(prefix="registry-snapshot-") if own else os.path.abspath(snapshot_dir)
    os.makedirs(folder, exist_ok=True)
    snap = os.path.join(folder, "app_snapshot.db")
    if os.path.exists(snap):
        os.remove(snap)
    src = sqlite3.connect("file:" + os.path.abspath(db_path).replace("\\", "/") + "?mode=ro", uri=True, timeout=10)
    try:
        dst = sqlite3.connect(snap)
        try:
            src.backup(dst)
        finally:
            dst.close()
    finally:
        src.close()
    con = sqlite3.connect(snap)
    try:
        has = con.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'rules'").fetchone()
        rows = con.execute("SELECT id, kind, scope, fp, match_text, data, explanation, enabled, created_at FROM rules ORDER BY id").fetchall() if has else None
    finally:
        con.close()
    if own:
        shutil.rmtree(folder, ignore_errors=True)
    return rows


def web_candidate(item, scripts, by_name):
    rid, kind, scope, fp, match_text, data, explanation, enabled, created = item
    base = {"store": "webapp_memory", "ref": f"rules:{rid}", "legacy_kind": kind}
    try:
        d = json.loads(data)
    except (TypeError, ValueError):
        return reject(base, "the rule's data is not JSON")
    if not isinstance(d, dict):
        return reject(base, "the rule's data is not an object")
    try:
        insurer, script = resolve_scope(scope, scripts, by_name)
    except KeyError:
        return reject(base, f"scope {scope!r} names no converter or insurer of webapp\\src\\registry.js")
    on = date10(created)
    common = dict(base, insurer=insurer, script=script, status="approved" if enabled else "disabled",
                  approved={"by": "user", "on": on}, explanation=explanation or "", created=on)
    if kind == "alias":
        data_out = {"action": "map", "name_kind": d.get("kind"), "from": d.get("from"), "to": d.get("to")}
        if d.get("template"):
            data_out["template"] = d["template"]
        return dict(common, section="aliases", data=data_out)
    if kind == "kept_name":
        return dict(common, section="aliases", data={"action": "keep", "name_kind": d.get("kind"), "from": d.get("name")})
    if kind in ("standing_note", "note_explanation", "kept_note"):
        action = {"standing_note": "ignore", "note_explanation": "explain", "kept_note": "keep_flagged"}[kind]
        return dict(common, section="standing_notes", data={"action": action, "text": d.get("text")})
    if kind == "answer":
        answer = {"kind": d.get("kind")}
        if d.get("kind") == "choose":
            answer["labels"] = d.get("labels")
        elif d.get("kind") == "text":
            answer["text"] = d.get("text")
        data_out = {"kind": "answer", "question": match_text, "fp": fp or None, "answer": answer}
        if d.get("problem") is not None:
            data_out["problem"] = d["problem"]
        return dict(common, section="qa_overrides", data=data_out)
    if kind == "failure_note":
        return dict(common, section="qa_overrides", data={"kind": "failure_note", "error": d.get("error"), "match": match_text})
    return reject(base, f"rule kind {kind!r} is not one the registry knows")


def read_webapp(path, snapshot_dir, scripts, by_name, rep):
    if not os.path.isfile(path):
        rep.notes.append("the web app database does not exist: nothing to import")
        return []
    rep.files.append(show(path))
    rows = snapshot_rules(path, snapshot_dir)
    if rows is None:
        rep.notes.append("the database has no rules table: nothing to import")
        return []
    rep.notes.append("read through a snapshot (read-only connection, SQLite backup call); the live file is not hashed because the running app changes it")
    return [web_candidate(item, scripts, by_name) for item in rows]


def read_learned(path, rep):
    if not os.path.isfile(path):
        rep.notes.append("rules\\learned_readings.json does not exist yet (the first approval of a reading creates it): nothing to import")
        return []
    rep.files.append(show(path))
    base = {"store": "wording_proposer", "ref": "learned_readings.json", "legacy_kind": "file"}
    try:
        with open(path, encoding="utf-8") as fh:
            doc = json.load(fh)
    except ValueError as e:
        return [reject(base, f"the file is not valid JSON ({e})")]
    if not (isinstance(doc, dict) and doc.get("format") == "learned_readings.v1" and isinstance(doc.get("rules"), list)):
        return [reject(base, "the file is not a learned_readings.v1 document with a list of rules")]
    out = []
    for rule in doc["rules"]:
        rid = rule.get("id") if isinstance(rule, dict) else None
        item = {"store": "wording_proposer", "ref": str(rid or "?"), "legacy_kind": "cd1"}
        if not isinstance(rule, dict):
            out.append(reject(item, "the entry is not a rule"))
            continue
        prov = rule.get("provenance") if isinstance(rule.get("provenance"), dict) else {}
        on = date10(prov.get("approved_on") or prov.get("approved_at") or prov.get("date"))
        out.append(dict(item, insurer="godigit", section="wording_rules", script=None, data={"kind": "cd1_reading", "rule": rule},
                        status="approved", approved={"by": "user", "on": on}, explanation="", created=on))
    return out


def read_feedback(folder, rep):
    if not os.path.isdir(folder):
        rep.notes.append("tools\\feedback\\store does not exist yet (the first real `loop.py apply` creates it): nothing to import")
        return []
    out = []
    rules_dir = os.path.join(folder, "rules")
    for name in sorted(os.listdir(rules_dir)) if os.path.isdir(rules_dir) else []:
        if not name.endswith(".json"):
            continue
        path = os.path.join(rules_dir, name)
        rep.files.append(show(path))
        insurer = name[:-5]
        try:
            with open(path, encoding="utf-8") as fh:
                rules = json.load(fh)["rules"]
        except (ValueError, KeyError, TypeError) as e:
            out.append(reject({"store": "feedback", "ref": f"rules/{name}", "legacy_kind": "rename"}, f"the file cannot be read ({e!r})"))
            continue
        for r in rules:
            item = {"store": "feedback", "ref": f"rules/{name}#{r.get('id', '?') if isinstance(r, dict) else '?'}", "legacy_kind": "rename"}
            if insurer not in INSURERS or not isinstance(r, dict):
                out.append(reject(item, f"{insurer!r} is not an insurer of the registry" if insurer not in INSURERS else "the entry is not a rule"))
                continue
            data = {"action": "map", "name_kind": COLUMN_KIND.get(r.get("column"), "text"), "from": r.get("from"), "to": r.get("to"), "column": r.get("column")}
            for k in ("products", "sub_products"):
                if r.get(k):
                    data[k] = sorted(r[k])
            on = date10(r.get("date"))
            out.append(dict(item, insurer=insurer, section="aliases", script=None, data=data, status="approved" if r.get("status") == "active" else "disabled",
                            approved={"by": "user", "on": on}, explanation=r.get("note") or "", created=on))
    memory = os.path.join(folder, "memory", "corrections.jsonl")
    if os.path.isfile(memory):
        rep.files.append(show(memory))
        with open(memory, encoding="utf-8") as fh:
            lines = [ln for ln in fh.read().splitlines() if ln.strip()]
        for n, line in enumerate(lines, 1):
            try:
                e = json.loads(line)
                item = {"store": "feedback", "ref": f"memory/corrections.jsonl#{e['id']}", "legacy_kind": "correction"}
            except (ValueError, KeyError, TypeError):
                out.append(reject({"store": "feedback", "ref": f"memory/corrections.jsonl#line-{n}", "legacy_kind": "correction"}, "the line is not a correction"))
                continue
            if e.get("insurer") not in INSURERS:
                out.append(reject(item, f"{e.get('insurer')!r} is not an insurer of the registry"))
                continue
            data = {"kind": "qa_correction", "id": e["id"], "decision": e.get("decision"), "what": e.get("what") or "", "column": e.get("column") or "",
                    "rows": e.get("rows") if isinstance(e.get("rows"), int) else -1, "grid_check": e.get("grid_check") or "", "note": e.get("note") or ""}
            on = date10(e.get("date"))
            out.append(dict(item, insurer=e["insurer"], section="qa_overrides", script=None, data=data, status="approved",
                            approved={"by": "user", "on": on}, explanation="", created=on))
    cases = os.path.join(folder, "cases")
    if os.path.isdir(cases):
        n = sum(len([f for f in files if f.endswith(".json")]) for _, _, files in os.walk(cases))
        rep.notes.append(f"{n} case file(s) under cases\\ are regression fixtures (corrected cards): listed here, not copied into the registry")
    return out


def read_preflight(path, by_file, rep):
    if not os.path.isfile(path):
        rep.notes.append("standing_reviewed.json does not exist: nothing to import")
        return []
    rep.files.append(show(path))
    with open(path, encoding="utf-8") as fh:
        notes = json.load(fh).get("notes", {})
    out = []
    for file in sorted(notes):
        slug = next((i for i in INSURERS if file.startswith(i)), None)
        for note, reason in notes[file].items():
            item = {"store": "preflight", "ref": f"{file}#{short(note)}", "legacy_kind": "standing_reason"}
            if slug is None:
                out.append(reject(item, f"{file!r} is no converter of an insurer of the registry"))
                continue
            pending = str(reason).strip().lower().startswith(NOT_REVIEWED)
            out.append(dict(item, insurer=slug, section="standing_notes", script=by_file.get(file),
                            data={"action": "standing_reason", "text": note, "reason": reason},
                            status="unreviewed" if pending else "approved", approved=None if pending else {"by": "repo", "on": ""}, explanation="", created=""))
    return out


def read_blockers(path, rep):
    """-> (categories, candidates)"""
    if not os.path.isfile(path):
        rep.notes.append("blockers.json does not exist: nothing to import")
        return None, []
    rep.files.append(show(path))
    with open(path, encoding="utf-8") as fh:
        book = json.load(fh)
    out = []
    for n, r in enumerate(book.get("rules", []), 1):
        item = {"store": "blockers", "ref": f"rules#{short(str(r.get('insurer')), str(r.get('pattern')))}", "legacy_kind": "rule"}
        insurer = GLOBAL if r.get("insurer") == "*" else r.get("insurer")
        if insurer != GLOBAL and insurer not in INSURERS:
            out.append(reject(item, f"{r.get('insurer')!r} is not an insurer of the registry"))
            continue
        out.append(dict(item, insurer=insurer, section="wording_rules", script=None,
                        data={"kind": "blocker_pattern", "pattern": r.get("pattern"), "category": r.get("category"), "order": n},
                        status="approved", approved={"by": "repo", "on": ""}, explanation="", created=""))
    for d in book.get("decisions", []):
        item = {"store": "blockers", "ref": f"decisions#{short(str(d.get('insurer')), str(d.get('pattern')))}", "legacy_kind": "decision"}
        if d.get("insurer") not in INSURERS and d.get("insurer") != "*":
            out.append(reject(item, f"{d.get('insurer')!r} is not an insurer of the registry"))
            continue
        out.append(dict(item, insurer=GLOBAL if d.get("insurer") == "*" else d["insurer"], section="standing_notes", script=None,
                        data={"action": "ruling", "pattern": d.get("pattern"), "ruling": d.get("ruling"), "resolver": d.get("resolver") or "", "date": d.get("date") or ""},
                        status="approved", approved={"by": "user", "on": ""}, explanation="", created=""))
    return book.get("categories"), out


# ------------------------------------------------------------------ the import
def apply(reg, rep, c):
    rep.found += 1
    rep.by_kind[c["legacy_kind"]] += 1
    if "reason" in c:
        rep.rejected.append((c["ref"], c["reason"]))
        return
    try:
        outcome, _ = reg.add(c["insurer"], c["section"], c["data"], approved=c["approved"], status=c["status"], script=c.get("script"),
                             explanation=c.get("explanation", ""), created=c.get("created", ""),
                             source={"store": rep.name, "ref": c["ref"], "legacy_kind": c["legacy_kind"]})
    except Conflict as e:
        rep.conflicts.append((c["ref"], str(e)))
    except RegistryError as e:
        rep.rejected.append((c["ref"], str(e)[:400]))
    else:
        if outcome == "added":
            rep.added += 1
            rep.into[f"{c['section']}/{c['status']}"] += 1
        else:
            rep.merged += 1


def legacy_files(paths):
    """the legacy files that can be hashed (the live database cannot: the running app writes to it)"""
    found = [paths["standing"], paths["blockers"], paths["learned"], paths["webapp_scripts"]]
    if os.path.isdir(paths["feedback"]):
        found += [os.path.join(d, f) for d, _, files in os.walk(paths["feedback"]) for f in files]
    return sorted(p for p in found if os.path.isfile(p))


def render(report):
    t = report["totals"]
    lines = ["# Registry migration report", "",
             "Written by `registry\\migrate_legacy.py`. The legacy stores were only read; the live web app database through a snapshot.", "",
             "## Per legacy store", "",
             "| legacy store | read | added | merged (duplicates) | rejected | conflicts | in the registry |", "|---|---:|---:|---:|---:|---:|---:|"]
    for name in STORE_ORDER:
        s = report["stores"][name]
        lines.append(f"| {name} | {s['found']} | {s['added']} | {s['merged']} | {len(s['rejected'])} | {len(s['conflicts'])} | {s['added'] + s['merged']} |")
    lines += ["", "## What each store held (by its own kind)", ""]
    for name in STORE_ORDER:
        s = report["stores"][name]
        lines.append(f"- **{name}**: " + (", ".join(f"{k} {v}" for k, v in s["by_legacy_kind"].items()) or "nothing") + (f" - into {', '.join(f'{k} {v}' for k, v in s['added_into'].items())}" if s["added_into"] else ""))
        lines += [f"  - {note}" for note in s["notes"]]
    lines += ["", "## The registry after the run", "", f"Entries: {t['total']} (by status: {t['by_status']}); blocker categories in the taxonomy: {t['blocker_categories']}.", "",
              "| namespace | aliases | wording_rules | standing_notes | qa_overrides |", "|---|---:|---:|---:|---:|"]
    for name, c in t["by_insurer"].items():
        if any(c.values()):
            lines.append(f"| {name} | {c['aliases']} | {c['wording_rules']} | {c['standing_notes']} | {c['qa_overrides']} |")
    problems = [(n, "rejected", r) for n in STORE_ORDER for r in report["stores"][n]["rejected"]] + [(n, "conflict", r) for n in STORE_ORDER for r in report["stores"][n]["conflicts"]]
    lines += ["", "## Rejected and in conflict", ""]
    lines += [f"- {n}: {kind} `{r['ref']}`: {r['reason']}" for n, kind, r in problems] or ["- none"]
    lines += ["", "## Legacy files unchanged", "", "- " + ("every hashed legacy file is byte-identical to before the run" if report["legacy_unchanged"] else "**A LEGACY FILE CHANGED DURING THE RUN**")]
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description="One-way import of the five legacy rule stores into registry\\rules_registry.json (nothing there is written).")
    ap.add_argument("--out", default=DEFAULT_PATH, help="the registry file to write (default: registry\\rules_registry.json)")
    ap.add_argument("--dry-run", action="store_true", help="do everything but write the registry")
    ap.add_argument("--fresh", action="store_true", help="start from an empty registry instead of merging into the file")
    ap.add_argument("--report", help="write the report here (a .md, and the same figures as .json beside it)")
    ap.add_argument("--snapshot-dir", help="keep the snapshot of the web app database in this folder (default: a temporary one, removed afterwards)")
    for key, default in DEFAULTS.items():
        ap.add_argument("--" + key.replace("_", "-"), default=default, help=f"default: {show(default)}")
    a = ap.parse_args(argv)
    paths = {key: getattr(a, key) for key in DEFAULTS}
    out = os.path.abspath(a.out)
    if _inside(out, os.path.join(ROOT, "output")):
        print("refusing --out inside output\\: that folder holds the uploads")
        return 3
    try:
        reg = Registry() if a.fresh else Registry.load(out, missing_ok=True)
    except RegistryError as e:
        print(f"the registry file cannot be used: {e}")
        return 3
    before = {p: sha(p) for p in legacy_files(paths)}
    reps = {name: StoreReport(name) for name in STORE_ORDER}
    scripts, by_name, by_file = read_scripts(paths["webapp_scripts"])
    categories, blockers = read_blockers(paths["blockers"], reps["blockers"])
    if categories is not None:
        try:
            reg.set_blocker_categories(categories)
        except RegistryError as e:
            print(f"the categories of blockers.json cannot be used: {e}")
            return 3
    batches = [("webapp_memory", read_webapp(paths["webapp_db"], a.snapshot_dir, scripts, by_name, reps["webapp_memory"])),
               ("wording_proposer", read_learned(paths["learned"], reps["wording_proposer"])),
               ("feedback", read_feedback(paths["feedback"], reps["feedback"])),
               ("preflight", read_preflight(paths["standing"], by_file, reps["preflight"])),
               ("blockers", blockers)]
    for name, items in batches:
        for c in items:
            apply(reg, reps[name], c)
    problems = reg.validate()
    if problems:
        print(f"BUG: the registry built is not valid: {problems[0]} (and {len(problems) - 1} more)")
        return 3
    try:
        changed = False if a.dry_run else reg.save(out)
    except RegistryError as e:
        print(f"the registry cannot be written: {e}")
        return 3
    after = {p: sha(p) for p in before}
    report = {"stores": {n: reps[n].as_dict() for n in STORE_ORDER}, "totals": reg.counts(), "legacy_unchanged": before == after,
              "dry_run": bool(a.dry_run), "out": show(out)}
    if a.report:
        os.makedirs(os.path.dirname(os.path.abspath(a.report)), exist_ok=True)
        with open(a.report, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(render(report))
        with open(os.path.splitext(a.report)[0] + ".json", "w", encoding="utf-8", newline="\n") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1, sort_keys=True)
            fh.write("\n")
    print(f"{'DRY RUN - nothing written' if a.dry_run else ('written' if changed else 'unchanged')}: {show(out)}")
    print(f"{'legacy store':<18}{'read':>6}{'added':>7}{'merged':>8}{'rejected':>10}{'conflicts':>11}")
    for n in STORE_ORDER:
        s = reps[n]
        print(f"{n:<18}{s.found:>6}{s.added:>7}{s.merged:>8}{len(s.rejected):>10}{len(s.conflicts):>11}")
    t = report["totals"]
    print(f"registry: {t['total']} entries {t['by_status']}, {t['blocker_categories']} blocker categories; legacy files unchanged: {report['legacy_unchanged']}")
    bad = [(n, r) for n in STORE_ORDER for r in reps[n].rejected + reps[n].conflicts]
    for n, (ref, why) in bad[:20]:
        print(f"  NOT IMPORTED {n} {ref}: {why[:200]}")
    if not report["legacy_unchanged"]:
        print("A LEGACY FILE CHANGED DURING THE RUN")
        return 3
    return 2 if bad else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
