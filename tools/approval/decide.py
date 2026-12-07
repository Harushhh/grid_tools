"""The person's choices.  This is the only code of the queue that writes: the rule registry (every entry approved by the user), the testers' correction store and the run's
month-only choices.  The signed-in web page (api.py) and the tests reach it; run_month.py has no option that approves anything, and nothing a model wrote is applied.

    permanent     a rule for every later run (the registry)
    keep_flagged  remember that it stays flagged, or that the testers' change is a slip (the registry)
    one_off       this month's run only (overrides.json of the run): no rule
    escalate      the converter must change: a ruling the queue files under 'waiting for code', and a line in escalations.md
"""
import json
import os
import re

from . import config, runstore
from .items import feedback_store
from .ledger import CODE_RESOLVER, Ledger, registry_pkg

ACTIONS = ("permanent", "keep_flagged", "one_off", "escalate")
COLUMN_KIND = {"new_vehicle_makes": "makes", "new_rto_list": "rto"}           # as registry\migrate_legacy.py files a testers' rename
RESOLVER = CODE_RESOLVER + ", not the model"


def available(item, status="pending"):
    """{action: '' when it can be chosen, else why not}"""
    if status != "pending":
        why = "already settled" if status == "settled" else "already decided (undo it first)"
        return {a: why for a in ACTIONS}
    out = {a: "" for a in ACTIONS}
    kind = item["kind"]
    if kind == "question":
        out["keep_flagged"] = out["escalate"] = "a question has to be answered: choose 'this month only' if it is not a rule"
        if not item["question"].get("fp"):
            out["permanent"] = "this question has no fingerprint, so a rule could not find it again"
    elif kind == "standing_review":
        out["keep_flagged"] = out["one_off"] = "the converter leaves this note unflagged in its own code: only a code change can flag it"
    elif kind == "qa" and not item.get("renameable"):
        out["permanent"] = out["one_off"] = f"not a rename: {item.get('needs_code_because') or 'only a converter change can do it'}"
    return out


def norm_text(s):
    """webapp\\src\\memory.js normText: how the web app compares a question"""
    t = re.sub(r"[\w\-./:()\\]*\.(?:xlsx|xlsm|xlsb|xls|csv|pdf|json)\b", "<file>", str(s or "").lower(), flags=re.ASCII)
    t = re.sub(r"[0-9]+", "#", t)
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9#<>]+", " ", t)).strip()


def escalation_pattern(text):
    """a regular expression for this wording, its numbers free to change"""
    escaped = re.escape(re.sub(r"\s+", " ", str(text)).strip())
    escaped = re.sub(r"[0-9]+(?:\\?[.,][0-9]+)*", lambda m: r"\d+(?:[.,]\d+)*", escaped)
    return "^" + escaped.replace("\\ ", r"\s+") + "$"


def _name_pattern(column, name):
    return rf"^{column}\b.*'{re.escape(name)}'.*\bnot in the\b"


def _log_path(run, env=None):
    return run.file("decisions.jsonl") if run is not None else os.path.join(config.runs_root(env), "decisions.jsonl")


def history(run, env=None):
    path = _log_path(run, env)
    if not os.path.isfile(path):
        return []
    with open(path, encoding="utf-8") as fh:
        return [json.loads(line) for line in fh if line.strip()]


def _append(run, record, env=None):
    path = _log_path(run, env)
    config.refuse_output(path, "the decision log")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "a", encoding="utf-8", newline="\n") as fh:
        fh.write(json.dumps(record, ensure_ascii=False) + "\n")


def _escalations_line(run, item, note, env=None):
    path = run.file("escalations.md") if run is not None else os.path.join(config.runs_root(env), "escalations.md")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    new = not os.path.exists(path)
    with open(path, "a", encoding="utf-8", newline="\n") as fh:
        if new:
            fh.write("# Escalated to code (the converter must change)\n\n")
        fh.write(f"- {config.today()} `{item.get('script') or item['insurer']}` {item['kind']}: {item['title']}" + (f" - {note}" if note else "") + "\n")


class _Writer:
    """the registry, opened for one decision; saved once, validated, atomically"""

    def __init__(self, env, ref):
        self.registry, _ = registry_pkg()
        self.path = config.registry_file(env)
        self.reg = self.registry.Registry.load(self.path, missing_ok=True)
        self.ref, self.created, self.changed = ref, [], []

    def add(self, ns, section, data, script, explanation=""):
        try:
            how, entry = self.reg.add(ns, section, data, approved={"by": "user", "on": config.today()}, script=script, explanation=explanation,
                                      source={"store": "manual", "ref": self.ref, "legacy_kind": ""}, created=config.today())
        except self.registry.Conflict as e:
            raise config.ApprovalError(f"already decided differently - undo that first. {e}")
        except self.registry.InvalidEntry as e:
            raise config.ApprovalError(f"the registry refuses it: {e}")
        if how == "added" and not any(c["id"] == entry["id"] for c in self.created):
            self.created.append({"ns": ns, "section": section, "id": entry["id"]})
        return entry

    def entry(self, entry_id):
        for ns, section, e in self.reg.entries():
            if e["id"] == entry_id:
                return ns, section, e
        raise config.ApprovalError(f"the registry has no entry {entry_id}")

    def change(self, entry_id, **fields):
        ns, section, e = self.entry(entry_id)
        self.changed.append({"ns": ns, "section": section, "before": json.loads(json.dumps(e))})
        e.update(fields)
        if not any(s == {"store": "manual", "ref": self.ref, "legacy_kind": ""} for s in e["sources"]):
            e["sources"] = sorted(e["sources"] + [{"store": "manual", "ref": self.ref, "legacy_kind": ""}], key=lambda s: (s["store"], s["ref"], s["legacy_kind"]))

    def save(self):
        if self.created or self.changed:
            try:
                self.reg.save(self.path)
            except self.registry.RegistryError as e:
                raise config.ApprovalError(f"the registry refuses it: {e}")


def _ruling(writer, item, pattern, note):
    writer.add(item["insurer"], "standing_notes", {"action": "ruling", "pattern": pattern, "ruling": f"Escalated to code: {note or 'the converter must change'}",
                                                  "resolver": RESOLVER, "date": config.today()}, item.get("script"))


def _answer(item, value):
    q = item["question"]
    value = value or {}
    if q.get("kind") == "text":
        text = str(value.get("text", "")).strip()
        if not text and not q.get("blank_ok"):
            raise config.ApprovalError("type the answer")
        return {"text": text}, {"kind": "text", "text": text}
    options = {o["n"]: o["label"] for o in q.get("options", [])}
    try:
        picks = [int(x) for x in value.get("pick", [])]
    except (TypeError, ValueError):
        picks = []
    if not picks or any(p not in options for p in picks) or (not q.get("multi") and len(picks) != 1):
        raise config.ApprovalError("choose one of the question's options")
    return {"pick": picks}, {"kind": "choose", "labels": [options[p] for p in picks]}


def _target(names, kind, value):
    target = str(value or "").strip()
    names.require(kind, target)
    return target


def decide(item, action, *, run=None, value=None, note="", scope="script", names=None, env=None, web_rules=None):
    """take one choice on one item.  Returns the record written to the decision log (it is what undo() reads)."""
    if action not in ACTIONS:
        raise config.ApprovalError(f"unknown action {action!r}")
    ledger = Ledger.load(env, web_rules)
    overrides = run.overrides() if run is not None else {"aliases": {"rto": {}, "makes": {}}, "notes": [], "answers": [], "renames": []}
    status = ledger.status(item, overrides)["status"]
    why_not = available(item, status).get(action)
    if why_not:
        raise config.ApprovalError(why_not)
    note = str(note or "").strip()[:2000]
    if action == "one_off" and run is None:
        raise config.ApprovalError("there is no run to apply it to")
    kind, insurer = item["kind"], item["insurer"]
    script = item.get("script") if scope != "insurer" else None
    ref = f"queue:{run.ref() if run is not None else 'standing'}#{item['id']}"
    writer = _Writer(env, ref)
    added = {"notes": [], "aliases": [], "answers": [], "renames": []}
    feedback = []

    if kind == "note":
        undecided = [w for w in item["wordings"] if ledger.note_status(insurer, item.get("script"), w, item.get("grid_notes", {}).get(w, ""), overrides) is None]
        quiet = [(w, item.get("grid_notes", {}).get(w) or w) for w in undecided]          # as the web app: the grid's note when there is one, else the flag
        if action == "permanent":
            how = str((value or {}).get("how", "ignore")) if isinstance(value, dict) else str(value or "ignore")
            if how not in ("ignore", "explain"):
                raise config.ApprovalError("a note is either 'ignore' (no action needed) or 'explain' (with your words)")
            if how == "explain" and not note:
                raise config.ApprovalError("write your explanation")
            for wording, grid_text in quiet:
                writer.add(insurer, "standing_notes", {"action": how, "text": grid_text if how == "ignore" else wording}, script, note)
        elif action == "keep_flagged":
            for wording in undecided:
                writer.add(insurer, "standing_notes", {"action": "keep_flagged", "text": wording}, script, note)
        elif action == "one_off":
            added["notes"] = sorted({grid_text for _, grid_text in quiet})
        else:
            for pattern in sorted({escalation_pattern(w) for w in undecided}):
                _ruling(writer, item, pattern, note)
    elif kind == "name":
        name_kind, name = item["name_kind"], item["name"]
        if action == "permanent":
            writer.add(insurer, "aliases", {"action": "map", "name_kind": name_kind, "from": name, "to": _target(names, name_kind, value)}, script, note)
        elif action == "keep_flagged":
            writer.add(insurer, "aliases", {"action": "keep", "name_kind": name_kind, "from": name}, script, note)
        elif action == "one_off":
            added["aliases"] = [[name_kind, name, _target(names, name_kind, value)]]
        else:
            _ruling(writer, item, _name_pattern(item["column"], name), note)
    elif kind == "question":
        reply, stored = _answer(item, value)
        q = item["question"]
        if action == "permanent":
            labels = " ".join(o["label"] for o in q.get("options", []))
            writer.add(insurer, "qa_overrides", {"kind": "answer", "question": norm_text(f"{q.get('problem', '')} {labels}"), "fp": q.get("fp"), "answer": stored,
                                                 "problem": str(q.get("problem", ""))}, script, note)
        else:
            added["answers"] = [dict(reply, id=q["id"])]
    elif kind == "standing_review":
        _, _, entry = writer.entry(item["entry_id"])
        approved = {"by": "user", "on": config.today()}
        if action == "permanent":
            reason = str(value or note).strip()
            if not reason or reason.lower().startswith("not yet reviewed"):
                raise config.ApprovalError("write the reason this note needs no action")
            writer.change(item["entry_id"], status="approved", approved=approved, data=dict(entry["data"], reason=reason))
        else:
            writer.change(item["entry_id"], status="disabled", approved=approved)
            _ruling(writer, item, escalation_pattern(item["title"]), note)
    else:
        feedback = _decide_qa(writer, item, action, note, names, env, added)

    writer.save()
    if run is not None and any(added.values()):
        _apply_overrides(run, added)
    record = {"at": config.now(), "item": item["id"], "kind": kind, "title": item["title"], "action": action, "value": value, "note": note, "scope": scope,
              "created": writer.created, "changed": writer.changed, "overrides": added, "feedback": feedback}
    _append(run, record, env)
    if action == "escalate":
        _escalations_line(run, item, note, env)
    return record


def _decide_qa(writer, item, action, note, names, env, added):
    if action == "one_off":
        added["renames"] = [dict(item["rename"], item=item["id"], id=item["qa_id"], status="active")]
        return []
    review = runstore.read_json(os.path.join(item["review_dir"], "review.json"))
    if not review:
        raise config.ApprovalError("the testers' review this item came from is gone: ingest it again")
    cluster = next((c for c in review["clusters"] if f"{review['id']}-{c['id']}" == item["qa_id"]), None)
    if cluster is None:
        raise config.ApprovalError("the testers' review no longer has this group of changes")
    if action == "permanent" and item.get("verdict") == "breaks a rule" and not note:
        raise config.ApprovalError("approving a change that breaks a rule needs your note saying why")
    if action == "escalate" and item.get("renameable"):
        _ruling(writer, item, escalation_pattern(item["title"]), note)
        return []
    store, folder = feedback_store(), config.feedback_store(env)
    decision = "slip" if action == "keep_flagged" else "approve"
    store.keep(review, cluster, decision, note or ("escalated to code" if action == "escalate" else ""), "the user", names, config.today(), folder)
    entry_id = item["qa_id"]
    if action == "permanent":
        rule = item["rename"]
        data = {"action": "map", "name_kind": COLUMN_KIND.get(rule["column"], "text"), "from": rule["from"], "to": rule["to"], "column": rule["column"]}
        for k in ("products", "sub_products"):
            if rule.get(k):
                data[k] = sorted(rule[k])
        writer.add(item["insurer"], "aliases", data, None, note)
    writer.add(item["insurer"], "qa_overrides", {"kind": "qa_correction", "id": entry_id, "decision": decision, "what": item["title"], "column": item.get("column", ""),
                                                 "rows": int(item.get("rows") or 0), "grid_check": item.get("verdict", ""), "note": note}, None)
    if action == "escalate":
        _ruling(writer, item, escalation_pattern(item["title"]), note)
    return [{"insurer": item["insurer"], "id": entry_id}]


def _apply_overrides(run, added, remove=False):
    o = run.overrides()
    for text in added.get("notes", []):
        if remove:
            o["notes"] = [t for t in o["notes"] if t != text]
        elif text not in o["notes"]:
            o["notes"].append(text)
    for kind, name, target in added.get("aliases", []):
        if remove:
            o["aliases"][kind].pop(name, None)
        else:
            o["aliases"][kind][name] = target
    for answer in added.get("answers", []):
        o["answers"] = [a for a in o["answers"] if a.get("id") != answer["id"]] + ([] if remove else [answer])
    for rename in added.get("renames", []):
        o["renames"] = [r for r in o["renames"] if r.get("item") != rename["item"]] + ([] if remove else [rename])
    run.save_overrides(o)


def _forget_feedback(folder, insurer, entry_id):
    store = feedback_store()
    memory = os.path.join(folder, "memory", "corrections.jsonl")
    if os.path.isfile(memory):
        with open(memory, encoding="utf-8") as fh:
            lines = [ln for ln in fh.read().splitlines() if ln.strip() and json.loads(ln).get("id") != entry_id]
        with open(memory, "w", encoding="utf-8", newline="\n") as fh:
            fh.write("".join(ln + "\n" for ln in lines))
    rules_path = store.rules_path(insurer, folder)
    if os.path.isfile(rules_path):
        kept = [r for r in store.load_rules(insurer, folder) if r.get("id") != entry_id]
        with open(rules_path, "w", encoding="utf-8", newline="\n") as fh:
            json.dump({"rules": kept}, fh, ensure_ascii=False, indent=1)
            fh.write("\n")
    case = store.case_path(insurer, entry_id, folder)
    if os.path.isfile(case):
        os.remove(case)


def undo(item_id, *, run=None, env=None):
    """take back the latest choice made here on an item (not a decision made in the web app's memory or imported from before)"""
    taken = [r for r in history(run, env) if r.get("item") == item_id]
    if not taken or taken[-1].get("action") == "undo":
        raise config.ApprovalError("there is no choice made on this page to take back")
    record = taken[-1]
    writer = _Writer(env, "undo")
    for created in record.get("created", []):
        block = writer.reg.doc["insurers"][created["ns"]][created["section"]]
        block[:] = [e for e in block if e["id"] != created["id"]]
        writer.created.append(created)
    for changed in record.get("changed", []):
        block = writer.reg.doc["insurers"][changed["ns"]][changed["section"]]
        block[:] = [changed["before"] if e["id"] == changed["before"]["id"] else e for e in block]
        writer.changed.append(changed)
    writer.save()
    if run is not None:
        _apply_overrides(run, record.get("overrides", {}), remove=True)
    for f in record.get("feedback", []):
        _forget_feedback(config.feedback_store(env), f["insurer"], f["id"])
    back = {"at": config.now(), "item": item_id, "action": "undo", "of": record["at"], "title": record.get("title", "")}
    _append(run, back, env)
    return back
