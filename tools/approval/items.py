"""What waits for a decision, built from a conversion, from the rule registry and from a testers' review.  Reads only.

    note             flagged wordings that differ only in their numbers: one decision covers all their rows
    name             a group name the master lacks: one decision for every row that carries it
    question         a question the converter could not answer: the run waits for it
    standing_review  a reason the converters already use to leave a note unflagged, that no person has reviewed (Phase 1 imported them as unreviewed)
    qa               one group of changes the testing team made to an upload (tools\\feedback)
"""
import collections
import csv
import hashlib
import importlib.util
import json
import os
import sys

from . import config

PREFIX = "Manual Review Required: "
PROPOSER = os.path.join(config.ROOT, "tools", "wording_proposer")


def item_id(insurer, script, kind, key):
    return "it-" + hashlib.sha256("\x1f".join((insurer, script or "", kind, key)).encode("utf-8")).hexdigest()[:14]


def notes_of(remark):
    """the flagged notes of one remarks cell: Manual Review Required: [a] | [b]"""
    at = str(remark).find(PREFIX)
    if at < 0:
        return []
    body = str(remark)[at + len(PREFIX):].strip()
    return body[1:-1].split("] | [") if body.startswith("[") and body.endswith("]") else [body]


def read_upload(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def rows_by_note(rows):
    out = collections.OrderedDict()
    for number, row in enumerate(rows):
        for note in notes_of(row.get("remarks", "")):
            out.setdefault(note, set()).add(number)
    return out


def _proposer():
    """the name-note reader and the risk words of tools\\wording_proposer"""
    if PROPOSER not in sys.path:
        sys.path.append(PROPOSER)
    import guards
    from families import alias_candidate
    return alias_candidate, guards


def feedback_store():
    spec = importlib.util.spec_from_file_location("grid_feedback_store", os.path.join(config.ROOT, "tools", "feedback", "store.py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def from_conversion(conv, month, rows, report, rules, names):
    """the note and name items of one conversion: `rows` is its upload, `report` its GRID_REPORT_FILE, `rules` a grid_core.rules.Rules for the sorting"""
    from grid_core import flags
    alias_candidate, guards = _proposer()
    insurer, script = conv["insurer"], conv["id"]
    flagged = rows_by_note(rows)
    grid_note = {n.get("note"): n.get("grid_note") or "" for n in (report or {}).get("notes", [])}
    named, plain = collections.OrderedDict(), collections.OrderedDict()
    for note, ids in flagged.items():
        parsed = alias_candidate.parse(note)
        if not parsed:
            plain[note] = ids
            continue
        for name in parsed["names"]:
            n = named.setdefault((parsed["kind"], parsed["col"], name), {"ids": set(), "wordings": [], "hint": ""})
            n["ids"] |= ids
            n["wordings"].append(note)
            n["hint"] = n["hint"] or parsed["hints"].get(name, "")
    out = []
    for (kind, column, name), n in named.items():
        out.append({"id": item_id(insurer, script, "name", f"{kind}|{column}|{name}"), "kind": "name", "insurer": insurer, "script": script, "month": month,
                    "title": name, "name": name, "name_kind": kind, "column": column, "wordings": sorted(n["wordings"]), "rows": len(n["ids"]), "rows_exact": True,
                    "hint": n["hint"], "near": names.near(kind, name) if names is not None else [], "risk": []})
    sorter = flags.Sorter(rules)
    items = [dict(insurer=insurer, note=note, case="run", rows=ids) for note, ids in plain.items()]
    for c in flags.cluster(items, sorter):
        wordings = sorted(note for note in plain if flags.fold(note) == c["cluster"])
        notes = {w: grid_note.get(w, "") for w in wordings}
        out.append({"id": item_id(insurer, script, "note", c["cluster"]), "kind": "note", "insurer": insurer, "script": script, "month": month,
                    "title": c["example"], "cluster": c["cluster"], "pattern": c["pattern"], "wordings": wordings, "grid_notes": notes,
                    "from_grid": any(notes.values()), "rows": c["rows_total"], "rows_exact": c["rows_exact"], "category": c["category"], "bucket": c["bucket"],
                    "settled": c["settled"], "settled_by": c["settled_by"], "ruling": c["ruling"], "resolver": c["resolver"], "risk": guards.risk_of(c["example"])})
    return out


def question_items(conv, month, questions):
    out = []
    for q in (questions or []):
        if q.get("status") != "pending":
            continue
        out.append({"id": item_id(conv["insurer"], conv["id"], "question", f"{q.get('fp')}|{q.get('problem')}"), "kind": "question", "insurer": conv["insurer"],
                    "script": conv["id"], "month": month, "title": q.get("question") or q.get("problem"), "wordings": [q.get("problem", "")], "question": q, "rows": None})
    return out


def standing_reviews(ledger):
    """the standing reasons no person has reviewed, and those reviewed here"""
    out = []
    for ns, section, e, _, status in ledger.entries:
        d = e["data"]
        if section != "standing_notes" or d.get("action") != "standing_reason":
            continue
        if status != "unreviewed" and not any(s["store"] == "manual" for s in e["sources"]):
            continue
        out.append({"id": item_id(ns, e["scope"]["script"], "standing_review", e["id"]), "kind": "standing_review", "insurer": ns, "script": e["scope"]["script"],
                    "title": d["text"], "wordings": [d["text"]], "entry_id": e["id"], "reason": d.get("reason", ""), "rows": None})
    return out


def read_sheet_decisions(path):
    """what is already written in the DECISION column of corrections.xlsx: shown on the item, never applied"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Corrections" not in wb.sheetnames:
            raise config.ApprovalError(f"{os.path.basename(path)} has no sheet 'Corrections': it is not a review sheet of tools\\feedback\\loop.py")
        rows = list(wb["Corrections"].iter_rows(values_only=True))
    finally:
        wb.close()
    lines = iter(rows)
    head = [str(c or "") for c in next(lines, [])]
    if not {"id", "DECISION", "your note"} <= set(head):
        raise config.ApprovalError(f"{os.path.basename(path)}: the sheet 'Corrections' lacks the headers id, DECISION and your note")
    at_id, at_choice, at_note = head.index("id"), head.index("DECISION"), head.index("your note")
    return {str(r[at_id]): (str(r[at_choice] or "").strip().lower(), str(r[at_note] or "").strip()) for r in lines if r and r[at_id] not in (None, "")}


def qa_items(review, review_dir, script, month, sheet, names):
    """one item per group of changes of a testers' review (review.json of tools\\feedback\\loop.py); the grid check is the loop's own"""
    store = feedback_store()
    insurer, out = review["insurer"], []
    for c in review["clusters"]:
        rule, why = store.rule_from(c, names)
        qa_id = f"{review['id']}-{c['id']}"
        first = next(iter(c.get("rows") or []), {})
        whys = collections.Counter(r.get("why", "") for r in c.get("rows") or [])
        said, note = sheet.get(str(c["id"]), ("", ""))
        out.append({"id": item_id(insurer, script, "qa", qa_id), "kind": "qa", "insurer": insurer, "script": script, "month": month, "title": c["label"],
                    "wordings": [c["label"]], "qa_id": qa_id, "cluster_id": c["id"], "review_dir": review_dir.replace(os.sep, "/"), "column": c.get("column") or "",
                    "rows": c.get("count", 0), "rows_exact": True, "verdict": c.get("verdict", ""), "why": "; ".join(w for w, _ in whys.most_common(2) if w),
                    "evidence": first.get("evidence", ""), "playbook": c.get("playbook", ""), "decision_log": c.get("decision", ""), "renameable": bool(rule),
                    "rename": rule, "needs_code_because": why or "", "sheet_decision": said, "sheet_note": note})
    return out


def read_proposals(path):
    """{(insurer, cluster key): proposal} from tools\\wording_proposer\\triage.py: shown on the item, never applied"""
    if not os.path.isfile(path):
        return {}
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if not line.strip():
                continue
            r = json.loads(line)
            entry = r.get("entry") or {}
            out[(r["insurer"], r["cluster"]["key"])] = {"tier": r.get("tier"), "action": r.get("action"), "reasons": r.get("reasons", []),
                                                          "data": entry.get("data"), "explanation": entry.get("explanation", ""), "model": bool((r.get("model") or {}).get("used"))}
    return out


def attach_proposals(items, proposals):
    from grid_core import flags
    for item in items:
        if item["kind"] not in ("note", "name"):
            continue
        for wording in item["wordings"]:
            found = proposals.get((item["insurer"], flags.fold(wording)))
            if found:
                item["proposal"] = found
                break
    return items
