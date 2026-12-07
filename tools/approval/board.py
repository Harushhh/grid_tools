"""The queue: every item with its status - the questions that stop a run first, then the items one decision of which covers the most rows.  Reads only.

Items come from the registry (the standing reasons never reviewed), from the newest monthly run of each converter, and from every testers' review.  By default only what is
pending is shown; settled notes, decisions already taken and escalations are there with show='all'."""
import sys

from . import config, runstore
from .decide import available, history
from .items import standing_reviews
from .ledger import Ledger

if config.ROOT not in sys.path:
    sys.path.insert(0, config.ROOT)
from registry import search  # noqa  (what a rule cannot tell apart; nothing is applied)

STATUSES = ("pending", "permanent", "keep_flagged", "one_off", "escalated", "settled")
KIND_ORDER = {"question": 0, "name": 1, "note": 1, "qa": 1, "standing_review": 2}


def collect(ledger, root=None):
    """(items, runs) - one item per id, from the newest run that has it"""
    runs = []
    for run in runstore.list_runs(root):
        state = run.state()
        runs.append((state.get("month", ""), state.get("updated", ""), run, state))
    runs.sort(key=lambda t: (t[0], t[1]), reverse=True)
    items, seen, latest = list(standing_reviews(ledger)), set(), {}
    for _, _, run, state in runs:
        script = state.get("script")
        if state.get("attempts") and script not in latest:
            latest[script] = run.path
        for item in run.items():
            if item["kind"] != "qa" and latest.get(script) != run.path:
                continue                                    # an older month's flags: the newest run of the converter says what is still open
            if item["id"] in seen:
                continue
            seen.add(item["id"])
            items.append(dict(item, run=run.ref(root)))
    summary = [{"ref": run.ref(root), "insurer": state.get("insurer"), "script": state.get("script"), "month": state.get("month"), "status": state.get("status"),
                "rows": (state.get("draft") or {}).get("rows"), "flagged": (state.get("draft") or {}).get("flagged"), "updated": state.get("updated")}
               for _, _, run, state in runs]
    return items, summary


def _sort_key(item):
    rows = item.get("rows")
    return (STATUSES.index(item["status"]) if item["status"] != "pending" else -1, KIND_ORDER.get(item["kind"], 1), -(rows or 0), item["insurer"], item.get("title", ""))


def view(show="pending", env=None, web_rules=None, root=None):
    root = root or config.runs_root(env)
    ledger = Ledger.load(env, web_rules)
    items, runs = collect(ledger, root)
    overrides, taken, counts, rows_pending = {}, {}, {s: 0 for s in STATUSES}, 0
    for item in items:
        ref = item.get("run")
        if ref not in overrides:
            run = runstore.by_ref(ref, root) if ref else None
            overrides[ref] = run.overrides() if run else {"aliases": {"rto": {}, "makes": {}}, "notes": [], "answers": [], "renames": []}
            taken[ref] = {r.get("item"): r.get("action") for r in history(run, env)}           # the latest choice per item
        got = ledger.status(item, overrides[ref])
        item["status"], item["decided_by"], item["detail"] = got["status"], got["by"], got["detail"]
        item["actions"] = available(item, item["status"])
        if item["kind"] == "note":
            item["folds"] = search.folded_away(item.get("title", ""))          # what a rule made here would not tell apart
        item["undoable"] = taken[ref].get(item["id"]) not in (None, "undo")
        counts[item["status"]] = counts.get(item["status"], 0) + 1
        if item["status"] == "pending":
            rows_pending += item.get("rows") or 0
    shown = items if show == "all" else [i for i in items if i["status"] == "pending"]
    warnings = ledger.warnings()
    return {"items": sorted(shown, key=_sort_key), "counts": counts, "rows_pending": rows_pending, "total": len(items), "runs": runs, "warnings": warnings}


def find(item_id, env=None, web_rules=None, root=None):
    """(item, run or None) for a decision: always re-read from disk, never taken from the page"""
    root = root or config.runs_root(env)
    items, _ = collect(Ledger.load(env, web_rules), root)
    item = next((i for i in items if i["id"] == item_id), None)
    if item is None:
        raise config.ApprovalError("this item is no longer in the queue: reload the page")
    return item, (runstore.by_ref(item["run"], root) if item.get("run") else None)
