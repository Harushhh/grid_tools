"""cluster_input - the ONLY door through which flags reach the triage (Phase 3 of PLAN_90_AUTOMATION.md, 6 Dec 2026).  Nothing here reads a grid or an upload, and nothing writes.

The triage is fed by the flag-cluster export of grid_core.flags (`flag_clusters.v1`): the `Manual Review Required` notes of one or many runs, folded into decision points.  This module

  * reads such an export from a file, or builds one from capture folders (tools\\edge_cases\\capture.py) with the registry's own sorter (approved blocker patterns and rulings);
  * hands over the UNRESOLVED clusters only.  The settled ones (an approved entry already decided them, the decision-only B* notes the registry settled) are counted and never sent: they need no inference;
  * makes every cluster unique (one per insurer and folded note) and refuses a malformed one by name instead of guessing what it meant.

A cluster that is unresolved but decision-only (a B* note nobody has settled yet) IS handed over: deciding it is exactly the data decision the note family is for.
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import guards
import schema_ref

ROOT = guards.ROOT
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
from grid_core import flags
from grid_core import rules as grid_rules

REQUIRED = {"insurer": str, "cluster": str, "pattern": str, "example": str, "category": str, "bucket": str, "rows_total": int, "rows_exact": bool}


class InputError(ValueError):
    pass


def read_doc(path):
    """the flag-cluster export in a file; anything else is an InputError that names the file"""
    try:
        with open(path, encoding="utf-8") as fh:
            doc = json.load(fh)
    except (OSError, ValueError) as e:
        raise InputError(f"{path} cannot be read as JSON ({e})")
    if not (isinstance(doc, dict) and doc.get("schema") == flags.SCHEMA and isinstance(doc.get("unresolved"), list)):
        raise InputError(f"{path} is not a {flags.SCHEMA} export (it has no schema line or no list of unresolved clusters)")
    return doc


def from_captures(directories, rules=None):
    """the export of one or more capture folders: every `Manual Review Required` note they hold, clustered and sorted by the registry's approved blocker patterns"""
    items = []
    for d in directories:
        if not os.path.isfile(os.path.join(d, "cases.jsonl")):
            raise InputError(f"{d} is not a capture folder (no cases.jsonl)")
        items += flags.from_capture(d)
    return flags.export(items, flags.Sorter(rules if rules is not None else grid_rules.Rules.load()))


def _malformed(c):
    if not isinstance(c, dict):
        return "not an object"
    for key, kind in REQUIRED.items():
        v = c.get(key)
        if not isinstance(v, kind) or (kind is int and isinstance(v, bool)):
            return f"{key} is missing or not a {kind.__name__}"
        if kind is str and not v.strip():
            return f"{key} is empty"
    return ""


DECISIONS = ("keep_flagged", "ignore", "explain", "standing_reason")


def decided_by(cluster, rules):
    """(entry id, action) of an approved standing note that already decides this very note, or None: the person is never asked twice.  The registry's own identity decides what 'this very note' means
    (keep_flagged: a changed number is another note; ignore: numbers do not matter).  A family of several wordings counts as decided only by an ignore, which covers them all."""
    reg = guards.registry_module()
    for _, e in rules.of("standing_notes"):
        d = e["data"]
        action = d.get("action")
        if action not in DECISIONS or (cluster.get("n_raw") != 1 and action != "ignore"):
            continue
        try:
            if reg.identity("standing_notes", dict(d, text=cluster["example"])) == reg.identity("standing_notes", d):
                return e["id"], action
        except reg.RegistryError:
            continue
    return None


def select(doc, insurers=None, rules_for=None):
    """-> (clusters, report).  clusters: the unresolved, unique, well-formed ones that no approved decision already covers, biggest first per insurer.  report: how many came in, what was left out
    and why (never silently).  `rules_for(insurer)` gives the approved entries (a grid_core.rules.Rules); without it no cluster is held back as already decided."""
    wanted = set(insurers) if insurers else None
    report = {"settled_in_export": len(doc.get("settled") or []), "unresolved_in_export": len(doc["unresolved"]), "filtered_out_by_insurer": 0, "skipped": [], "sent": 0,
              "by_insurer": {}}
    seen, out = set(), []
    for c in doc["unresolved"]:
        why = _malformed(c)
        if not why and c["insurer"] not in schema_ref.INSURERS:
            why = f"insurer {c['insurer']!r} has no profile"
        if why:
            report["skipped"].append({"insurer": c.get("insurer") if isinstance(c, dict) else None, "cluster": (c.get("cluster") if isinstance(c, dict) else None), "reason": "malformed: " + why})
            continue
        if wanted is not None and c["insurer"] not in wanted:
            report["filtered_out_by_insurer"] += 1
            continue
        key = (c["insurer"], c["cluster"])
        if key in seen:
            report["skipped"].append({"insurer": c["insurer"], "cluster": c["cluster"], "reason": "duplicate"})
            continue
        seen.add(key)
        if c.get("settled"):                                   # an export should never list a settled cluster as unresolved; if one does, it is not sent
            report["skipped"].append({"insurer": c["insurer"], "cluster": c["cluster"], "reason": "settled_by_an_approved_entry"})
            continue
        decided = decided_by(c, rules_for(c["insurer"])) if rules_for is not None else None
        if decided:
            report["skipped"].append({"insurer": c["insurer"], "cluster": c["cluster"], "reason": f"already_decided: {decided[1]} by {decided[0]}"})
            continue
        out.append(c)
    out.sort(key=lambda c: (c["insurer"], -c["rows_total"], c["cluster"]))
    report["sent"] = len(out)
    for c in out:
        report["by_insurer"][c["insurer"]] = report["by_insurer"].get(c["insurer"], 0) + 1
    return out, report
