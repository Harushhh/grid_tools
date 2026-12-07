"""families - how one unresolved flag cluster is decided (Phase 3 of PLAN_90_AUTOMATION.md).  Every cluster ends in exactly ONE record.

    cd1               Go Digit's notice about a CD1 text it could not read (the rules propose; no model);
    alias_candidate   a RTO or make group name the converter could not find in the master (any insurer);
    note_decision     any other note (any insurer): keep it flagged / leave it out / explained - only a note with no rate, limit, band, make, place or date word reaches the local model;
    guard             a category the registry's taxonomy says is not decided as data.

`triage_cluster` is the one entry point: it routes, and it is the safety net - a family that raises or returns a record that fails the checks becomes an escalation that says so, so a bug can only make a
record safer and one bad cluster never stops a run."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import core

from . import alias_candidate, cd1, guard, note_decision


def route(cluster, ctx):
    """the family module for a cluster: the registry's 'skip' categories first, then the two closed notice shapes, then the note family"""
    if ctx.resolver_of(cluster["category"]).startswith("skip"):
        return guard
    if cd1.matches(cluster):
        return cd1
    if alias_candidate.matches(cluster):
        return alias_candidate
    return note_decision


def triage_cluster(cluster, ctx):
    family = route(cluster, ctx)
    try:
        rec = family.triage(cluster, ctx)
    except Exception as e:                                     # a family that raises: the cluster is still answered, and it says what happened
        return core.escalation(cluster, [f"family_error:{type(e).__name__}"], family.NAME, "guard", {"error": str(e)[:300]}, profile=core._profile_of(ctx, cluster))
    if cluster.get("ruling"):                                  # an approved ruling about this family of notes goes with the record, for whoever looks at it
        rec["evidence"]["approved_ruling"] = str(cluster["ruling"])[:400]
    problems = core.record_problems(rec, ctx.schema, core._profile_of(ctx, cluster))
    if problems:
        return core.escalation(cluster, ["record_failed_validation"], family.NAME, "guard", {"problems": problems[:3]}, profile=core._profile_of(ctx, cluster))
    return rec
