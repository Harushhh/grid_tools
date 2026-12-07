"""cd1 - Go Digit's own notice about a CD1 discount text it could not read.  This is the one family that is insurer-specific, because the text and the grammar are Go Digit's.

The rules are the proposer (the user's decision rule of 25 Nov 2026: no local model beat them), so no model is asked here.  The work is the same as approve.py's, read-only:
  * the wording is taken out of the note, read with the script's own grammar and the learned rules (approve.classify);
  * ONE reading that passes the script's four checks becomes a candidate learned rule (it stays 'proposed': approve.py is still how a person makes it a rule);
  * several readings are never decided by a program, none is none, and a note that only says an age group is not named is a decision about rates: all of them escalate_to_code.
A flag cluster carries no payout cells, so a candidate is checked without them and is never above medium."""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import core

NAME = "cd1"
INSURER = "godigit"
_NOT_READ = re.compile(r"^CD1 '(?P<wording>.*)' is not a discount text this script knows\b.*$", re.S)
_UNNAMED = re.compile(r"^CD1 '(?P<wording>.*)' does not name the age group\(s\) .*$", re.S)
NO_MODEL = {"used": False, "why": "the rules are the proposer for CD1 (the decision rule of 25 Nov 2026)"}


def matches(cluster):
    return cluster["insurer"] == INSURER and bool(_NOT_READ.match(cluster["example"]) or _UNNAMED.match(cluster["example"]))


def triage(cluster, ctx):
    note = cluster["example"]
    profile = core._profile_of(ctx, cluster)
    evidence = {"category": cluster["category"], "resolver": ctx.resolver_of(cluster["category"])}

    def escalate(reasons, **more):
        return core.escalation(cluster, reasons, NAME, "rules", dict(evidence, **more), NO_MODEL, profile)

    partial = _UNNAMED.match(note)
    if partial:
        return escalate(["cd1_unnamed_age_groups"], wording=partial.group("wording"), why="the wording is read, but it names no limit for some vehicle ages: what those get is a decision about rates")
    wording = _NOT_READ.match(note).group("wording")
    import approve                                            # the approval command's own functions, used read-only (nothing is written)
    import common
    import rules_store
    gd = ctx.gd()
    item = approve.prepare(gd, {"raw": wording, "cells_text": "", "grid_rows": cluster["rows_total"]})
    try:
        rules_by_shape = {r.get("shape"): r for r in rules_store.load(common.RULES)["rules"]}
        rejected = approve.rejected_codes(approve.read_history(common.RULES))
    except (approve.Stop, ValueError, OSError) as e:
        return escalate(["cd1_rules_file_unusable"], why=str(e)[:200])
    res = approve.classify(gd, item, rules_by_shape, rejected, False)
    kind = res["kind"]
    if kind == "grammar":
        return escalate(["cd1_script_reads_it_already"], wording=wording, why=res["why"])
    if kind == "covered":
        return escalate([f"cd1_covered_by_rule:{res['rule']}"], wording=wording)
    if kind in ("rule_fails", "rule_broken"):
        return escalate([f"cd1_rule_problem:{res['rule']}"], wording=wording, why=res["why"])
    if kind == "refused":
        return escalate(["cd1_rules_cannot_read"], wording=wording, why=str(res["why"])[:200])
    if kind == "rejected":
        return escalate(["cd1_every_reading_rejected_earlier"], wording=wording)
    if kind == "ambiguous":
        return escalate(["cd1_several_readings"], wording=wording, readings=[r["code"] for r in res["readings"]], why="two readings pass the checks: a person chooses (approve.py review)")
    reading = res["readings"][0]
    provenance = {"proposed_by": "baseline_cd1 (the rules, no model)", "tool": "tools/wording_proposer/triage.py", "status": "proposed", "code": reading["code"], "grid_rows_seen": cluster["rows_total"]}
    try:
        rule = rules_store.make_rule(gd, item["text"], reading["proposal"], provenance, "cd1-proposed")
    except ValueError as e:
        return escalate(["cd1_reading_failed_the_checks"], wording=wording, why=str(e)[:200])
    entry = {"section": "wording_rules", "data": {"kind": "cd1_reading", "rule": rule},
             "explanation": "Proposed by the CD1 reading rules (no model) and not yet approved. It passes the four checks of the Go Digit script, without payout cells."}
    evidence.update(wording=wording, reading_code=reading["code"], reading=approve.explain(gd, item, reading), payout_cells="not part of a flag cluster")
    return core.propose(ctx, cluster, NAME, "cd1_reading", entry, ["tariff_min", "tariff_max"], "rules", verified=False, agrees=True, evidence=evidence, model=NO_MODEL, identity=reading["code"])
