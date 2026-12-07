"""triage - the command of the local-model triage (Phase 3 of PLAN_90_AUTOMATION.md, 6 Dec 2026).  It PROPOSES; it never writes an upload, the registry or the learned rules, and nothing a conversion
run reads.  It is fed by the flag-cluster export of grid_core.flags and nothing else.

    python tools/wording_proposer/triage.py run --capture <capture folder> [--capture ...] --out <file>.jsonl [--insurer godigit ...] [--model qwen3-4b-2507]
    python tools/wording_proposer/triage.py run --clusters <flag_clusters.json> --out <file>.jsonl ...
    python tools/wording_proposer/triage.py report <file>.jsonl [--samples N]

`run` writes one record per unresolved cluster (a proposal, tier high or medium, or an escalation, tier escalate_to_code) and, beside it, <file>.stats.json.  Without --model no model is started: the
code-only decisions are the same, and a note that would have needed the model escalates with 'no_model_available'.  Only the pinned local model can be named (127.0.0.1, offline, temperature 0).
`report` reads a proposals file back and prints the counts and a few records in plain words.  Approving a proposal into the registry is NOT part of this command (Phase 4, the person's own page)."""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import cluster_input
import core
import families

MODELS = ("qwen3-4b-2507",)                     # the model the bake-off picked; the pinned file and server are in runtime.lock.json


def server_factory(model_id):
    def start():
        import llm_server                       # only when a model is asked for: it needs the downloaded files
        return llm_server.Server(model_id).start()
    return start


def live_master_loader(profile, kind):
    """--live-master: the make / model groups as the portal's API gives them now, so a group already in the portal is not called missing because the export is old; the exported
    workbook when the API cannot be read (and for RTO groups, which the portal has no API for).  Only the master list is fetched: no note or label leaves this computer."""
    tools = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if tools not in sys.path:
        sys.path.append(tools)
    from approval import config, masters
    import schema_ref
    try:
        names, where = masters.load(kind, live=True)
    except config.ApprovalError as e:
        raise schema_ref.MasterUnavailable(str(e))
    return names, dict(where, names=len(names))


def _profiles(ctx, records):
    return {i: core._profile_of(ctx, {"insurer": i}) for i in {r["insurer"] for r in records}}


def by_insurer(records):
    out = {}
    for r in records:
        s = out.setdefault(r["insurer"], {"clusters": 0, "rows": 0, "patterns": set(), "tier": {}, "family": {}, "asked_the_model": 0, "reasons": {}})
        s["clusters"] += 1
        s["rows"] += r["cluster"]["rows_total"]
        s["patterns"].add(r["cluster"]["pattern"])
        s["tier"][r["tier"]] = s["tier"].get(r["tier"], 0) + 1
        s["family"][r["family"]] = s["family"].get(r["family"], 0) + 1
        s["asked_the_model"] += 1 if r["model"].get("used") else 0
        for reason in r["reasons"]:
            if not reason.startswith("problem: "):
                s["reasons"][reason] = s["reasons"].get(reason, 0) + 1
    for s in out.values():
        s["patterns"] = len(s["patterns"])
        s["reasons"] = dict(sorted(s["reasons"].items(), key=lambda kv: (-kv[1], kv[0])))
    return dict(sorted(out.items()))


def run(doc, out, insurers=None, model_id=None, ctx=None, live_master=False):
    """-> (records, stats).  Writes `out` (JSON lines) and `<out>.stats.json`.  `ctx` replaces every source (the tests pass fakes); without it the real ones are used and the model server is stopped at the end."""
    own = ctx is None
    if own:
        ctx = core.Context(model_factory=server_factory(model_id) if model_id else None, master_loader=live_master_loader if live_master else None)
    try:
        clusters, selection = cluster_input.select(doc, insurers, rules_for=ctx.rules)
        records = [families.triage_cluster(c, ctx) for c in clusters]
        core.write_proposals(out, records, ctx.schema, _profiles(ctx, records))
        stats = {"schema": core.SCHEMA, "selection": selection, "summary": core.summarize(records), "by_insurer": by_insurer(records),
                 "model": {"asked_for": model_id, "calls": ctx.model_calls, "seconds": round(ctx.model_seconds, 1), "error": ctx.model_error}}
        stats_path = os.path.splitext(out)[0] + ".stats.json"
        with open(stats_path, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(json.dumps(stats, ensure_ascii=False, indent=1, sort_keys=True) + "\n")
        return records, stats
    finally:
        if own:
            ctx.close()


def describe(r):
    """one record in plain words"""
    head = f"[{r['tier']}] {r['insurer']} / {r['family']} / {r['action']}  code {r['code']}  ({r['cluster']['rows_total']} row(s))"
    lines = [head, f"    note: {r['cluster']['example'][:220]}", f"    why: {', '.join(r['reasons'])}"]
    if r["entry"]:
        lines.append(f"    entry ({r['entry']['section']}): {json.dumps(r['entry']['data'], ensure_ascii=False)[:260]}")
    if r["model"].get("used"):
        lines.append(f"    model {r['model'].get('id', '?')} answered in {r['model'].get('seconds')} s: {str(r['model'].get('reply', ''))[:160]}")
    return lines


def report(path, samples=0, out=print):
    records = core.read_proposals(path)
    out(f"{len(records)} record(s) in {path}")
    out(f"  tiers: {core.summarize(records)['tier']}")
    for insurer, s in by_insurer(records).items():
        out(f"  {insurer}: {s['clusters']} cluster(s) in {s['patterns']} pattern(s), {s['asked_the_model']} asked the model, tiers {s['tier']}")
        for reason, n in list(s["reasons"].items())[:6]:
            out(f"      {n:>3}  {reason}")
    shown = 0
    for r in records:
        if shown >= samples:
            break
        for line in describe(r):
            out(line)
        shown += 1
    return 0


def build_parser():
    ap = argparse.ArgumentParser(prog="python tools/wording_proposer/triage.py", description="Propose data decisions for the unresolved flag clusters (local only; proposals only).")
    sub = ap.add_subparsers(dest="command", required=True)
    r = sub.add_parser("run", help="triage the unresolved clusters of capture folders or of a cluster export")
    src = r.add_mutually_exclusive_group(required=True)
    src.add_argument("--capture", action="append", help="a capture folder holding cases.jsonl (repeat for several)")
    src.add_argument("--clusters", help="a flag_clusters.v1 JSON file")
    r.add_argument("--out", required=True, help="the proposals file (.jsonl), never under output\\, registry\\, master\\, rules\\ or webapp\\data")
    r.add_argument("--insurer", action="append", help="only this insurer (repeat for several)")
    r.add_argument("--model", choices=MODELS, help="start this local model for the notes that need one (default: no model)")
    r.add_argument("--live-master", action="store_true", help="check names against the portal's make / model API (the exported workbook when it cannot be read)")
    p = sub.add_parser("report", help="the counts and a few records of a proposals file")
    p.add_argument("file")
    p.add_argument("--samples", type=int, default=3)
    return ap


def main(argv=None, out=print):
    a = build_parser().parse_args(argv)
    try:
        if a.command == "report":
            return report(a.file, a.samples, out)
        doc = cluster_input.read_doc(a.clusters) if a.clusters else cluster_input.from_captures(a.capture)
        records, stats = run(doc, a.out, a.insurer, a.model, live_master=a.live_master)
    except (cluster_input.InputError, core.ProposalError) as e:
        out(f"STOPPED - {e}")
        return 2
    sel = stats["selection"]
    already = sum(1 for s in sel["skipped"] if s["reason"].startswith("already_decided"))
    out(f"{sel['unresolved_in_export']} unresolved cluster(s), {sel['settled_in_export']} settled (not sent), {already} already decided by an approved entry (not asked again) -> {sel['sent']} triaged; written to {a.out}")
    out(f"  tiers: {stats['summary']['tier']}; model calls: {stats['model']['calls']} ({stats['model']['seconds']} s)"
        + (f"; model problem: {stats['model']['error']}" if stats["model"]["error"] else ""))
    for insurer, s in stats["by_insurer"].items():
        out(f"  {insurer}: {s['clusters']} cluster(s) in {s['patterns']} pattern(s), {s['asked_the_model']} asked the model, {s['tier']}")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
