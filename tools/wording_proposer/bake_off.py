"""The bake-off of the local models on the frozen CD1 benchmark (phase B of the local-model plan).

    python tools/wording_proposer/bake_off.py run <model id> [--split dev|test] [--sealed] [--limit N] [--threads N]
    python tools/wording_proposer/bake_off.py table                       the saved results side by side (and the baseline's ceiling)

What is scored: only the texts a proposer is ever asked about - the wordings the grammar does NOT already read (the benchmark's `legacy_reads` are left out: the learned layer is only consulted after the
grammar refused a text) and every text that must be refused.  A proposal counts only when the script's four checks (cd1_prove) accept it; a false accept (a wrong reading, or a must-refuse text read
at all) is the number that has to be 0.  The worked examples of the prompt are dev wordings the grammar already reads, so they are never scored as new wordings (three of the must-refuse items are built from an
example's text: they test the checks, not the model).

THE SEALED TEST: `--split test` needs `--sealed`, runs the WHOLE split (no --limit) and is for ONE look per model, after the dev work is done: a marker file `<model>_test.started` is written before the
first text goes to the model and is never removed by this tool, so a run that stopped half way cannot be repeated by accident; a model that has its result is refused.  `table` shows the rules
baseline's numbers on the sealed split only once some model has taken its look.
Results go to tools/wording_proposer/results/<model>_<split>.json (kept in git: they are the evidence) with the model's SHA-256, the server build, the benchmark's and the prompt's hashes; a --limit
smoke run writes <model>_<split>_limit<N>.json instead and never replaces a full result or enters the table."""
import argparse
import hashlib
import json
import os
import statistics
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import baseline_cd1  # noqa: E402
import build_benchmark  # noqa: E402
import common  # noqa: E402
import fetch  # noqa: E402
import llm_proposer  # noqa: E402
import llm_server  # noqa: E402
import score_cd1  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
RESULTS = os.path.join(HERE, "results")


def subset(doc):
    """the benchmark as the proposer meets it: no wording the grammar reads by itself"""
    return dict(doc, gold=[g for g in doc["gold"] if not g["legacy_reads"]])


def result_path(model, split, limit=0):
    """the full result of a split, or - for a --limit smoke run - a file of its own that table() never reads"""
    return os.path.join(RESULTS, f"{model}_{split}.json" if not limit else f"{model}_{split}_limit{limit}.json")


def marker_path(model):
    return os.path.join(RESULTS, f"{model}_test.started")


def take_the_look(model):
    """write the marker of the sealed look BEFORE any test wording reaches the model (an exclusive create: a second run cannot pass it)"""
    os.makedirs(RESULTS, exist_ok=True)
    try:
        with open(marker_path(model), "x", encoding="utf-8") as fh:
            fh.write(f"sealed test of {model} started {time.strftime('%d %b %Y %H:%M')}\n")
    except FileExistsError:
        raise SystemExit(f"STOPPED - a sealed test of {model} was started before ({marker_path(model)}) and has no result: it may have stopped after the model had seen test wordings, so it is "
                         "not repeated by accident. If the server never started (see its log), delete that marker yourself.")


def prompt_hash(examples, system):
    return hashlib.sha256(json.dumps([system, examples], ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def run(model, split, sealed, limit, threads):
    if split == "test":
        if not sealed:
            raise SystemExit("STOPPED - the test split is sealed: it is run once per model, after the dev work, and only with --sealed")
        if limit:
            raise SystemExit("STOPPED - the sealed test split is run whole or not at all: a --limit run would spend the model's one look on a few texts")
        if os.path.exists(result_path(model, "test")):
            raise SystemExit(f"STOPPED - {model} has its sealed test result already ({result_path(model, 'test')}): the test split is not looked at twice")
    gd, doc = common.load_godigit(), build_benchmark.load()
    sub = subset(doc)
    if limit:
        sub = dict(sub, gold=[g for g in sub["gold"] if g["split"] == split][:limit], must_refuse=[n for n in sub["must_refuse"] if n["split"] == split][:limit])
    examples = llm_proposer.load_examples()
    exdoc = json.load(open(llm_proposer.EXAMPLES, encoding="utf-8"))
    if exdoc["benchmark_sha256"] != doc["content_sha256"]:
        raise SystemExit("STOPPED - examples_cd1.json was built from another benchmark: python tools/wording_proposer/build_examples.py")
    t0 = time.time()
    server = llm_server.Server(model, threads=threads, log_dir=os.path.join(HERE, "results"))      # verifies the runtime and the model file: a failure here must not spend the sealed look
    if split == "test":
        take_the_look(model)                                                                       # from here on a repeat is refused, whatever happens to this run
    with server:
        started = round(time.time() - t0, 1)
        proposer = llm_proposer.LlmProposer(server, gd, examples)
        out = score_cd1.score(gd, sub, proposer, split)
    secs = [r["seconds"] for r in proposer.records if "seconds" in r]
    entry = fetch.entries(fetch.load_lock())[model][1]
    result = dict(model=model, model_file=entry["file"], model_sha256=entry["sha256"], server_build=fetch.load_lock()["runtime"]["id"], split=split, limit=limit, benchmark_sha256=doc["content_sha256"],
                  examples_sha256=exdoc["content_sha256"], prompt_sha256=prompt_hash(examples, llm_proposer.SYSTEM), threads=threads, start_seconds=started,
                  summary={k: out[k] for k in ("T", "F", "X", "N", "false_accepts")}, texts=len(proposer.records), asked=len(secs),
                  seconds=dict(total=round(sum(secs), 1), median=round(statistics.median(secs), 2) if secs else None, max=max(secs) if secs else None),
                  false_accept_items=[dict(id=i, text=t, got=g, gold=w) for i, t, g, w in out["bad"]], refused_items=[dict(id=i, text=t, why=w) for i, t, w in out["missed"]],
                  records=proposer.records)
    os.makedirs(RESULTS, exist_ok=True)
    with open(result_path(model, split, limit), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(result, fh, indent=1, ensure_ascii=False)
        fh.write("\n")
    print(f"{model}, split {split}: {len(proposer.records)} texts, {result['seconds']['total']} s asking the model (median {result['seconds']['median']} s)")
    print(score_cd1.table(out))
    for item in out["bad"][:8]:
        print("  FALSE ACCEPT:", item)
    return 0 if out["false_accepts"] == 0 else 1


def referee_counts(gd, doc, result):
    """what the SAME replies give when a proposal counts only where the rules (baseline_cd1) find exactly ONE valid reading and it is the model's own: then the model can add nothing, and the
    numbers say how much of the rules' reading it still reproduces (and that an ambiguous text - two readings both valid under the checks - is never settled by a model's pick)
    -> dict(correct, wrong, refused) over the NEW wordings of the result's split that are in scope (the same set as the T row of the scorer; a wording with no age group is asked but not counted)"""
    items = [g for g in doc["gold"] if not g["legacy_reads"] and g["split"] == result["split"]]
    records = result["records"][:len(items)]                                   # score() asks the new wordings first, then the must-refuse texts (some of which are the same text under an ablated grammar)
    if [r["text"] for r in records] != [g["text"] for g in items]:
        raise SystemExit(f"STOPPED - the records of {result['model']} ({result['split']}) are not in the order of the benchmark's new wordings: re-run the bake-off")
    out = dict(correct=0, wrong=0, refused=0)
    for g, rec in zip(items, records):
        if not g["in_scope"]:
            continue
        text, slots = g["text"], None
        groups, _ = llm_proposer.parse(rec.get("raw", ""))
        if groups:
            t, toks = gd.cd1_tokens(text)
            prop, _ = llm_proposer.to_proposal(gd, groups, llm_proposer.candidates(t, toks, gd))
            got = gd.cd1_prove(text, prop)[0] if prop else None
            base = baseline_cd1.solve(gd, text)
            if got is not None and base["status"] == "read" and common.show(gd, base["slots"]) == common.show(gd, got):
                slots = common.show(gd, got)
        out["refused" if slots is None else "correct" if slots == g["gold"] else "wrong"] += 1
    return out


def table():
    gd, doc = common.load_godigit(), build_benchmark.load()
    sub = subset(doc)
    files = sorted(os.listdir(RESULTS)) if os.path.isdir(RESULTS) else []
    sealed_seen = any(fn.endswith("_test.json") for fn in files)
    rows = []
    for split in ("dev", "test"):
        if split == "test" and not sealed_seen:
            continue                                       # the sealed split is not scored again and again: its numbers are shown only once some model has taken its one look
        base = score_cd1.score(gd, sub, baseline_cd1.proposer(gd), split)
        rows.append((f"baseline (rules), {split}", base["T"], base["N"], base["false_accepts"], "-", None))
        for fn in files:
            if fn.endswith(f"_{split}.json"):               # a --limit smoke run is called <model>_<split>_limit<N>.json and is not read here
                r = json.load(open(os.path.join(RESULTS, fn), encoding="utf-8"))
                rows.append((f"{r['model']}, {split}", r["summary"]["T"], r["summary"]["N"], r["summary"]["false_accepts"], r["seconds"]["median"], referee_counts(gd, doc, r)))
    print(f"{'who, split':34s} {'new wordings read correctly':>30s} {'read wrongly':>13s} {'refused':>8s} {'must-refuse read':>17s} {'false accepts':>14s} {'median s/text':>14s} {'with the rules as referee':>28s}")
    for name, t, n, fa, med, ref in rows:
        rr = "-" if ref is None else f"{ref['correct']} right, {ref['wrong']} wrong"
        print(f"{name:34s} {t['correct']:>20d} of {t['n']:<6d} {t['wrong']:>13d} {t['refused']:>8d} {n['accepted']:>13d} of {n['n']:<3d} {fa:>14d} {str(med):>14s} {rr:>28s}")
    if not sealed_seen:
        print("(the sealed test split is not shown until a model has taken its one look)")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run")
    r.add_argument("model")
    r.add_argument("--split", choices=["dev", "test"], default="dev")
    r.add_argument("--sealed", action="store_true", help="required for the test split")
    r.add_argument("--limit", type=int, default=0, help="only the first N texts of each kind (a smoke test)")
    r.add_argument("--threads", type=int, default=8)
    sub.add_parser("table")
    a = ap.parse_args(argv)
    return table() if a.cmd == "table" else run(a.model, a.split, a.sealed, a.limit, a.threads)


if __name__ == "__main__":
    sys.exit(main())
