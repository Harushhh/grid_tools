"""Writes examples_cd1.json: the fixed worked examples of the model's prompt (phase B of the local-model plan).

The examples are DEV wordings that the grammar already reads - so they are never what the proposer is scored on (the proposer is only asked about texts the grammar refuses) - picked by a rule: the
shortest wording of each wanted arrangement of phrase kinds.  Each is written the way the model must answer (pieces of the text, grouped), derived from the baseline's proposal, which the four checks
accept: an example can never teach a reading the checks would refuse.  Never a wording of the sealed test split.  `--check` says whether the file on disk is what a rebuild gives.

    python tools/wording_proposer/build_examples.py [--check]"""
import argparse
import hashlib
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import baseline_cd1  # noqa: E402
import build_benchmark  # noqa: E402
import common  # noqa: E402
import llm_proposer  # noqa: E402

WANTED = [  # the arrangements of phrase kinds the examples must show (kinds as the benchmark names them)
    ("band", "plus", "range"),                    # two groups, a cap written 0-60%
    ("plus", "range", "single"),
    ("exact0", "plus", "single"),                 # 'Age 0 ...; 1+ ...'
    ("exact", "new", "plus", "single"),
    ("exact", "new", "plus", "range", "single"),  # three groups
    ("exact", "new", "range", "single"),          # four groups
]


def build():
    doc, gd = build_benchmark.load(), common.load_godigit()
    pool = [g for g in doc["gold"] if g["split"] == "dev" and g["legacy_reads"] and g["in_scope"]]
    out = []
    for kinds in WANTED:
        same = sorted((g for g in pool if tuple(sorted(g["kinds"])) == tuple(sorted(kinds))), key=lambda g: (len(g["text"]), g["id"]))
        if not same:
            raise SystemExit(f"STOPPED - no dev wording of the kinds {kinds}: the benchmark changed")
        g = same[0]
        r = baseline_cd1.solve(gd, g["text"])
        if r["status"] != "read":
            raise SystemExit(f"STOPPED - the baseline does not read the example {g['id']} ({r['status']}: {r['why']})")
        t, toks = gd.cd1_tokens(g["text"])
        out.append({"id": g["id"], "text": t, "groups": llm_proposer.spans_to_groups(t, toks, r["proposal"])})
    body = {"format": "examples_cd1.v1", "benchmark_sha256": doc["content_sha256"], "examples": out}
    body["content_sha256"] = hashlib.sha256(json.dumps(out, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
    return body


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = json.dumps(build(), indent=1, ensure_ascii=False) + "\n"
    if a.check:
        same = os.path.exists(llm_proposer.EXAMPLES) and open(llm_proposer.EXAMPLES, encoding="utf-8").read() == text
        print("examples_cd1.json is what a rebuild gives" if same else "examples_cd1.json is STALE or missing")
        return 0 if same else 1
    with open(llm_proposer.EXAMPLES, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    print("written", llm_proposer.EXAMPLES)
    return 0


if __name__ == "__main__":
    sys.exit(main())
