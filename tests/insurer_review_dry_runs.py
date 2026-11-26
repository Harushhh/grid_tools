"""Slow check of the insurer review tools on EVERY insurer's real pair (the generated CSV of its regression case against the user's own export of the same grid): the diff must run, and the counts the
converters' own --ref comparison gives (diff_against_reference) must be reproduced exactly by the ported count.  Needs regression/out (run check_regressions.py first).  About 5 minutes.
Run:  .venv\\Scripts\\python.exe tests\\insurer_review_dry_runs.py"""
import json
import os
import sys
import time

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "tools", "insurer_review"))
import helpers  # noqa: E402
import profile_schema as ps  # noqa: E402
import review_lib as rl  # noqa: E402

mod = helpers.load_script("godigit_agency_to_config.py")
results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


for key in ps.INSURERS:
    prof = json.load(open(os.path.join(ps.PROFILES, key + ".json"), encoding="utf-8"))
    d = prof["dry_run"]
    out, ref = os.path.join(ROOT, "regression", "out", d["case"] + ".csv"), os.path.join(ROOT, d["verified"])
    if not (os.path.exists(out) and os.path.exists(ref)):
        print(f"note: {key}: regression/out/{d['case']}.csv is missing - skipped")
        continue
    t = time.time()
    G, V = rl.read_csv(out), rl.read_csv(ref)
    rep = rl.diff(G, V, mod)
    took = time.time() - t
    num = G.copy()
    for col in mod.NUMERIC_COLUMNS:
        num[col] = pd.to_numeric(num[col], errors="coerce").fillna(0.0)
    theirs = tuple(mod.diff_against_reference(num, ref, log=lambda *a, **k: None))
    n2 = mod.to_csv_frame(num)
    n2["_k"], V["_k"] = mod.key_of(n2), mod.key_of(V)
    mine = rl.legacy_counts(n2, V, mod)
    s = rep["summary"]
    check(f"{key} ({d['case']}, {s['generated_rows']:,} / {s['verified_rows']:,} rows, {took:.0f}s): the converters' own comparison says {theirs}, the ported count says {(mine['new'], mine['removed'], mine['changed'])}",
          (mine["new"], mine["removed"], mine["changed"]) == theirs, (mine, theirs))
    check(f"{key}: {s['clusters']} clusters, every difference record belongs to one, nothing is lost ({sum(c['count'] for c in rep['clusters']):,} records)",
          sum(c["count"] for c in rep["clusters"]) == len(rep["rows"]) and all(c["id"] == rl.cluster_id(c["signature"]) for c in rep["clusters"]))

passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
