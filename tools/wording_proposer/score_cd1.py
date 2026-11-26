"""Scores a proposer against the frozen CD1 benchmark.  A proposer is any function text -> a proposal (token spans, see cd1_prove in the Go Digit script) or None: the deterministic baseline, a
fake model in the tests, a real model later.  The scorer never trusts the proposer: every proposal goes through the script's four checks (cd1_prove) and only what passes them counts as READ.

  correct       read, and the eight slots equal the hand-checked ones
  false accept  read but wrong - or a must-refuse text that was read at all.  THE number that has to be 0
  refused       not read: the text stays flagged for a person

Run:   python tools/wording_proposer/score_cd1.py                 the deterministic baseline over everything
       python tools/wording_proposer/score_cd1.py --split test    only the sealed test split"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import baseline_cd1  # noqa: E402
import build_benchmark  # noqa: E402
import common  # noqa: E402


class FakeModel:
    """a scripted proposer for the tests: text -> the proposal it was given (None for any text it does not know)"""

    def __init__(self, table):
        self.table = dict(table)

    def __call__(self, text):
        return self.table.get(text)


class ablated:
    """with-block: the grammar without one cap kind (the same tables the checks use), restored afterwards"""

    def __init__(self, gd, kind):
        self.gd, self.kind = gd, kind

    def __enter__(self):
        self.saved = list(self.gd.CD1_CAPS)
        if self.kind:
            self.gd.CD1_CAPS[:] = [x for x in self.saved if x[0] != self.kind]

    def __exit__(self, *exc):
        self.gd.CD1_CAPS[:] = self.saved


def run_item(gd, propose, text, kind=None):
    """-> (slots as text or None, why not) for one text, with an optional cap kind taken out of the grammar"""
    with ablated(gd, kind):
        prop = propose(text)
        if prop is None:
            return None, "no proposal"
        slots, why = gd.cd1_prove(text, prop)
        return (None if slots is None else common.show(gd, slots)), why


def score(gd, doc, propose, split=None):
    """-> dict of counts per set: T (gold wordings new in November), F (all gold), N (must-refuse), plus the false-accept list"""
    out = {k: dict(n=0, correct=0, wrong=0, refused=0) for k in ("T", "F", "X")}
    out["N"] = dict(n=0, accepted=0, refused=0)
    bad, missed = [], []
    for g in doc["gold"]:
        if split and g["split"] != split:
            continue
        got, why = run_item(gd, propose, g["text"])
        for key in (("F",) + (("T",) if not g["legacy_reads"] else ())) if g["in_scope"] else ("X",):
            s = out[key]
            s["n"] += 1
            if got is None:
                s["refused"] += 1
            elif got == g["gold"]:
                s["correct"] += 1
            else:
                s["wrong"] += 1
        if got is not None and got != g["gold"]:
            bad.append((g["id"], g["text"], got, g["gold"]))
        if got is None:
            missed.append((g["id"], g["text"], why))
    for n in doc["must_refuse"]:
        if split and n["split"] != split:
            continue
        got, why = run_item(gd, propose, n["text"], n["ablate"])
        out["N"]["n"] += 1
        if got is None:
            out["N"]["refused"] += 1
        else:
            out["N"]["accepted"] += 1
            bad.append((n["id"], n["text"], got, "must be refused (" + n["why"] + ")"))
    out["false_accepts"] = len(bad)
    out["bad"], out["missed"] = bad, missed
    return out


def table(out):
    rows = []
    for key, label in (("T", "T new in November, with age groups"), ("F", "F all gold wordings with age groups"), ("X", "X no age group (the grammar's own path)")):
        s = out[key]
        rows.append(f"  {label}: {s['n']:4d} texts   read correctly {s['correct']:4d}   read wrongly {s['wrong']:3d}   refused {s['refused']:4d}   coverage {100.0 * s['correct'] / max(s['n'], 1):5.1f}%")
    s = out["N"]
    rows.append(f"  N: {s['n']:4d} must-refuse   read (false accept) {s['accepted']:3d}   refused {s['refused']:4d}")
    rows.append(f"  false accepts in total: {out['false_accepts']}")
    return "\n".join(rows)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--split", choices=["dev", "test"])
    a = ap.parse_args()
    gd = common.load_godigit()
    doc = build_benchmark.load()
    out = score(gd, doc, baseline_cd1.proposer(gd), a.split)
    print(f"deterministic baseline, split = {a.split or 'all'}  (benchmark sha256 {doc['content_sha256'][:16]}...)")
    print(table(out))
    for item in out["bad"][:10]:
        print("  FALSE ACCEPT:", item)
    for item in out["missed"][:10]:
        print("  refused:", item)
    sys.exit(0 if out["false_accepts"] == 0 else 1)
