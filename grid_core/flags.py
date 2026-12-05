"""grid_core.flags - the flag-cluster export (PLAN_90_AUTOMATION.md, sections 2 and 6): the flagged notes of a run or of many runs, deduplicated into decision points,
with the settled B* notes kept apart from the unresolved flags. It is the Phase 0 audit script turned into a tested module (the audit's clustering is reproduced to the row).

    cluster   = one decision point: the insurer + the note with every number folded (digits become #, lower case, spaces collapsed).
    pattern   = the family of a cluster: only what varies between months and places is collapsed (a parenthesised list, a quoted wording, an id, the negative-list place).
    category  = what blocks the note, from the approved blocker patterns of the registry (the first match by order wins), 'unsorted' when none matches; bucket B = the answer is data
                (a name, a decision, a reading the code already supports), bucket C = the converter must change, ? = unsorted.
    settled   = an approved entry has decided it and the note stays on the rows only because no upload column can hold it: its category is no_column (the decision-only
                B* notes), or an approved ruling covers the whole family of a bucket B note. A settled cluster counts as auto-resolved; the approval page lists unresolved ones only.
                A judgement of the agent never settles anything: only an approved entry does.

A row total is exact when the items carry row ids; a bare count is only an upper bound (a row can carry several notes), and the cluster says so (`rows_exact`).
Nothing here reads a grid or writes next to an upload: the export is a JSON file you name, never inside output\\.
"""
import collections
import json
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCHEMA = "flag_clusters.v1"
BUCKET = {"missing_group": "B", "no_column": "B", "not_in_document": "B", "confirm": "B", "needs_rule": "B", "code_fix": "C", "unsorted": "?"}
DECISION_ONLY = ("no_column",)
INSURERS = ("liberty", "magma", "rsa", "united", "shriram", "godigit", "sbi", "icici", "indusind")


def fold(note):
    """the cluster key: the note with every number folded, spaces collapsed, lower case"""
    t = re.sub(r"\d+(?:[.,]\d+)*", "#", str(note).lower())
    return re.sub(r"\s+", " ", t).strip()


def pattern_of(key):
    """the pattern (family) of a folded cluster: only the slots that vary between months and places are collapsed - never a word that changes the meaning.
    1. a parenthesised list -> (...)   2. a quoted wording -> '...'   3. an id made of folded numbers and underscores -> <id>
    4. the place and the segments of the converter's own negative-list note -> <place>, <segments>"""
    t = re.sub(r"\((?!s\))[^)]*\)", "(...)", key)                 # the literal (s) of "rto(s)" is a word, not a list
    t = re.sub(r"(?<!\w)'[^']*'(?!\w)", "'...'", t)               # a quote, not the apostrophe inside "it's"
    t = re.sub(r"\S*#\S*_\S*", "<id>", t)
    t = re.sub(r"(negative rto list: # rto\(s\) of ).+?( are still negative for ).+?( \(\.\.\.\))", r"\1<place>\2<segments>\3", t)
    return t


def insurer_of(script):
    base = os.path.basename(str(script)).lower()
    for slug in INSURERS:
        if slug in base:
            return slug
    raise ValueError(f"cannot tell the insurer of {script!r}")


class Sorter:
    """category / ruling / resolver of a note, from the approved entries of a grid_core.rules.Rules (None = nothing is known: every note is 'unsorted').
    The rules of the old triage tool: a blocker pattern applies to its insurer and to '*', the first match by order wins; a ruling applies to its own insurer."""

    def __init__(self, rules=None):
        self.blockers = rules.blocker_rules() if rules is not None else []
        self.rulings = rules.rulings() if rules is not None else []
        self.categories = rules.categories if rules is not None else {}

    def sort(self, insurer, note):
        category, entry = "unsorted", ""
        for _, rid, cat, rx, ns in self.blockers:
            if ns in ("*", insurer) and rx.search(note):
                category, entry = cat, rid
                break
        resolver = (self.categories.get(category) or {}).get("resolver", "")
        ruled, texts = [], []
        for rid, rx, ruling, who, date, ns in self.rulings:
            if ns == insurer and rx.search(note):
                ruled.append(rid)
                texts.append(f"{date}: {ruling}")
                resolver = who
        return dict(category=category, entry=entry, rulings=ruled, ruling="; ".join(texts), resolver=resolver)


def cluster(items, sorter=None):
    """items: dicts with insurer, note, case and rows (a set of row ids, or a count). Returns the clusters, the biggest first (rows, then insurer, then key)."""
    sorter = sorter or Sorter()
    groups = collections.OrderedDict()
    for it in items:
        key = fold(it["note"])
        g = groups.setdefault((it["insurer"], key), dict(raw=set(), cases={}, cats=collections.Counter(), entries=collections.defaultdict(set), ruled=set(),
                                                          rulings=set(), resolvers=set(), exact=True))
        s = sorter.sort(it["insurer"], it["note"])
        g["raw"].add(it["note"])
        rows = it.get("rows", 0)
        per = g["cases"].setdefault(it.get("case", ""), dict(ids=set(), count=0))
        if isinstance(rows, (set, frozenset, list, tuple)):
            per["ids"] |= set(rows)
        else:
            per["count"] = max(per["count"], int(rows or 0))
            g["exact"] = False
        g["cats"][s["category"]] += 1
        if s["entry"]:
            g["entries"][s["category"]].add(s["entry"])
        g["ruled"] |= set(s["rulings"])
        if s["ruling"]:
            g["rulings"].add(s["ruling"])
        if s["resolver"]:
            g["resolvers"].add(s["resolver"])
    out = []
    for (insurer, key), g in groups.items():
        category = min(g["cats"].items(), key=lambda kv: (-kv[1], kv[0]))[0]          # the most frequent category of the family; a tie goes to the name that sorts first
        bucket = BUCKET.get(category, "?")
        decision_only = category in DECISION_ONLY
        by = sorted(g["entries"].get(category, ())) if decision_only else []
        if not by and bucket == "B" and g["ruled"]:
            by = sorted(g["ruled"])                                   # one approved ruling covers the whole family
        out.append(dict(insurer=insurer, cluster=key, pattern=pattern_of(key), example=sorted(g["raw"])[0], n_raw=len(g["raw"]), cases=sorted(c for c in g["cases"] if c),
                        rows_total=sum(max(len(p["ids"]), p["count"]) for p in g["cases"].values()), rows_exact=g["exact"], category=category, bucket=bucket,
                        mixed=len(g["cats"]) > 1, decision_only=decision_only, settled=bool(by) and bucket == "B", settled_by=by if bucket == "B" else [],
                        ruling="; ".join(sorted(g["rulings"])), resolver="; ".join(sorted(g["resolvers"]))))
    out.sort(key=lambda c: (-c["rows_total"], c["insurer"], c["cluster"]))
    return out


def export(items, sorter=None):
    """{schema, totals, settled, unresolved}: the settled B* clusters apart from the unresolved flags (those, and only those, go to the approval page)."""
    clusters = cluster(items, sorter)
    settled = [c for c in clusters if c["settled"]]
    unresolved = [c for c in clusters if not c["settled"]]
    by_bucket = collections.Counter(c["bucket"] for c in unresolved)
    totals = dict(clusters=len(clusters), settled=len(settled), unresolved=len(unresolved), raw_notes=sum(c["n_raw"] for c in clusters),
                  rows_settled=sum(c["rows_total"] for c in settled), rows_unresolved=sum(c["rows_total"] for c in unresolved),
                  unresolved_by_bucket={b: by_bucket[b] for b in sorted(by_bucket)})
    return dict(schema=SCHEMA, totals=totals, settled=settled, unresolved=unresolved)


def from_last_notes(notes, insurer, case="run"):
    """The items of one run: its LAST_NOTES, [(note, rows flagged)] (or dicts with note and rows_flagged). Counts only, so the rows are an upper bound."""
    items = []
    for n in notes:
        text, count = (n["note"], n["rows_flagged"]) if isinstance(n, dict) else n
        items.append(dict(insurer=insurer, note=text, case=case, rows=int(count)))
    return items


def from_capture(directory):
    """The items of one capture folder of tools\\edge_cases\\capture.py (its cases.jsonl): the note, the case, and the upload rows it touched (exact)."""
    items = []
    with open(os.path.join(directory, "cases.jsonl"), encoding="utf-8") as fh:
        for line in fh:
            if line.strip():
                c = json.loads(line)
                items.append(dict(insurer=insurer_of(c["script"]), note=c.get("note_full") or c["note"], case=(c.get("source") or {}).get("case") or os.path.basename(directory),
                                  rows=set(c.get("upload_rows") or []) or int(c.get("rows_flagged") or 0)))
    return items


def dumps(doc):
    return json.dumps(doc, ensure_ascii=False, indent=1, sort_keys=True) + "\n"


def write(path, doc):
    """Write the export to a file you name; never into output\\ (that folder holds the uploads)."""
    full = os.path.abspath(path)
    out = os.path.join(ROOT, "output")
    if os.path.normcase(full) == os.path.normcase(out) or os.path.normcase(full).startswith(os.path.normcase(out) + os.sep):
        raise ValueError("refusing to write inside output\\: that folder holds the uploads")
    os.makedirs(os.path.dirname(full) or ".", exist_ok=True)
    with open(full, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(dumps(doc))


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(prog="python -m grid_core.flags", description="Cluster the flagged notes of capture folders (tools\\edge_cases\\capture.py) into decision points, settled B* apart from unresolved.")
    ap.add_argument("--capture", action="append", required=True, help="a capture folder holding cases.jsonl (repeat the option for several)")
    ap.add_argument("--out", required=True, help="the JSON file to write (never inside output\\)")
    a = ap.parse_args(argv)
    from grid_core import rules
    items = []
    for d in a.capture:
        items += from_capture(d)
    doc = export(items, Sorter(rules.Rules.load()))
    write(a.out, doc)
    t = doc["totals"]
    print(f"{t['raw_notes']} wordings -> {t['clusters']} decision points: {t['settled']} settled (B*), {t['unresolved']} unresolved {t['unresolved_by_bucket']}; written to {a.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
