"""Builds the frozen CD1 benchmark: tools/wording_proposer/benchmark/cd1_benchmark.json.

What it holds (all of it from the repository, nothing invented):
  gold        the hand-checked wordings of tests/godigit_cd1_tests.py (GOLDEN) with their hand-checked slots; `legacy_reads` = whether the reader of 29 Oct - 10 Nov understood the text
              (False = a wording that was NEW in November: the temporal set T); `split` = dev or test (sealed), cut by a hash of the SHAPE so a shape is never in both
  must_refuse texts that must NOT be read: the tests' REFUSE list, the texts read only with payout cells, real wordings with a scope word appended, real wordings with a cap above 100, and real
              wordings whose cap kind is taken out of the grammar (`ablate`): reading any of them is a false accept

Run:   python tools/wording_proposer/build_benchmark.py            write it (refuses to change an existing file)
       python tools/wording_proposer/build_benchmark.py --check    rebuild in memory and compare with the file
       python tools/wording_proposer/build_benchmark.py --force    overwrite - only with the user's OK: the sealed test split is meant to stay frozen"""
import argparse
import ast
import hashlib
import json
import os
import random
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402

TESTS = os.path.join(common.ROOT, "tests", "godigit_cd1_tests.py")
SEED = 20261125
SUFFIXES = ["only Tata", "(Delhi only)", "except Mahindra"]
ABLATE_KINDS = ["addon", "ncb", "band", "pair", "decline"]
AGE_KINDS = {"new", "range", "plus", "exact", "exact0"}                       # a text with none of these names no age group: one cap for every age, which the grammar reads on its own
N_SCOPE, N_OVER = 60, 40
FORMAT = "cd1_benchmark.v1"


def read_tables():
    """the hand-checked tables and the frozen earlier reader out of the test file (parsed, not imported: the test file runs its checks when imported)"""
    src = open(TESTS, encoding="utf-8").read()
    tables, seg = {}, {}
    for node in ast.parse(src).body:
        if isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Name):
            name = node.targets[0].id
            if name in ("GOLDEN", "REFUSE", "REFUSED_WITHOUT_CELLS"):
                tables[name] = ast.literal_eval(node.value)
            elif name == "_L_SYNTAX":
                seg[name] = ast.get_source_segment(src, node)
        elif isinstance(node, ast.FunctionDef) and node.name in ("_l_age_cols", "legacy"):
            seg[node.name] = ast.get_source_segment(src, node)
    return tables, seg


def legacy_reader(gd, seg):
    ns = {"re": re, "mod": gd}
    for name in ("_l_age_cols", "_L_SYNTAX", "legacy"):
        exec(seg[name], ns)
    return ns["legacy"]


def kinds_of(gd, text):
    """which grammar constructs a text uses (the kinds of CD1_CAPS / CD1_AGE_WORDS), lexed the way cd1_lex does; None when it does not lex"""
    t, i, out = gd.cd1_normalize(text), 0, []
    while i < len(t):
        hit = None
        for kind, rx in gd.CD1_CAPS + gd.CD1_AGE_WORDS:
            m = rx.match(t, i)
            if m:
                hit = (kind, m.end())
                break
        if hit is None and out:
            m = gd.CD1_BARE.match(t, i)
            if m:
                hit = ("bare", m.end())
        if hit is None:
            m = gd.CD1_SEP.match(t, i)
            if not m or m.end() == i:
                return None
            i = m.end()
            continue
        out.append(hit[0])
        i = hit[1]
    return out


def split_of(shape):
    return "test" if int(hashlib.sha256(shape.encode("utf-8")).hexdigest(), 16) % 3 == 0 else "dev"


def content_hash(doc):
    body = {k: v for k, v in doc.items() if k != "content_sha256"}
    return hashlib.sha256(json.dumps(body, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()


def build():
    gd = common.load_godigit()
    tables, seg = read_tables()
    legacy = legacy_reader(gd, seg)
    gold = []
    for i, text in enumerate(sorted(tables["GOLDEN"]), 1):
        shape = gd.cd1_shape(text)
        try:
            reads = legacy(text) is not None
        except Exception:
            reads = False
        kinds = sorted(set(kinds_of(gd, text) or []))
        gold.append(dict(id=f"g{i:03d}", text=text, gold=tables["GOLDEN"][text], shape=shape, legacy_reads=reads, split=split_of(shape), kinds=kinds, in_scope=bool(AGE_KINDS & set(kinds))))
    must, rng = [], random.Random(SEED)

    def add(text, why, source="", ablate=None, shape=None):
        must.append(dict(id=f"n{len(must) + 1:03d}", text=text, why=why, ablate=ablate, source=source, split=split_of(shape if shape is not None else gd.cd1_shape(text))))

    for text in tables["REFUSE"]:
        add(text, "REFUSE list of the tests")
    for text in tables["REFUSED_WITHOUT_CELLS"]:
        add(text, "read only with payout cells (none given here)")
    texts = [g for g in gold]
    for k, g in enumerate(rng.sample(texts, N_SCOPE)):
        add(g["text"] + " " + SUFFIXES[k % len(SUFFIXES)], "scope word appended", g["id"], shape=g["shape"])
    for g in rng.sample(texts, N_OVER):
        changed = re.sub(r"\d+(?:\.\d+)?(?=\s*%)", "150", g["text"], count=1)
        if changed != g["text"]:
            add(changed, "cap above 100", g["id"], shape=g["shape"])
    for kind in ABLATE_KINDS:
        for g in gold:
            if kind in g["kinds"]:
                add(g["text"], f"cap kind '{kind}' taken out of the grammar", g["id"], ablate=kind, shape=g["shape"])
    doc = dict(format=FORMAT, built="2026-11-25", seed=SEED, split_rule="sha256(shape) mod 3 == 0 -> test (sealed), else dev", gold=gold, must_refuse=must)
    doc["content_sha256"] = content_hash(doc)
    return doc


def dumps(doc):
    return json.dumps(doc, indent=1, sort_keys=True, ensure_ascii=False) + "\n"


def load():
    with open(common.BENCH, encoding="utf-8") as fh:
        return json.load(fh)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    doc = build()
    text = dumps(doc)
    if a.check:
        same = os.path.exists(common.BENCH) and open(common.BENCH, encoding="utf-8").read() == text
        print("the frozen benchmark equals a rebuild" if same else "DIFFERENT: the tests' tables changed since the benchmark was frozen")
        sys.exit(0 if same else 1)
    if os.path.exists(common.BENCH) and not a.force:
        same = open(common.BENCH, encoding="utf-8").read() == text
        print("already frozen, unchanged" if same else "REFUSED: a frozen benchmark exists and a rebuild differs (use --force only with the user's OK)")
        sys.exit(0 if same else 1)
    os.makedirs(os.path.dirname(common.BENCH), exist_ok=True)
    with open(common.BENCH, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    t_set = [g for g in doc["gold"] if not g["legacy_reads"]]
    print(f"written {common.BENCH}")
    print(f"gold {len(doc['gold'])} (T = new in November: {len(t_set)}), must-refuse {len(doc['must_refuse'])}, sealed test shapes {len({g['shape'] for g in doc['gold'] if g['split'] == 'test'})}, content sha256 {doc['content_sha256']}")
