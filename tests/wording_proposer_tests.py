"""Checks of the learned-readings layer of godigit_agency_to_config.py (cd1_prove and the functions under it, the rules file, the hook in cd1_slots) and of the offline tools in
tools/wording_proposer (the frozen benchmark, the deterministic baseline, the scorer, the rules store).  No model is involved anywhere: the proposers here are the deterministic baseline and scripted fakes.

  * the checks: every span must be ONE phrase of the grammar (run in context, so its look-aheads see what follows), nothing outside the phrases but separators and fillers, the groups follow the text,
    and the grammar reads the clean text to the very slots the phrases give;
  * the sabotage suite: thousands of deliberately wrong proposals made from the correct ones - every one must be rejected (or turn out to be the same reading); then each check is switched off in turn
    and the suite must start finding false accepts, so no check is decoration;
  * the frozen benchmark, the baseline on it, numbers copied and never invented, the rules file, the hook end to end through build(), and no network code in the tools.
Run:  .venv\\Scripts\\python.exe tests\\wording_proposer_tests.py"""
import datetime as dt
import json
import os
import random
import re
import sys
import tempfile
from collections import Counter

os.environ["GRID_RTO_NAMES"] = "cluster"
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "tools", "wording_proposer"))
import helpers  # noqa: E402
import baseline_cd1  # noqa: E402
import build_benchmark  # noqa: E402
import common  # noqa: E402
import rules_store  # noqa: E402
import score_cd1  # noqa: E402

mod = helpers.load_script("godigit_agency_to_config.py")
F, T = dt.date(2026, 11, 1), dt.date(2030, 3, 31)
quiet = lambda *a, **k: None
results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


show = lambda slots: " ".join(mod.cd1_show(s) for s in slots)
NUM = re.compile(r"\d+(?:\.\d+)?")
W = "New/1yr: D | 2-5yr: 80% | 6yr+: 90%"

# ================================================================ 1. tokens, shapes, phrases read in context
t, toks = mod.cd1_tokens(W)
check("a text is cut into 21 tokens: numbers, words and single characters", len(toks) == 21 and [t[a:b] for a, b in toks][:7] == ["New", "/", "1", "yr", ":", "D", "|"], [t[a:b] for a, b in toks][:8])
check("the shape blanks every number and nothing else: two texts that differ only in their numbers have one shape",
      mod.cd1_shape(W) == "new/#yr: d | #-#yr: #% | #yr+: #%" == mod.cd1_shape("New/1yr: D | 2-5yr: 85% | 6yr+: 70.5%") and mod.cd1_shape(W) != mod.cd1_shape("New/1yr: D | 2-5yr: 80%"))
t2, k2 = mod.cd1_tokens("age 0-1 - 70%; age 2+ 0-60%")
off = lambda a, b: (k2[a][0], k2[b - 1][1])
check("'age 0-1' is an age phrase, but '1 - 70' in front of a '%' is NOT one (the grammar's look-ahead sees the %): a phrase is judged in its context, never as a bare substring",
      mod.cd1_age_phrase(t2, *off(0, 4)) == (0, 1) and mod.cd1_age_phrase(t2, *off(3, 6)) is None and mod.cd1_cap_phrase(t2, *off(5, 7))[0] == ("cap", [70.0]))
check("a bare number is a cap only straight after 'age group:' (bare_ok)", mod.cd1_cap_phrase("2-5yr: 60", 7, 9, True)[0] == ("cap", [60.0]) and mod.cd1_cap_phrase("2-5yr: 60", 7, 9, False)[0] is None)
check("a cap above 100 and a backwards band are no cap phrases", mod.cd1_cap_phrase("150%", 0, 4)[0] is None and mod.cd1_cap_phrase("70-60%", 0, 6)[0] is None)

# ================================================================ 2. check 1: the shape of a proposal; garbage never raises
good = {"schema": "cd1.v1", "groups": [{"ages": [[0, 1], [2, 4]], "cap": [5, 6]}, {"ages": [[7, 11]], "cap": [12, 14]}, {"ages": [[15, 18]], "cap": [19, 21]}]}
slots, clean = mod.cd1_prove(W, good)
check("the hand-made proposal for the example is read: the clean text is copied from the phrases and the slots are the hand-checked ones",
      slots is not None and show(slots) == "D D 80 80 80 80 90 90" and clean == "New, 1yr: D | 2-5yr: 80% | 6yr+: 90%", (slots, clean))
bad_shapes = [None, [], "x", {}, {"schema": "cd1.v1"}, {"schema": "cd1.v2", "groups": good["groups"]}, {"schema": "cd1.v1", "groups": []}, {"schema": "cd1.v1", "groups": good["groups"], "extra": 1},
              {"schema": "cd1.v1", "groups": [{"ages": [[0, 1]]}]}, {"schema": "cd1.v1", "groups": [{"ages": [], "cap": [5, 6]}]}, {"schema": "cd1.v1", "groups": [{"ages": [[0, 1]], "cap": [5, 99]}]},
              {"schema": "cd1.v1", "groups": [{"ages": [[0, 1]], "cap": [6, 5]}]}, {"schema": "cd1.v1", "groups": [{"ages": [[-1, 1]], "cap": [5, 6]}]}, {"schema": "cd1.v1", "groups": [{"ages": [[0.0, 1]], "cap": [5, 6]}]},
              {"schema": "cd1.v1", "groups": [{"ages": [[True, 2]], "cap": [5, 6]}]}, {"schema": "cd1.v1", "groups": [{"ages": [[0, 1]], "cap": [5, 6], "x": 1}]}, {"schema": "cd1.v1", "groups": [None]},
              {"schema": "cd1.v1", "groups": "abc"}, {"schema": "cd1.v1", "groups": [{"ages": "ab", "cap": [5, 6]}]}]
check("check 1: nineteen malformed proposals are all refused with a reason (no exception)", all(mod.cd1_prove(W, p)[0] is None and isinstance(mod.cd1_prove(W, p)[1], str) for p in bad_shapes),
      [p for p in bad_shapes if mod.cd1_prove(W, p)[0] is not None][:2])
rng = random.Random(7)
junk = lambda d=0: rng.choice([None, True, 3, -2, 2.5, "x", [], {}, [rng.randint(-3, 30), rng.randint(-3, 30)]]) if d > 2 else rng.choice(
    [None, rng.randint(-5, 40), "s", [junk(d + 1) for _ in range(rng.randint(0, 3))], {"ages": [junk(d + 1)], "cap": junk(d + 1)}, {"schema": "cd1.v1", "groups": [junk(d + 1)]}])
crashed = []
for _ in range(400):
    p = {"schema": "cd1.v1", "groups": [junk() for _ in range(rng.randint(0, 3))]}
    try:
        mod.cd1_prove(W, p)
    except Exception as e:
        crashed.append((p, repr(e)))
check("check 1: 400 random garbage proposals never raise", not crashed, crashed[:1])

# ================================================================ 3. the frozen benchmark
doc = build_benchmark.load()
tables, _ = build_benchmark.read_tables()
gold_ok = all(tables["GOLDEN"].get(g["text"]) == g["gold"] for g in doc["gold"])
check("benchmark: its own hash matches its content, so nobody edited it by hand", build_benchmark.content_hash(doc) == doc["content_sha256"])
check("benchmark: 175 hand-checked wordings, every one with the table's own slots; 70 of them were not read by the earlier reader (T); 262 must-refuse texts",
      len(doc["gold"]) == 175 and gold_ok and sum(1 for g in doc["gold"] if not g["legacy_reads"]) == 70 and len(doc["must_refuse"]) == 262, (len(doc["gold"]), len(doc["must_refuse"])))
dev = {g["shape"] for g in doc["gold"] if g["split"] == "dev"}
tst = {g["shape"] for g in doc["gold"] if g["split"] == "test"}
check("benchmark: the split is by SHAPE - no shape is in both dev and the sealed test, and the sealed test is about a third of the shapes", dev and tst and not (dev & tst) and 0.2 < len(tst) / (len(dev) + len(tst)) < 0.45, (len(dev), len(tst)))
check("benchmark: the must-refuse set has all its kinds (the tests' list, texts needing payout cells, scope words, caps above 100, cap kinds taken out of the grammar)",
      {n["why"].split(" (")[0].split(" '")[0] for n in doc["must_refuse"]} >= {"REFUSE list of the tests", "read only with payout cells", "scope word appended", "cap above 100", "cap kind"}, Counter(n["why"][:20] for n in doc["must_refuse"]))
check("benchmark: a rebuild from the tests' own tables is identical to the frozen file (so the file was not tuned afterwards)", build_benchmark.dumps(build_benchmark.build()) == open(common.BENCH, encoding="utf-8").read())

# ================================================================ 4. the deterministic baseline on it: the ceiling the checks allow
out = score_cd1.score(mod, doc, baseline_cd1.proposer(mod))
print(score_cd1.table(out))
check("baseline: NO false accept over everything - not one wrong reading and not one must-refuse text read", out["false_accepts"] == 0, out["bad"][:2])
check("baseline: it reads at least 95% of the wordings new in November that have age groups, and never wrongly", out["T"]["n"] == 67 and out["T"]["wrong"] == 0 and out["T"]["correct"] / out["T"]["n"] >= 0.95, out["T"])
check("baseline: all 262 must-refuse texts are refused", out["N"]["n"] == 262 and out["N"]["accepted"] == 0 and out["N"]["refused"] == 262, out["N"])
sealed = score_cd1.score(mod, doc, baseline_cd1.proposer(mod), "test")
check("baseline: the sealed test split alone - also no false accept", sealed["false_accepts"] == 0 and sealed["T"]["n"] > 0 and sealed["N"]["n"] > 0, (sealed["T"], sealed["N"]))
check("baseline: the three single-cap texts (no age group) are not its job: the grammar reads them on its own", out["X"]["n"] == 3 and all(mod.cd1_read(g["text"]) is not None for g in doc["gold"] if not g["in_scope"]))
two = baseline_cd1.solve(mod, "age 0-1 - 70%; age 2+ 0-60%")
check("baseline: a text with two different valid readings is AMBIGUOUS and refused, never guessed", two["status"] == "ambiguous" and two["proposal"] is None, two)
a, b = baseline_cd1.solve(mod, W), baseline_cd1.solve(mod, W)
check("baseline: the same text gives the same proposal every time (deterministic)", a["status"] == "read" and json.dumps(a["proposal"], sort_keys=True) == json.dumps(b["proposal"], sort_keys=True))

# ================================================================ 5. numbers are copied, never invented or dropped
accepted = []                                     # (gold item, proposal) of every gold wording the baseline reads correctly
for g in doc["gold"]:
    r = baseline_cd1.solve(mod, g["text"])
    if r["status"] == "read" and show(r["slots"]) == g["gold"]:
        accepted.append((g, r["proposal"]))
bad_num = []
for g, p in accepted:
    err, groups = mod.cd1_check(g["text"], p)
    if Counter(NUM.findall(mod.cd1_canonical(groups))) != Counter(NUM.findall(mod.cd1_normalize(g["text"]))):
        bad_num.append(g["text"])
check("numbers: for all %d wordings read, the clean text holds exactly the numbers of the original - each once, none invented, none dropped" % len(accepted), accepted and not bad_num, bad_num[:2])

# ================================================================ 6. the sabotage suite
def mutate(prop, n):
    """deterministic wrong proposals made from a correct one -> [(operator, proposal)]"""
    cp = lambda: json.loads(json.dumps(prop))
    out, G = [], prop["groups"]
    for gi, g in enumerate(G):
        for kind, k in [("age", i) for i in range(len(g["ages"]))] + [("cap", None)]:
            a, b = g["ages"][k] if kind == "age" else g["cap"]
            for op, (na, nb) in (("start_left", (a - 1, b)), ("start_right", (a + 1, b)), ("end_left", (a, b - 1)), ("end_right", (a, b + 1))):
                if 0 <= na < nb <= n:
                    m = cp()
                    if kind == "age":
                        m["groups"][gi]["ages"][k] = [na, nb]
                    else:
                        m["groups"][gi]["cap"] = [na, nb]
                    out.append((op, m))
        if len(g["ages"]) + 1 >= 2:                                       # the cap and the first age change places
            m = cp()
            m["groups"][gi]["cap"], m["groups"][gi]["ages"][0] = list(g["ages"][0]), list(g["cap"])
            out.append(("age_cap_swap", m))
        m = cp()
        m["groups"].append(json.loads(json.dumps(m["groups"][gi])))
        out.append(("duplicate_group", m))
        if len(G) >= 2:
            m = cp()
            del m["groups"][gi]
            out.append(("drop_group", m))
    for i in range(len(G) - 1):
        for j in range(i + 1, len(G)):
            m = cp()
            m["groups"][i]["cap"], m["groups"][j]["cap"] = m["groups"][j]["cap"], m["groups"][i]["cap"]
            out.append(("swap_caps", m))
            m = cp()
            m["groups"][i]["ages"], m["groups"][j]["ages"] = m["groups"][j]["ages"], m["groups"][i]["ages"]
            out.append(("swap_ages", m))
        m = cp()
        m["groups"][i]["ages"] = m["groups"][i]["ages"] + m["groups"][i + 1]["ages"]
        del m["groups"][i + 1]
        out.append(("merge_next", m))
    if len(G) >= 2:
        m = cp()
        m["groups"].reverse()
        out.append(("reverse_groups", m))
    for name, fn in (("no_schema", lambda m: m.pop("schema")), ("other_schema", lambda m: m.update(schema="cd1.v0")), ("extra_key", lambda m: m.update(note="x")),
                     ("index_too_big", lambda m: m["groups"][0].update(cap=[0, n + 5])), ("negative_index", lambda m: m["groups"][0].update(cap=[-1, 2])), ("float_index", lambda m: m["groups"][0].update(cap=[0.5, 2])),
                     ("empty_ages", lambda m: m["groups"][0].update(ages=[]))):
        m = cp()
        fn(m)
        out.append((name, m))
    return out


def sabotage(prop_filter=None):
    """-> dict(total, rejected, harmless, false, by operator) over the thousands of wrong proposals made from the baseline's correct ones; a 'false accept' is a reading that is not the hand-checked one"""
    res = dict(total=0, rejected=0, harmless=0, false=[], by=Counter(), rej_by=Counter())
    for g, p in accepted:
        _, tk = mod.cd1_tokens(g["text"])
        for op, m in mutate(p, len(tk)):
            if prop_filter and op not in prop_filter:
                continue
            res["total"] += 1
            res["by"][op] += 1
            try:
                slots, why = mod.cd1_prove(g["text"], m)
            except Exception as e:                                       # a check that raises on a wrong proposal is a bug of its own
                res["false"].append((g["text"], op, "RAISED " + repr(e)))
                continue
            if slots is None:
                res["rejected"] += 1
                res["rej_by"][op] += 1
            elif show(slots) == g["gold"]:
                res["harmless"] += 1
            else:
                res["false"].append((g["text"], op, show(slots)))
    return res


s = sabotage()
print(f"      sabotage: {s['total']} wrong proposals, {s['rejected']} rejected, {s['harmless']} turned out to be the same reading, {len(s['false'])} false accepts")
check("sabotage: at least 500 wrong proposals were made (%d), from every correct reading the baseline gives" % s["total"], s["total"] >= 500 and len(accepted) >= 150, (s["total"], len(accepted)))
check("sabotage: NOT ONE wrong proposal is accepted as a different reading (and none made a check raise)", not s["false"], s["false"][:3])
check("sabotage: most are rejected outright, the rest are provably the same reading (a span moved over a filler)", s["rejected"] >= 0.85 * s["total"] and s["rejected"] + s["harmless"] == s["total"], (s["rejected"], s["harmless"], s["total"]))
ops = ("start_left", "start_right", "end_left", "end_right", "age_cap_swap", "duplicate_group", "drop_group", "swap_caps", "swap_ages", "merge_next", "reverse_groups", "no_schema", "other_schema", "extra_key",
       "index_too_big", "negative_index", "float_index", "empty_ages")
check("sabotage: every one of the %d kinds of damage was made and rejected at least once (none of them is a vacuous kind)" % len(ops), all(s["rej_by"][o] > 0 for o in ops), [o for o in ops if s["rej_by"][o] == 0])


def put_back(name, patch, only):
    """switch one check off, run the part of the suite that check is for, put it back: it must now find false accepts - proof that the check does something"""
    saved = {k: getattr(mod, k) for k in patch}
    try:
        for k, v in patch.items():
            setattr(mod, k, v)
        return sabotage(only)["false"]
    finally:
        for k, v in saved.items():
            setattr(mod, k, v)


class Everything(set):
    def __contains__(self, x):
        return True


f3 = put_back("order", {"cd1_order_ok": lambda prop: True}, {"swap_caps", "swap_ages", "reverse_groups"})
check("put-back: with check 3 (the groups follow the text) switched off, swapped / reversed groups ARE accepted as wrong readings (%d) - so check 3 is what stops them" % len(f3), len(f3) > 0, len(f3))
f4 = put_back("agreement", {"cd1_agrees": lambda d, a: True, "cd1_canonical": lambda groups: " | ".join(", ".join(g["age_texts"]) + ": " + g["cap_text"] for g in groups[:1])}, {"start_left"})
check("put-back: a renderer that silently drops a group is caught by check 4 (the grammar's reading of the clean text must equal the phrases' reading) and not once it is switched off (%d)" % len(f4), len(f4) > 0 and not
      [x for x in sabotage({"start_left"})["false"]], len(f4))
multi = [(g, p) for g, p in accepted if len(p["groups"]) >= 2]
saved4 = (mod.cd1_canonical, mod.cd1_agrees)
try:
    mod.cd1_canonical = lambda groups: " | ".join(", ".join(x["age_texts"]) + ": " + x["cap_text"] for x in groups[:1])           # a renderer with a bug: it writes only the first group
    wrong = lambda g, r: r is not None and show(r) != g["gold"]                  # (a text whose groups all carry one cap reads the same without its later groups: harmless, not counted)
    through_on = [g["text"] for g, p in multi if wrong(g, mod.cd1_prove(g["text"], p)[0])]
    mod.cd1_agrees = lambda d, a: True
    through_off = [g["text"] for g, p in multi if wrong(g, mod.cd1_prove(g["text"], p)[0])]
finally:
    mod.cd1_canonical, mod.cd1_agrees = saved4
check("put-back: a renderer that writes only the first group - with check 4 ON none of the %d multi-group readings gets through as a WRONG reading; with check 4 OFF %d of them do" % (len(multi), len(through_off)),
      multi and not through_on and len(through_off) >= 0.8 * len(multi), (len(through_on), len(through_off), len(multi)))
dropped = []
for g, p in accepted:
    tt, tk = mod.cd1_tokens(g["text"])
    longer = g["text"] + " only Tata"                                     # the same phrases, plus a condition the proposal does not mention
    r1 = mod.cd1_prove(longer, p)[0]
    dropped.append((longer, r1))
check("check 2: a proposal for a text that carries an unmentioned condition ('... only Tata') is refused for every one of the %d readings" % len(dropped), dropped and all(r is None for _, r in dropped), [x for x, r in dropped if r is not None][:2])
saved_words = mod.CD1_FILLER_WORDS
mod.CD1_FILLER_WORDS = Everything()
try:
    leaked = [x for x, p in ((g["text"] + " only Tata", p) for g, p in accepted) if mod.cd1_prove(x, p)[0] is not None]
finally:
    mod.CD1_FILLER_WORDS = saved_words
check("put-back: with every word allowed as a filler, the dropped condition ('only Tata') IS accepted (%d of %d) - so the closed filler list is what stops it" % (len(leaked), len(accepted)), len(leaked) == len(accepted), len(leaked))

# ================================================================ 7. the rules store
tmp = tempfile.mkdtemp()
path = os.path.join(tmp, "learned_readings.json")
prov = {"proposed_by": "test", "approved_by": "test", "date": "2026-11-25"}
rule = rules_store.make_rule(mod, W, good, prov, "cd1-0001")
check("rules store: a rule is made only from a proposal that passes all four checks; it records the shape, the example and the slots it was approved with",
      rule["shape"] == mod.cd1_shape(W) and rule["expect"] == "D D 80 80 80 80 90 90" and rule["family"] == "cd1" and rule["schema"] == "cd1.v1")
try:
    rules_store.make_rule(mod, W, {"schema": "cd1.v1", "groups": [good["groups"][0]]}, prov, "cd1-0002")
    refused = False
except ValueError:
    refused = True
check("rules store: a proposal that fails a check cannot become a rule", refused)
rules_store.add(path, rule)
raw1 = open(path, encoding="utf-8").read()
doc2 = rules_store.load(path)
check("rules store: the file is one canonical document, one rule per line; load then dump gives the very same bytes", rules_store.dumps(doc2) == raw1 and raw1.count("\n") == 3 and raw1.endswith("]}\n"), raw1[:120])
try:
    rules_store.add(path, dict(rule, id="cd1-0009"))
    dup = False
except ValueError:
    dup = True
check("rules store: a second rule for the same shape is refused, and an id is never reused", dup and rules_store.next_id(doc2) == "cd1-0002")

# ================================================================ 8. the hook, end to end through build()
HEAD = ["Cluster segment", "Segment", "Body Type", "RTO Cluster", "State", "Make / Variant", "CD1 (OD-disc)"] + ["New", "1 Yr", "2 Yr", "3 Yr", "4 Yr", "5 Yr", "6-10 Yr", "11+ Yr"] * 2


def book(cd1_texts):
    rows = [("CV HCV", "GCV4 12 to 20T", "Dumper/Tipper", f"BAD GJ {i}", "Gujarat", "All", x) + (0.25,) * 8 + (0.3,) * 8 for i, x in enumerate(cd1_texts)]
    return mod.Book([mod.Sheet("LATEST CV COMBINED GRID", [[], ["", "", "", "", "", "", "", "COMPREHENSIVE"], ["", "", "", "", "", "", "", "CD2"], HEAD] + [list(r) for r in rows]),
                     mod.Sheet("CV Remarks", [["REMARKS FOR SCHOOL BUS"], ["Note:"], ["REMARKS FOR HCV"], ["Note: Volvo, Scania to block. \nOnly for Non-Dumper/Tipper: Diamler, Bharat Benz and Mahindra to operate at 70% CD1"]]),
                     mod.Sheet("Hidden old grid", [["x"]], visible=False)])


def run(b):
    mod.reset_run_lists()
    return mod.build(None, F, T, quiet, mod.Asker(interactive=False), book=b)


mod.MISSING_TABLES = "skip"
saved_sep = mod.CD1_SEP
mod.CD1_SEP = re.compile(r"\s*[:|,/&-]\s*|\s+|\band\b", re.I)               # an earlier, narrower grammar: a semicolon is no separator, so ';' texts are refused
semi = "New/1yr: 60%; 2-5yr: 80%; 6yr+: 85%"
check("setup: with the semicolon taken out of the grammar, the text '%s' is refused by cd1_read" % semi, mod.cd1_read(semi) is None)
r = baseline_cd1.solve(mod, semi)
check("setup: the baseline still cuts it into phrases (the semicolon is a known separator of the learned layer) and the four checks pass", r["status"] == "read" and show(r["slots"]) == "60 60 80 80 80 80 85 85", r)
learned = os.path.join(tmp, "rules_hook.json")
rules_store.add(learned, rules_store.make_rule(mod, semi, r["proposal"], prov, "cd1-0001"))
ENV = ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE")
old_env = {k: os.environ.get(k) for k in ENV}


def env(**kw):
    for k in ENV:
        os.environ.pop(k, None)
    os.environ.update({k: v for k, v in kw.items() if v is not None})


def caps(df):
    d = df[(df["product"] == "GCV 4W") & (df.sub_product == "1+1")]
    return d, sorted(set(d.tariff_max))


try:
    env(GRID_LEARNED_READINGS="off")
    df0, w0 = run(book([semi]))
    d0, _ = caps(df0)
    mod.collect_gaps(df0)
    check("hook: with the layer OFF the refused text is flagged exactly as before, and it is listed in the review sheet 'CD1 unread' with its payout cells",
          len(d0) > 0 and d0.remarks.str.contains("is not a discount text this script knows").all() and "CD1 unread" in mod.EXTRA_SHEETS and semi in set(mod.EXTRA_SHEETS["CD1 unread"].text)
          and "CD1 learned readings" not in mod.EXTRA_SHEETS, (d0.remarks.unique()[:1], list(mod.EXTRA_SHEETS)))
    env(GRID_LEARNED_READINGS_FILE=os.path.join(tmp, "nope.json"))
    df1, w1 = run(book([semi]))
    check("hook: a learned-readings file that is named but missing is a warning, and the text stays flagged", any("could not be used" in x for x in w1) and caps(df1)[0].remarks.str.contains("not a discount text").all(), w1[:3])
    env(GRID_LEARNED_READINGS_FILE=learned)
    df2, w2 = run(book([semi]))
    d2, c2 = caps(df2)
    mod.collect_gaps(df2)
    check("hook: with the rule, the same text is READ - the caps are the text's own (60 / 80 / 85), no flag on any row, nothing unread", len(d2) > 0 and c2 == [60.01, 80.01, 85.01] and (d2.remarks == "").all() and not mod.CD1_UNREAD, (c2, d2.remarks.unique()[:1]))
    check("hook: the review workbook lists the learned reading with the rule's id and the cap of each age group (sheet 'CD1 learned readings')",
          "CD1 learned readings" in mod.EXTRA_SHEETS and mod.EXTRA_SHEETS["CD1 learned readings"].iloc[0]["rule"] == "cd1-0001" and mod.EXTRA_SHEETS["CD1 learned readings"].iloc[0]["New"] == "60", mod.EXTRA_SHEETS.get("CD1 learned readings"))
    other = "New/1yr: 70%; 2-5yr: 90%; 6yr+: 95%"
    df3, w3 = run(book([other]))
    check("hook: the same shape with other NUMBERS is read too - the numbers come from the new text, not from the rule", caps(df3)[1] == [70.01, 90.01, 95.01] and (caps(df3)[0].remarks == "").all(), caps(df3)[1])
    df4, w4 = run(book(["New/1yr: 70%; 2-5yr: 150%; 6yr+: 95%"]))
    check("hook: ... but a number the checks refuse (150%) is not read: the text stays flagged even though its shape has a rule", caps(df4)[0].remarks.str.contains("not a discount text").all(), caps(df4)[0].remarks.unique()[:1])
    df5, w5 = run(book(["New/1yr: 60%; 2-5yr: 80%; 6yr+: 85% only Tata", "New/1yr: 60%; 2-5yr: 80%"]))
    check("hook: another shape (an added condition, a missing group) has no rule and stays flagged", caps(df5)[0].remarks.str.contains("not a discount text").all() and len(mod.CD1_LEARNED) == 0, mod.CD1_LEARNED)
    env(GRID_LEARNED_READINGS="off", GRID_LEARNED_READINGS_FILE=learned)
    df6, w6 = run(book([semi]))
    check("hook: GRID_LEARNED_READINGS=off switches the layer off even when the file is named", caps(df6)[0].remarks.str.contains("not a discount text").all() and not any("learned" in x for x in w6))
    bad = json.loads(open(learned, encoding="utf-8").read())
    variants = {"another schema": lambda r: r.update(schema="cd1.v2"), "an example that no longer reads": lambda r: r.update(example="New/1yr: 60%; 2-5yr: 80%; 6yr+: 85% only Tata", shape=mod.cd1_shape("New/1yr: 60%; 2-5yr: 80%; 6yr+: 85% only Tata")),
                "other slots than approved": lambda r: r.update(expect="D D D D D D D D"), "a shape that is not its example's": lambda r: r.update(shape="x"), "a missing key": lambda r: r.pop("proposal")}
    for what, fn in variants.items():
        doc_bad = json.loads(json.dumps(bad))
        fn(doc_bad["rules"][0])
        p = os.path.join(tmp, "bad.json")
        open(p, "w", encoding="utf-8").write(json.dumps(doc_bad))
        env(GRID_LEARNED_READINGS_FILE=p)
        dfb, wb = run(book([semi]))
        check("hook: a rule with %s is NOT used - the run warns and the text stays flagged" % what, any("learned reading" in x or "a rule of the file" in x for x in wb) and caps(dfb)[0].remarks.str.contains("not a discount text").all(), wb[:2])
    twice = json.loads(json.dumps(bad))
    twice["rules"].append(dict(twice["rules"][0], id="cd1-0002"))
    p = os.path.join(tmp, "twice.json")
    open(p, "w", encoding="utf-8").write(json.dumps(twice))
    env(GRID_LEARNED_READINGS_FILE=p)
    dft, wt = run(book([semi]))
    check("hook: two rules for one shape are both dropped (the run warns), nothing is guessed between them", any("claim the same shape" in x for x in wt) and caps(dft)[0].remarks.str.contains("not a discount text").all(), wt[:2])
    open(p, "w", encoding="utf-8").write("{ not json")
    dfj, wj = run(book([semi]))
    check("hook: a file that is not JSON is a warning, never a crash", any("could not be used" in x for x in wj) and caps(dfj)[0].remarks.str.contains("not a discount text").all(), wj[:2])
    mod.CD1_SEP = saved_sep                                                  # the full grammar again: it reads the example itself, so the rule is never reached (the grammar is asked first)
    env(GRID_LEARNED_READINGS_FILE=learned)
    dfg, wg = run(book([semi]))
    check("hook: once the grammar reads the text by itself the rule is never reached - same rows, and the learned list stays empty", (caps(dfg)[0].remarks == "").all() and caps(dfg)[1] == [60.01, 80.01, 85.01] and not mod.CD1_LEARNED and not any("superseded" in x for x in wg), wg[:2])
finally:
    mod.CD1_SEP = saved_sep
    for k, v in old_env.items():
        os.environ.pop(k, None)
        if v is not None:
            os.environ[k] = v
    mod.cd1_rules_reset()

# ================================================================ 9. a rule for another shape leaves a real month untouched
nov = os.path.join(helpers.INPUTS, "godigit_nov26.xlsx")
if os.path.exists(nov):
    saved_missing = mod.MISSING_TABLES
    mod.MISSING_TABLES = "ask"

    def build_nov():
        answers = iter(["1"])                                              # the one question of the November workbook: the private-car slab

        def _answer(prompt):
            try:
                return next(answers)
            except StopIteration:
                raise EOFError
        mod.reset_run_lists()
        return mod.build(nov, F, T, quiet, mod.Asker(interactive=True, input_fn=_answer, out=lambda *x: None))
    try:
        env(GRID_LEARNED_READINGS="off")
        base, _ = build_nov()
        unread_off = dict(mod.CD1_UNREAD)
        env(GRID_LEARNED_READINGS_FILE=learned)                             # the file of section 8 (the semicolon shape): no text of the real workbook has that shape
        other, w_other = build_nov()
        check("a real month with a rule for ANOTHER shape loaded is unchanged: the %d rows of the November workbook are identical, column for column, flags included" % len(base),
              len(base) > 100000 and base.equals(other) and int((base.remarks != "").sum()) == 828, (len(base), len(other)))
        check("... the rule was loaded and checked but read nothing, and no warning came of it", not mod.CD1_LEARNED and mod.CD1_RULES["rules"] and not mod.CD1_RULES["problems"], (mod.CD1_LEARNED, mod.CD1_RULES["problems"]))
        tata = "New: With Addon: 85/90%|Without Addon: -100%"
        check("the real workbook's one text that stays unread (the TATA wording with '-100%') is listed in 'CD1 unread' - and the baseline refuses it too, so no rule can be made for it",
              mod.norm(tata) in unread_off and baseline_cd1.solve(mod, tata)["status"] != "read", list(unread_off))
    finally:
        mod.MISSING_TABLES = saved_missing
        for k, v in old_env.items():
            os.environ.pop(k, None)
            if v is not None:
                os.environ[k] = v
        mod.cd1_rules_reset()
else:
    print("note: regression/inputs/godigit_nov26.xlsx is missing - the real-workbook checks were skipped")

# ================================================================ 10. no model library anywhere; a network library only where phase B needs one
forbidden_lib = re.compile(r"^\s*(?:import|from)\s+(requests|httpx|aiohttp|transformers|torch|llama_cpp|ollama|openai|anthropic|huggingface_hub|onnxruntime|tensorflow)\b", re.M)
forbidden_net = re.compile(r"^\s*(?:import|from)\s+(socket|urllib|http|ftplib|smtplib|websocket)\b", re.M)
NET_ALLOWED = {"fetch.py": {"urllib"}, "llm_server.py": {"socket", "urllib"}}   # phase B: the download of the pinned files (fetch.py) and the request to the local server on the loopback address (llm_server.py)
check("the import patterns of that check do match what they are for (a pattern that matches nothing would let any import through)",
      all(forbidden_lib.search(s) for s in ("import requests\n", "from openai import OpenAI\n", "    import llama_cpp as l\n", "import transformers.models\n"))
      and all(forbidden_net.search(s) for s in ("import urllib.request\n", "from http.server import X\n", "import socket\n", "  import websocket\n"))
      and not any(forbidden_net.search(s) for s in ("import subprocess\n", "import json\n", "# import socket\n")) and forbidden_lib.search("import requests_not_this_one_xyz\n") is None)
hits = []
for fn in sorted(os.listdir(os.path.join(ROOT, "tools", "wording_proposer"))):
    if fn.endswith(".py"):
        text_ = open(os.path.join(ROOT, "tools", "wording_proposer", fn), encoding="utf-8").read()
        hits += [(fn, m.group(1)) for m in forbidden_lib.finditer(text_)]
        hits += [(fn, m.group(1)) for m in forbidden_net.finditer(text_) if m.group(1) not in NET_ALLOWED.get(fn, set())]
check("the tools import no hosted-API client or Python model library anywhere (the model is a separate local server process), and no network library except fetch.py (urllib: the pinned downloads) and "
      "llm_server.py (socket, urllib: the loopback server) - the phase A tools and the proposer import none", not hits and len(os.listdir(os.path.join(ROOT, "tools", "wording_proposer"))) >= 5, hits)

passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
