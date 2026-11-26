"""Checks of the approval command of the learned CD1 readings (tools/wording_proposer/approve.py) and of the rules store it uses.  No model, no network: the rules propose, a scripted 'person' answers.

  * the sources: the review workbook's sheet 'CD1 unread' (found by name, its columns by their headers), a text file, --text;
  * what each wording needs: read by the grammar already / read by a rule / one reading to approve / several readings to choose from / refused / rejected earlier;
  * the conversation: nothing is saved without an explicit answer (Enter = not now, end of input = quit, a dry run writes nothing), one question per pattern, a rule is canonical and passes the
    script's own check, the converter's own loader must read the wording back to what was shown (else the file is put back byte for byte), ids are never reused, a rejected reading is not offered again;
  * end to end through the converter: a wording nothing could read -> the review workbook -> an approval -> the next run reads it, with other numbers too.
Run:  .venv\\Scripts\\python.exe tests\\approve_tests.py"""
import contextlib
import datetime as dt
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

import pandas as pd

os.environ["GRID_RTO_NAMES"] = "cluster"
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TOOLS = os.path.join(ROOT, "tools", "wording_proposer")
sys.path.insert(0, HERE)
sys.path.insert(0, TOOLS)
import helpers  # noqa: E402
import approve  # noqa: E402
import baseline_cd1  # noqa: E402
import common  # noqa: E402
import rules_store  # noqa: E402

gd = common.load_godigit()                                 # the grammar the approval command uses
mod = helpers.load_script("godigit_agency_to_config.py")   # the converter as the end-to-end part runs it
approve.today = lambda: "2026-11-25"
results = []
tmp = tempfile.mkdtemp()


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def path(name):
    return os.path.join(tmp, name)


# wordings the Go Digit script refuses but the rules can read: a stray 'for' or 'age' between phrases (the real grammar, not a narrowed one)
GAP_A, GAP_A2 = "0-2 yr for - 0-60%; 3yr+ - 0-90%", "0-2 yr for - 0-70%; 3yr+ - 0-85%"      # one pattern, other numbers
GAP_B = "2-5yr for : 75% | 6yr+: 85%/90%"                                                     # names no 'New' / '1 Yr' group
GAP_C = "2-5yr: 70% | 6-10yr:80% |10yr+: 85% for"
AMBIG = "age age 0-1 - 70%; age 2+ 0-60%"                                                     # two readings pass every check
REFUSED = "only for hilly regions"
PLAIN = "New/1yr: 60% | 2-5yr: 80% | 6yr+: 85%"                                              # the grammar reads it by itself


class Script:
    """a person who answers from a list; at the end of the list the input ends (EOF)"""

    def __init__(self, *answers):
        self.answers, self.prompts = list(answers), []

    def __call__(self, prompt):
        self.prompts.append(prompt)
        if not self.answers:
            raise EOFError
        return self.answers.pop(0)


def items(*texts, cells=None, rows=None):
    return [approve.prepare(gd, dict(raw=t, grid_rows=(rows or {}).get(t), cells_text=(cells or {}).get(t, ""))) for t in texts]


def go(texts, answers, rules, **kw):
    lines, script = [], Script(*answers)
    res = approve.review(gd, items(*texts, **kw.pop("item_kw", {})), rules, script, lines.append, **kw)
    return res, lines, script


def read_rules(p):
    return rules_store.load(p)["rules"] if os.path.exists(p) else []


def stop_of(fn, *a, **k):
    """the message of the Stop the call raises, None when it raises nothing; anything else that goes wrong comes back as 'UNEXPECTED ...' so the check that asked fails by its own name"""
    try:
        fn(*a, **k)
        return None
    except approve.Stop as e:
        return str(e)
    except Exception as e:
        return f"UNEXPECTED {type(e).__name__}: {e}"


def bytes_of(p):
    return open(p, "rb").read() if os.path.exists(p) else None


# ================================================================ 1. the fixtures are what the tests assume (a changed grammar fails here, loudly)
check("fixtures: the grammar refuses the wordings with a stray 'for' / 'age', the rules read them", all(gd.cd1_read(x) is None and baseline_cd1.solve(gd, x)["status"] == "read" for x in (GAP_A, GAP_A2, GAP_B, GAP_C)))
check("fixtures: one wording has two readings that both pass the checks, one cannot be cut into phrases, one the grammar reads itself",
      gd.cd1_read(AMBIG) is None and baseline_cd1.solve(gd, AMBIG)["status"] == "ambiguous" and baseline_cd1.solve(gd, REFUSED)["status"] == "refused" and gd.cd1_read(PLAIN) is not None)
check("fixtures: two wordings of one pattern differ only in their numbers", gd.cd1_shape(GAP_A) == gd.cd1_shape(GAP_A2) != gd.cd1_shape(GAP_B))

# ================================================================ 2. the sources
cells8 = " | ".join(["0.25"] * 8)
wb = path("review.xlsx")
with pd.ExcelWriter(wb, engine="openpyxl") as xw:
    pd.DataFrame([("Rows", "100")], columns=["item", "value"]).to_excel(xw, sheet_name="Summary", index=False)
    pd.DataFrame([(GAP_A, 12, cells8), (REFUSED, 3, "")], columns=["Text", "Grid rows", "Payout Cells"]).to_excel(xw, sheet_name="cd1_unread", index=False)
got, note = approve.read_source(wb, [])
check("source: a review workbook gives the wordings of its sheet 'CD1 unread' - the sheet found by its name, the columns by their headers (any capitals, spaces or underscores)",
      [e["raw"] for e in got] == [GAP_A, REFUSED] and [e["grid_rows"] for e in got] == [12, 3] and got[0]["cells_text"] == cells8 and got[1]["cells_text"] == "" and not note, got)
wb2 = path("review_none.xlsx")
with pd.ExcelWriter(wb2, engine="openpyxl") as xw:
    pd.DataFrame([("Rows", "100")], columns=["item", "value"]).to_excel(xw, sheet_name="Summary", index=False)
got, note = approve.read_source(wb2, [])
check("source: a workbook without the sheet means nothing was left unread - said, not an error", got == [] and len(note) == 1 and "no sheet" in note[0] and "Summary" in note[0], (got, note))
wb3 = path("review_bad.xlsx")
with pd.ExcelWriter(wb3, engine="openpyxl") as xw:
    pd.DataFrame([(GAP_A,)], columns=["wording"]).to_excel(xw, sheet_name="CD1 unread", index=False)
msg = stop_of(approve.read_source, wb3, [])
check("source: a sheet 'CD1 unread' without a column headed 'text' stops and names the headers it has", msg and "no column headed 'text'" in msg and "wording" in msg, msg)
junk = path("junk.xlsx")
open(junk, "wb").write(b"this is not a workbook")
check("source: a file that is not a workbook stops with a message that names the file, not a traceback", "cannot be opened as a workbook" in (stop_of(approve.read_source, junk, []) or "") and junk in (stop_of(approve.read_source, junk, []) or ""))
txt = path("wordings.txt")
open(txt, "w", encoding="utf-8-sig").write("# a comment\n\n" + GAP_A + "\n   \n" + REFUSED + "  \n")
got, _ = approve.read_source(txt, [GAP_B, "  "])
check("source: a text file gives one wording per line (BOM, comments and blank lines ignored) and --text adds to it", [e["raw"] for e in got] == [GAP_A, REFUSED, GAP_B], got)
check("source: no source at all and a file that is not there each stop with a message", "name a source" in (stop_of(approve.read_source, None, []) or "")
      and "does not exist" in (stop_of(approve.read_source, path("nope.txt"), []) or ""))
open(path("a.csv"), "w").write("x")
check("source: a .csv is not a source (a review workbook or a text file only)", "review workbook (.xlsx) or a text file" in (stop_of(approve.read_source, path("a.csv"), []) or ""))

# ================================================================ 3. a wording is prepared exactly as the script hands it to the grammar
it = items(GAP_A + ", TATA age 0 - 50%")[0]
check("prepare: the 'TATA age 0 - ...' clause is cut off first, as cd1_slots does, and the text that reaches the grammar is the one the rule is made for", it["text"] == GAP_A and it["raw"].endswith("50%") and it["shape"] == gd.cd1_shape(GAP_A))
check("prepare: long dashes become hyphens", items("0–2 yr for – 0–60%; 3yr+ – 0–90%")[0]["text"] == GAP_A)
check("prepare: the eight payout cells are read back from the sheet's text; anything else is no cells",
      approve.split_cells(cells8) == ["0.25"] * 8 and approve.split_cells("") is None and approve.split_cells("a | b | c") is None and approve.split_cells(" | ".join(["x"] * 9)) is None)

# ================================================================ 4. what each wording needs
none_rules = path("none.json")
by_shape = {}
res = {x: approve.classify(gd, items(x)[0], by_shape, set(), False) for x in (GAP_A, AMBIG, REFUSED, PLAIN, "")}
check("classify: one reading to approve / two readings to choose from / refused with the reason / the grammar reads it / an empty wording",
      res[GAP_A]["kind"] == "read" and len(res[GAP_A]["readings"]) == 1 and res[AMBIG]["kind"] == "ambiguous" and len(res[AMBIG]["readings"]) == 2 and res[REFUSED]["kind"] == "refused"
      and "no way to cut" in res[REFUSED]["why"] and res[PLAIN]["kind"] == "grammar" and res[""]["kind"] == "refused", {k: v["kind"] for k, v in res.items()})
ra, ra2 = res[GAP_A]["readings"][0], approve.classify(gd, items(GAP_A2)[0], by_shape, set(), False)["readings"][0]
check("classify: a reading has an eight-character code that depends on the pattern and the spans, never on the numbers (the same reading next month has the same code); the two readings of an ambiguous text differ",
      re.fullmatch(r"[0-9a-f]{8}", ra["code"]) and ra["code"] == ra2["code"] and ra["show"] != ra2["show"] and res[AMBIG]["readings"][0]["code"] != res[AMBIG]["readings"][1]["code"], (ra, ra2["code"]))
cells_a = {GAP_B: " | ".join(["0.25"] * 8)}
no_cells = approve.classify(gd, items(GAP_B)[0], by_shape, set(), False)["readings"][0]["show"]
with_cells = approve.classify(gd, items(GAP_B, cells=cells_a)[0], by_shape, set(), False)["readings"][0]["show"]
check("classify: the payout cells of the row count - a wording that names no 'New' / '1 Yr' group while their cells HAVE a payout is shown as 'no limit named', as the converter will write it",
      no_cells.startswith("D D 75") and with_cells.startswith("100 (no limit named) 100 (no limit named) 75"), (no_cells, with_cells))
rules_p = path("classify_rules.json")
rule1 = rules_store.make_rule(gd, GAP_A, ra["proposal"], {"approved_by": "test"}, "cd1-0001")
rules_store.add(rules_p, rule1)
by_shape = {r["shape"]: r for r in read_rules(rules_p)}
c2 = approve.classify(gd, items(GAP_A2)[0], by_shape, set(), False)
c3 = approve.classify(gd, items("0-2 yr for - 0-150%; 3yr+ - 0-90%")[0], by_shape, set(), False)
check("classify: a wording whose pattern has a rule is 'covered' when the rule reads it, and 'rule_fails' (with the reason) when its numbers fail a check - never a second rule for the pattern",
      c2["kind"] == "covered" and c2["rule"] == "cd1-0001" and c3["kind"] == "rule_fails" and "cd1-0001" in c3["why"], (c2["kind"], c3["kind"], c3.get("why")))
broken = dict(rule1, expect="1 2 3 4 5 6 7 8")
c4 = approve.classify(gd, items(GAP_A2)[0], {broken["shape"]: broken}, set(), False)
check("classify: a rule that fails its own check is 'rule_broken' and the message says to remove it first", c4["kind"] == "rule_broken" and "approve.py remove cd1-0001" in c4["why"], c4)
c5 = approve.classify(gd, items(GAP_A)[0], {}, {ra["code"]}, False)
c6 = approve.classify(gd, items(GAP_A)[0], {}, {ra["code"]}, True)
check("classify: a reading rejected earlier is 'rejected' and not offered; --again offers it", c5["kind"] == "rejected" and c6["kind"] == "read", (c5["kind"], c6["kind"]))
c7 = approve.classify(gd, items(AMBIG)[0], {}, {res[AMBIG]["readings"][0]["code"]}, False)
check("classify: when one of two readings was rejected earlier the other is still offered, with a note", c7["kind"] == "read" and c7["turned_down"] == 1 and c7["readings"][0]["code"] == res[AMBIG]["readings"][1]["code"], c7["kind"])

# ================================================================ 5. the plain-words view
lines = approve.explain(gd, items(GAP_A)[0], ra)
check("explain: the groups in words (which ages go with which limit) and the limit for each vehicle age", lines[0] == 'group 1: ages "0-2 yr"  ->  limit "0-60%"' and lines[1] == 'group 2: ages "3yr+"  ->  limit "0-90%"'
      and lines[2] == "so the limit for each vehicle age is:  New 60 | 1 Yr 60 | 2 Yr 60 | 3 Yr 90 | 4 Yr 90 | 5 Yr 90 | 6-10 Yr 90 | 11+ Yr 90", lines)
out = []
grp = dict(shape=gd.cd1_shape(GAP_A), items=items(GAP_A, GAP_A2, rows={GAP_A: 10, GAP_A2: 4}), readings=[ra], turned_down=0, kind="read")
grp["rep"] = grp["items"][0]
approve.show_group(gd, out.append, 1, 3, grp, False)
text = "\n".join(out)
check("show_group: the wording, its pattern, the other wordings of the pattern, the count of grid rows, the reading, its code and what approving means; and 'Enter = not now'",
      all(s in text for s in (GAP_A, "#-# yr for - #-#%", f"Also:          {GAP_A2}", "[1 of 3]", "on 14 grid rows", "(all four checks passed)", f"code {ra['code']}", "saves a rule for the PATTERN", "Enter = not now")), text)
out = []
amb_item = items(AMBIG)[0]
approve.show_group(gd, out.append, 1, 1, dict(shape=amb_item["shape"], items=[amb_item], rep=amb_item, readings=res[AMBIG]["readings"], turned_down=0, kind="ambiguous"), True)
text = "\n".join(out)
check("show_group: two readings are shown side by side with their own codes and 'only you can say which one the insurer means'; a dry run does not say 'Enter = not now'",
      "only you can say which one the insurer means" in text and "Reading 1" in text and "Reading 2" in text and all(r["code"] in text for r in res[AMBIG]["readings"]) and "Enter = not now" not in text, text)
out = []
tata_item = items(GAP_A + ", TATA age 0 - 50%")[0]
approve.show_group(gd, out.append, 1, 1, dict(shape=tata_item["shape"], items=[tata_item], rep=tata_item, readings=[ra], turned_down=0, kind="read"), False)
check("show_group: when the grammar sees another text than the cell holds (the TATA clause is cut off) both are shown", "As the grammar sees it:  " + GAP_A in "\n".join(out), out)

# ================================================================ 6. the conversation: nothing is saved without an explicit answer
rp = path("conv1.json")
res1, lines, script = go([GAP_A, GAP_A2, GAP_B, REFUSED, PLAIN], ["y", "n"], rp)
rules = read_rules(rp)
check("review: 'y' saves a rule for the pattern, 'n' saves nothing; the two wordings of one pattern are ONE question; the unreadable and the grammar-read wordings are not asked",
      len(script.prompts) == 2 and res1["approved"] == ["cd1-0001"] and len(rules) == 1 and rules[0]["example"] in (GAP_A, GAP_A2) and res1["skipped"] == 1 and any("STILL UNREAD" in x and REFUSED in x for x in lines), (script.prompts, res1))
r1 = rules[0]
check("review: the rule is canonical (load then dump gives the file's bytes), has the shape, the slots it was approved with and who proposed / approved / how / when / from what, and passes the script's own check",
      rules_store.dumps(rules_store.load(rp)) == open(rp, encoding="utf-8").read() and r1["family"] == "cd1" and r1["schema"] == "cd1.v1" and r1["shape"] == gd.cd1_shape(GAP_A) and r1["expect"] == "60 60 60 90 90 90 90 90"
      and r1["provenance"]["approved_by"] == "person" and r1["provenance"]["how"] == "interactive" and r1["provenance"]["approved_on"] == "2026-11-25" and r1["provenance"]["source"] == "typed"
      and "no model" in r1["provenance"]["proposed_by"] and r1["provenance"]["code"] == ra["code"] and gd.cd1_rule_problem(r1) is None, r1)
hist = approve.read_history(rp)
check("review: every approval is appended to the history file next to the rules file (id, code, pattern, example, who, when)", len(hist) == 1 and hist[0]["event"] == "approved" and hist[0]["id"] == "cd1-0001"
      and hist[0]["code"] == ra["code"] and hist[0]["by"] == "person" and approve.history_path(rp).endswith("conv1.history.jsonl"), hist)
check("review: the other wording of the pattern is read by the new rule with ITS numbers", gd.cd1_prove(GAP_A2, r1["proposal"])[0] is not None and common.show(gd, gd.cd1_prove(GAP_A2, r1["proposal"])[0]) == "70 70 70 85 85 85 85 85")
res2, lines, script = go([GAP_A, GAP_A2], [], rp)
check("review: asked again later, a pattern that has its rule is not asked about - it is reported as read by a rule", script.prompts == [] and res2["covered"] == 2 and res2["approved"] == [], (script.prompts, res2))
for label, answers in (("n", ["n"]), ("Enter", [""]), ("end of input", [])):
    rp2 = path(f"conv_{label.replace(' ', '_')}.json")
    r_, _, s_ = go([GAP_A], answers, rp2)
    check(f"review: '{label}' saves nothing - no rules file, no history", not os.path.exists(rp2) and not os.path.exists(approve.history_path(rp2)) and not r_["approved"], os.listdir(tmp))
rp3 = path("conv_quit.json")
res3, _, s3 = go([GAP_A, GAP_B, GAP_C], ["y", "q"], rp3)
check("review: 'q' stops - what was approved before is kept, nothing after it is asked or saved", len(s3.prompts) == 2 and res3["quit"] and len(read_rules(rp3)) == 1 and res3["approved"] == ["cd1-0001"], (s3.prompts, res3))
rp4 = path("conv_invalid.json")
res4, lines, s4 = go([GAP_A], ["maybe", "yes please", "y"], rp4)
check("review: an answer nobody understands is asked again (with a hint), it is never taken as a yes", len(s4.prompts) == 3 and any("Please answer y, n, r or q" in x for x in lines) and res4["approved"] == ["cd1-0001"], (s4.prompts, lines[-6:]))
rp5 = path("conv_reject.json")
res5, _, _ = go([GAP_A], ["r"], rp5)
hist5 = approve.read_history(rp5)
check("review: 'r' rejects for good - no rule, one 'rejected' event with the reading's code", not os.path.exists(rp5) and res5["rejected"] == 1 and len(hist5) == 1 and hist5[0]["event"] == "rejected" and hist5[0]["code"] == ra["code"], hist5)
res5b, lines5b, s5b = go([GAP_A, GAP_A2], [], rp5)
check("review: a rejected reading is not offered again, and the list of unread wordings says why", s5b.prompts == [] and any("rejected earlier" in x for x in lines5b) and len(res5b["unread"]) == 2, lines5b[-4:])
res5c, _, s5c = go([GAP_A], ["n"], rp5, again=True)
check("review --again offers a rejected reading again", len(s5c.prompts) == 1)
# ambiguous
rp6 = path("conv_amb.json")
res6, lines6, s6 = go([AMBIG], ["3", "2"], rp6)
r6 = read_rules(rp6)
check("review: with two readings only the person's choice saves a rule (an answer outside the list is asked again); the rule is the CHOSEN reading and says how many were offered",
      len(r6) == 1 and r6[0]["expect"] == res[AMBIG]["readings"][1]["show"] and r6[0]["provenance"]["readings_offered"] == 2 and len(s6.prompts) == 2 and any("Please answer 1/2, n, r or q" in x for x in lines6), (r6, s6.prompts))
rp7 = path("conv_amb2.json")
go([AMBIG], ["r"], rp7)
check("review: rejecting an ambiguous text rejects BOTH readings", len([e for e in approve.read_history(rp7) if e["event"] == "rejected"]) == 2)
rp8 = path("conv_amb3.json")
go([AMBIG], ["1"], rp8)
check("review: choosing one reading rejects nothing", [e["event"] for e in approve.read_history(rp8)] == ["approved"] and read_rules(rp8)[0]["expect"] == res[AMBIG]["readings"][0]["show"])
# dry run
rp9 = path("conv_dry.json")
res9, lines9, s9 = go([GAP_A, AMBIG, REFUSED], [], rp9, dry_run=True, source_arg="review.xlsx")
text9 = "\n".join(lines9)
check("review --dry-run: asks nothing, writes nothing (no rules file, no history), prints every code and the command to approve, and says it was a dry run",
      s9.prompts == [] and not os.path.exists(rp9) and not os.path.exists(approve.history_path(rp9)) and ra["code"] in text9 and all(r["code"] in text9 for r in res[AMBIG]["readings"])
      and 'apply "review.xlsx" --approve' in text9 and "Dry run: 2 pattern(s) are waiting for a decision" in text9 and "STILL UNREAD" in text9, text9[-700:])
res10, lines10, s10 = go([GAP_A], ["y"], path("conv_by.json"), by="Asha", source="REVIEW_2026-11.xlsx", item_kw=dict(rows={GAP_A: 12}))
r10 = read_rules(path("conv_by.json"))[0]
check("review: --by and the source file's name are written into the rule, with the count of grid rows seen", r10["provenance"]["approved_by"] == "Asha" and r10["provenance"]["source"] == "REVIEW_2026-11.xlsx" and r10["provenance"]["grid_rows_seen"] == 12, r10["provenance"])

# ================================================================ 7. apply: decisions a person made elsewhere, given as codes
rpa = path("apply1.json")
its = items(GAP_A, GAP_B, AMBIG)
groups, _ = approve.plan(gd, its, rpa, False)
codes = {g["rep"]["text"]: [r["code"] for r in g["readings"]] for g in groups}
lines = []
resa = approve.apply(gd, its, rpa, [codes[GAP_A][0]], [codes[GAP_B][0]], lines.append, "Asha", "unread.xlsx")
check("apply: the approved code becomes a rule (how = apply), the rejected code is recorded, the pattern named by neither is left undecided",
      resa["approved"] == ["cd1-0001"] and resa["rejected"] == 1 and len(read_rules(rpa)) == 1 and read_rules(rpa)[0]["provenance"]["how"] == "apply" and read_rules(rpa)[0]["provenance"]["approved_by"] == "Asha"
      and [e["event"] for e in approve.read_history(rpa)] == ["rejected", "approved"] and resa["skipped"] == 1, (resa, approve.read_history(rpa)))
for label, ap_, rej_, says in (("an unknown code", ["deadbeef"], [], "no reading with the code deadbeef"), ("a code that is both approved and rejected", [codes[GAP_A][0]], [codes[GAP_A][0]], "both approved and rejected"),
                                ("both readings of one pattern", codes[AMBIG], [], "two readings of one pattern"), ("an approved code named twice", [codes[GAP_A][0]] * 2, [], "is named twice"),
                                ("a rejected code named twice", [], [codes[GAP_B][0]] * 2, "is named twice")):
    rpx = path("apply_bad_" + re.sub(r"\W+", "_", label) + ".json")
    msg = stop_of(approve.apply, gd, its, rpx, ap_, rej_, lambda *_: None)
    check(f"apply: {label} stops with its own message before anything is written", msg and says in msg and not os.path.exists(rpx) and not os.path.exists(approve.history_path(rpx)), msg)
rpr = path("apply_again.json")
go([GAP_A], ["r"], rpr)
try:
    resr = approve.apply(gd, items(GAP_A), rpr, [ra["code"]], [], lambda *_: None)
except approve.Stop as e:
    resr = dict(approved=[], why=str(e))
check("apply: a reading rejected earlier can be approved when a person names its code (a change of mind)", resr["approved"] == ["cd1-0001"] and len(read_rules(rpr)) == 1, resr)

# ================================================================ 8. verification with the converter's own loader, and the rollback
rpv = path("verify.json")
go([GAP_A], ["y"], rpv)
before_bytes, before_hist = bytes_of(rpv), bytes_of(approve.history_path(rpv))
real_check = approve.converter_check
approve.converter_check = lambda *a, **k: (False, "boom")
try:
    msg = stop_of(approve.approve_reading, gd, rpv, items(GAP_B)[0], approve.classify(gd, items(GAP_B)[0], {}, set(), False)["readings"][0], 1, "person", "interactive", "typed")
finally:
    approve.converter_check = real_check
check("rollback: when the converter's own loader does not accept the new rule the rules file is put back BYTE FOR BYTE and the history gets no event", msg and "boom" in msg and bytes_of(rpv) == before_bytes
      and bytes_of(approve.history_path(rpv)) == before_hist and not os.path.exists(rpv + ".tmp"), msg)
rpv2 = path("verify_new.json")
approve.converter_check = lambda *a, **k: (False, "boom")
try:
    msg = stop_of(approve.approve_reading, gd, rpv2, items(GAP_A)[0], ra, 1, "person", "interactive", "typed")
finally:
    approve.converter_check = real_check
check("rollback: when there was no rules file the failed approval leaves none (and no history)", msg and not os.path.exists(rpv2) and not os.path.exists(approve.history_path(rpv2)), msg)
def interrupted(*a, **k):
    raise KeyboardInterrupt


approve.converter_check = interrupted
try:
    try:
        approve.approve_reading(gd, rpv, items(GAP_B)[0], approve.classify(gd, items(GAP_B)[0], {}, set(), False)["readings"][0], 1, "person", "interactive", "typed")
        raised = "no interrupt"
    except KeyboardInterrupt:
        raised = "KeyboardInterrupt"
finally:
    approve.converter_check = real_check
check("rollback: a Ctrl-C between the write and the read-back also puts the file back byte for byte (no rule the converter's loader never confirmed) and still stops the program",
      raised == "KeyboardInterrupt" and bytes_of(rpv) == before_bytes and bytes_of(approve.history_path(rpv)) == before_hist, raised)
real_learned = gd.cd1_learned_slots
gd.cd1_learned_slots = lambda t, cells=None: None
try:
    msg = stop_of(approve.approve_reading, gd, path("verify_real.json"), items(GAP_A)[0], ra, 1, "person", "interactive", "typed")
finally:
    gd.cd1_learned_slots = real_learned
check("rollback: the REAL check (not a stub) fails when the script's loader cannot read the wording back, and the file is not left behind", msg and "does not read the wording" in msg and not os.path.exists(path("verify_real.json")), msg)
env_before = {k: os.environ.get(k) for k in ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE")}
go([GAP_C], ["y"], path("verify_env.json"))
check("verify: the environment of the process is exactly as it was after an approval (the loader was pointed at the file only for the check), and the script's rule cache is empty again",
      {k: os.environ.get(k) for k in env_before} == env_before and gd.CD1_RULES["rules"] is None and not gd.CD1_LEARNED, (env_before, {k: os.environ.get(k) for k in env_before}))
foreign = path("foreign.json")
open(foreign, "w").write('{"format":"something else","rules":[]}')
msg = stop_of(approve.approve_reading, gd, foreign, items(GAP_A)[0], ra, 1, "person", "interactive", "typed")
check("approve: a file that is not a learned-readings file is never touched", msg and "cannot be used" in msg and open(foreign).read() == '{"format":"something else","rules":[]}', msg)
left = approve.check_siblings(gd, dict(items=items(GAP_A2, "0-2 yr for - 0-150%; 3yr+ - 0-90%")), r1)
check("check_siblings: the other wordings of the pattern are tried with the new rule; one whose numbers fail a check is reported and stays flagged", [x[0]["raw"] for x in left] == ["0-2 yr for - 0-150%; 3yr+ - 0-90%"], left)

# ================================================================ 9. list, remove, ids that are never reused
out = []
bad = approve.list_rules(gd, rpv, out.append)
text = "\n".join(out)
check("list: each rule with its id, who approved when, its pattern, its example, how it reads (by vehicle age) and the result of the script's own check", bad == 0 and "1 learned CD1 reading(s)" in text and "cd1-0001" in text
      and "check: OK" in text and "pattern:   #-# yr for - #-#%; #yr+ - #-#%" in text and "reads as:  New 60 | 1 Yr 60" in text, text)
tampered = path("tampered.json")
doc = rules_store.load(rpv)
doc["rules"][0]["expect"] = "1 2 3 4 5 6 7 8"
rules_store.write(tampered, doc)
out = []
bad = approve.list_rules(gd, tampered, out.append)
check("list: a rule that no longer passes its own check is shown as a PROBLEM, and the number of problems is returned (the command exits 1)", bad == 1 and any("PROBLEM" in x for x in out), out)
out = []
check("list: no rules file = no rules, said plainly", approve.list_rules(gd, path("missing.json"), out.append) == 0 and "0 learned CD1 reading(s)" in out[0], out)
rpi = path("ids.json")
go([GAP_A], ["y"], rpi)
go([GAP_B], ["y"], rpi)
check("ids: rules get cd1-0001, cd1-0002 in the order approved", [r["id"] for r in read_rules(rpi)] == ["cd1-0001", "cd1-0002"])
s_no = Script("n")
lines = []
kept = approve.remove_rule(gd, rpi, "cd1-0002", "person", s_no, lines.append, False)
check("remove: asks first, says what happens, and 'n' removes nothing", kept is False and len(read_rules(rpi)) == 2 and "flagged again" in s_no.prompts[0], s_no.prompts)
check("remove: end of input removes nothing either", approve.remove_rule(gd, rpi, "cd1-0002", "person", Script(), lines.append, False) is False and len(read_rules(rpi)) == 2)
check("remove: an unknown id stops with a message", "no rule cd1-0099" in (stop_of(approve.remove_rule, gd, rpi, "cd1-0099", "person", Script("y"), lines.append, False) or ""))
check("remove: 'y' removes the rule, appends a 'removed' event with the reading's code", approve.remove_rule(gd, rpi, "cd1-0002", "person", Script("y"), lines.append, False) is True and [r["id"] for r in read_rules(rpi)] == ["cd1-0001"]
      and approve.read_history(rpi)[-1]["event"] == "removed" and approve.read_history(rpi)[-1]["id"] == "cd1-0002" and approve.read_history(rpi)[-1]["code"], approve.read_history(rpi)[-1])
rpo = path("order.json")
go([GAP_A], ["y"], rpo)
real_remove = rules_store.remove
rules_store.remove = lambda *a, **k: (_ for _ in ()).throw(RuntimeError("the machine stopped here"))
try:
    try:
        approve.remove_rule(gd, rpo, "cd1-0001", "person", Script(), lambda *_: None, True)
    except RuntimeError:
        pass
finally:
    rules_store.remove = real_remove
check("remove: the history event is written BEFORE the file changes - a crash in between leaves the rule in place and only retires its id early (an id is never reused, whatever happens)",
      [r["id"] for r in read_rules(rpo)] == ["cd1-0001"] and approve.read_history(rpo)[-1]["event"] == "removed" and approve.read_history(rpo)[-1]["id"] == "cd1-0001")
go([GAP_C], ["y"], rpi)
check("ids: an id is never used twice - after cd1-0002 was removed the next rule is cd1-0003", [r["id"] for r in read_rules(rpi)] == ["cd1-0001", "cd1-0003"], [r["id"] for r in read_rules(rpi)])
res_b, _, s_b = go([GAP_B], [], rpi)
check("remove: the reading of a removed rule is not offered again (removing is a 'no'); --again offers it", s_b.prompts == [] and len(res_b["unread"]) == 1 and len(go([GAP_B], ["n"], rpi, again=True)[2].prompts) == 1)
doc0 = {"format": rules_store.FORMAT, "rules": [{"id": "cd1-0001"}, {"id": "cd1-0002"}]}
check("rules_store: next_id never returns an id of the file or of the retired list", rules_store.next_id(doc0) == "cd1-0003" and rules_store.next_id(doc0, ["cd1-0007"]) == "cd1-0008" and rules_store.next_id({"rules": []}, []) == "cd1-0001")
sp = path("store.json")
rules_store.add(sp, rule1)
removed = rules_store.remove(sp, "cd1-0001")
check("rules_store: remove returns the rule and writes the file without it (still a valid, canonical file)",
      removed["id"] == "cd1-0001" and rules_store.load(sp)["rules"] == [] and open(sp, encoding="utf-8").read() == rules_store.dumps({"format": rules_store.FORMAT, "rules": []}))
try:
    rules_store.remove(sp, "cd1-0001")
    missing = ""
except ValueError as e:
    missing = str(e)
check("rules_store: removing a rule that is not there raises ValueError", "there is no rule cd1-0001" in missing, missing)
hp = approve.history_path(path("hist_bad.json"))
open(hp, "w").write("this is not json\n")
msg = stop_of(approve.read_history, path("hist_bad.json"))
check("history: a line that is not JSON stops with the file and line named", msg and "line 1" in msg, msg)
open(hp, "w").write("[1, 2]\n")
check("history: a line that is JSON but not an object stops the same way", "not a JSON object" in (stop_of(approve.read_history, path("hist_bad.json")) or ""))
tata_text = GAP_A + ", TATA age 0 - 50%"
grp_, _ = approve.plan(gd, items(GAP_A, tata_text, rows={GAP_A: 7, tata_text: 5}), path("merge.json"), False)
check("plan: two cell texts that are the same wording for the grammar (one has a TATA clause) are ONE wording, and their grid rows add up", len(grp_) == 1 and len(grp_[0]["items"]) == 1 and grp_[0]["items"][0]["grid_rows"] == 12, grp_)
hand = path("hand_edited.json")
open(hand, "w", encoding="utf-8").write('{"format":"learned_readings.v1","rules":[\n{"id":"cd1-0001"}\n]}\n')
out = []
check("list: a rule somebody edited by hand (fields missing) is shown as a PROBLEM, not a crash", approve.list_rules(gd, hand, out.append) == 1 and any("PROBLEM" in x for x in out), out)
check("remove: ... and it can be removed", approve.remove_rule(gd, hand, "cd1-0001", "person", Script(), lambda *_: None, True) is True and read_rules(hand) == [])

# ================================================================ 10. end to end through the converter: unread -> review workbook -> approval -> read
F, T = dt.date(2026, 11, 1), dt.date(2030, 3, 31)
quiet = lambda *a, **k: None
HEAD = ["Cluster segment", "Segment", "Body Type", "RTO Cluster", "State", "Make / Variant", "CD1 (OD-disc)"] + ["New", "1 Yr", "2 Yr", "3 Yr", "4 Yr", "5 Yr", "6-10 Yr", "11+ Yr"] * 2
mod.MISSING_TABLES = "skip"


def book(cd1_texts):
    rows = [("CV HCV", "GCV4 12 to 20T", "Dumper/Tipper", f"BAD GJ {i}", "Gujarat", "All", x) + (0.25,) * 8 + (0.3,) * 8 for i, x in enumerate(cd1_texts)]
    return mod.Book([mod.Sheet("LATEST CV COMBINED GRID", [[], ["", "", "", "", "", "", "", "COMPREHENSIVE"], ["", "", "", "", "", "", "", "CD2"], HEAD] + [list(r) for r in rows]),
                     mod.Sheet("CV Remarks", [["REMARKS FOR SCHOOL BUS"], ["Note:"], ["REMARKS FOR HCV"], ["Note: Volvo, Scania to block. \nOnly for Non-Dumper/Tipper: Diamler, Bharat Benz and Mahindra to operate at 70% CD1"]]),
                     mod.Sheet("Hidden old grid", [["x"]], visible=False)])


def run(b):
    mod.reset_run_lists()
    mod.cd1_rules_reset()
    return mod.build(None, F, T, quiet, mod.Asker(interactive=False), book=b)


def env(**kw):
    for k in ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE"):
        os.environ.pop(k, None)
    os.environ.update({k: v for k, v in kw.items() if v is not None})


def caps(df):
    d = df[(df["product"] == "GCV 4W") & (df.sub_product == "1+1")]
    return d, sorted(set(d.tariff_max))


saved_env = {k: os.environ.get(k) for k in ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE")}
try:
    env(GRID_LEARNED_READINGS="off")
    df0, _ = run(book([GAP_A, GAP_B]))
    d0, _ = caps(df0)
    mod.collect_gaps(df0)                                                  # the review sheets are registered here, as before the workbook is written
    unread = mod.EXTRA_SHEETS.get("CD1 unread")
    check("end to end: with no rule the converter flags both wordings and lists them, with their payout cells, in the review sheet 'CD1 unread'",
          unread is not None and set(unread.text) == {GAP_A, GAP_B} and d0.remarks.str.contains("not a discount text").all() and (unread.payout_cells.str.count(r"\|") == 7).all(), unread)
    wb_e2e = path("GODIGIT_REVIEW_e2e.xlsx")
    with pd.ExcelWriter(wb_e2e, engine="openpyxl") as xw:
        pd.DataFrame([("Rows", "x")], columns=["item", "value"]).to_excel(xw, sheet_name="Summary", index=False)
        unread.to_excel(xw, sheet_name="CD1 unread", index=False)
    rp_e2e = path("e2e_rules.json")
    lines = []
    resE = approve.review(gd, [approve.prepare(gd, e) for e in approve.read_source(wb_e2e, [])[0]], rp_e2e, Script("y", "y"), lines.append, source="GODIGIT_REVIEW_e2e.xlsx")
    rE = read_rules(rp_e2e)
    check("end to end: the person approves both patterns from the review workbook; the readings were checked WITH the row's own payout cells (the wording without a 'New' / '1 Yr' group shows 'no limit named')",
          resE["approved"] == ["cd1-0001", "cd1-0002"] and any("100 (no limit named)" in x for x in lines) and all(r["provenance"]["grid_rows_seen"] == 1 for r in rE), lines[-12:])
    env(GRID_LEARNED_READINGS_FILE=rp_e2e)
    df1, _ = run(book([GAP_A, GAP_B, GAP_A2]))
    d1, c1 = caps(df1)
    mod.collect_gaps(df1)
    learned = mod.EXTRA_SHEETS.get("CD1 learned readings")
    check("end to end: the next run READS them - the caps are the texts' own numbers (60 / 90, and 70 / 85 for the same pattern with other numbers), nothing is listed as unread, and the review sheet "
          "'CD1 learned readings' names the rule that read each wording",
          not d1.remarks.str.contains("not a discount text").any() and {60.01, 90.01, 70.01, 85.01, 75.01} <= set(c1) and "CD1 unread" not in mod.EXTRA_SHEETS and learned is not None
          and set(learned.text) == {GAP_A, GAP_B, GAP_A2} and set(learned.rule) == {"cd1-0001", "cd1-0002"}, (c1, learned))
    env(GRID_LEARNED_READINGS="off")
    df2, _ = run(book([GAP_A, GAP_B, GAP_A2]))
    check("end to end: switching the layer off (GRID_LEARNED_READINGS=off) gives the flagged run again - nothing is baked into the script", caps(df2)[0].remarks.str.contains("not a discount text").all())
finally:
    for k, v in saved_env.items():
        os.environ.pop(k, None)
        if v is not None:
            os.environ[k] = v

# ================================================================ 11. the command line (a real process)
script_path = os.path.join(TOOLS, "approve.py")


def cli(*args, stdin=None):
    feed = dict(input=stdin) if stdin is not None else dict(stdin=subprocess.DEVNULL)           # never the test's own stdin: a tool that asks gets the end of input at once and cannot make the suite wait
    p = subprocess.run([sys.executable, "-I", "-u", script_path, *args], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=ROOT, timeout=120, **feed)
    return p.returncode, p.stdout, p.stderr


rc, so, se = cli("--help")
check("cli: --help names the four commands", rc == 0 and all(w in so for w in ("review", "apply", "list", "remove")), so[:200])
cli_rules = path("cli_rules.json")
rc, so, se = cli("list", "--rules", cli_rules)
check("cli: 'list' on a missing file says there are no rules and exits 0", rc == 0 and "0 learned CD1 reading(s)" in so, (rc, so, se))
rc, so, se = cli("review", "--text", GAP_A, "--dry-run", "--rules", cli_rules)
check("cli: 'review --dry-run' prints the proposal with its code and writes nothing", rc == 0 and ra["code"] in so and "Dry run:" in so and not os.path.exists(cli_rules), (rc, so[-400:], se))
rc, so, se = cli("apply", "--text", GAP_A, "--approve", "deadbeef", "--rules", cli_rules)
check("cli: an unknown code is 'STOPPED - ...' on stderr, exit code 2, nothing written", rc == 2 and se.startswith("STOPPED - no reading with the code deadbeef") and not os.path.exists(cli_rules), (rc, se))
rc, so, se = cli("review", "--rules", cli_rules)
check("cli: no source at all is 'STOPPED - name a source', exit code 2", rc == 2 and "STOPPED - name a source" in se, (rc, se))
rc, so, se = cli("review", "--text", GAP_A, "--rules", cli_rules, "--by", "Asha", stdin="y\n")
check("cli: an answer from a pipe is echoed, 'y' saves the rule (exit 0, the file is a valid rules file with the approver's name)",
      rc == 0 and "> y" in so and "Saved as rule cd1-0001" in so and read_rules(cli_rules)[0]["provenance"]["approved_by"] == "Asha", (rc, so[-500:], se))
rc, so, se = cli("list", "--rules", cli_rules)
check("cli: 'list' then shows the rule and exits 0", rc == 0 and "cd1-0001" in so and "check: OK" in so, (rc, so))
rc, so, se = cli("remove", "cd1-0001", "--rules", cli_rules, "--yes")
check("cli: 'remove --yes' removes it", rc == 0 and "Removed rule cd1-0001" in so and read_rules(cli_rules) == [], (rc, so, se))

# ================================================================ 11b. what the independent review found (25 Nov 2026): a difference two equal numbers hide, files that are not what they should be, a history that cannot be written
import stat
import time

HIDDEN = "0-1yr for: 70%, 2-5yr 6yr+ for: 70%"             # two groupings of the ages pass every check and give the SAME limits for these numbers ...
HIDDEN_SIB = "0-1yr for: 70%, 2-5yr 6yr+ for: 80%"        # ... but not for another wording of the same pattern
FILLER_RANGE = "0-40% for for age 6+ years , 0-70% for age 0-5 years"      # fifteen ways to cut it into phrases, one grouping


def learned_show(rules_path, text):
    """what the converter's own loader makes of a wording under this rules file (the eight limits as the tables write them), None when no rule reads it"""
    keys = ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE")
    saved = {k: os.environ.get(k) for k in keys}
    try:
        os.environ.pop("GRID_LEARNED_READINGS", None)
        os.environ["GRID_LEARNED_READINGS_FILE"] = rules_path
        gd.cd1_rules_reset()
        slots = gd.cd1_learned_slots(gd.norm(text))
        return common.show(gd, slots) if slots else None
    finally:
        for k, v in saved.items():
            os.environ.pop(k, None)
            if v is not None:
                os.environ[k] = v
        gd.cd1_rules_reset()
        gd.CD1_LEARNED.clear()


hid, hid_sib = items(HIDDEN)[0], items(HIDDEN_SIB)[0]
check("hidden: the fixtures are what the checks below assume - the grammar refuses both, they are one pattern, the baseline reads the first as ONE outcome and finds two readings of the second",
      gd.cd1_read(HIDDEN) is None and gd.cd1_read(HIDDEN_SIB) is None and hid["shape"] == hid_sib["shape"] and baseline_cd1.solve(gd, HIDDEN)["status"] == "read" and len(baseline_cd1.all_readings(gd, HIDDEN_SIB)[0]) == 2)
res_h = approve.classify(gd, hid, {}, set(), False)
first_group_ages = sorted(len(r["proposal"]["groups"][0]["ages"]) for r in res_h["readings"])
check("hidden: a wording whose two groupings give the same limits is still AMBIGUOUS for a rule - two readings, same limits, different codes (they would differ for the sibling with other numbers)",
      res_h["kind"] == "ambiguous" and len(res_h["readings"]) == 2 and res_h["readings"][0]["show"] == res_h["readings"][1]["show"] and res_h["readings"][0]["code"] != res_h["readings"][1]["code"] and first_group_ages == [1, 2], res_h)
out = []
approve.show_group(gd, out.append, 1, 1, dict(shape=hid["shape"], items=[hid], rep=hid, readings=res_h["readings"], turned_down=0, kind="ambiguous"), True)
text = "\n".join(out)
check("hidden: the plain-words view says that the readings give the same limits for THIS wording and why the person is asked anyway", "readings 1 and 2 give the same limits for THIS wording" in text and "other numbers" in text and "choose the grouping the insurer means" in text, text)
one_age, two_ages = [r for r in res_h["readings"] if len(r["proposal"]["groups"][0]["ages"]) == 1][0], [r for r in res_h["readings"] if len(r["proposal"]["groups"][0]["ages"]) == 2][0]
for label, reading, expect_sib in (("the first group has one age phrase", one_age, "70 70 80 80 80 80 80 80"), ("the first group has two age phrases", two_ages, "70 70 70 70 70 70 80 80")):
    rp_h = path(f"hidden_{len(reading['proposal']['groups'][0]['ages'])}.json")
    approve.apply(gd, items(HIDDEN), rp_h, [reading["code"]], [], lambda *_: None)
    check(f"hidden: the person's choice ({label}) is what the converter then does with the sibling wording of the pattern", learned_show(rp_h, HIDDEN_SIB) == expect_sib and learned_show(rp_h, HIDDEN) == reading["show"], learned_show(rp_h, HIDDEN_SIB))
res_f = approve.classify(gd, items(FILLER_RANGE)[0], {}, set(), False)
check("hidden: proposals that differ only in filler words or in how a range is cut into phrases are ONE reading - and the one kept has the fewest phrases (one range phrase per group)",
      gd.cd1_read(FILLER_RANGE) is None and res_f["kind"] == "read" and len(res_f["readings"]) == 1 and all(len(g["ages"]) == 1 for g in res_f["readings"][0]["proposal"]["groups"]), res_f)
check("hidden: baseline_cd1.all_readings (what ONE text is read as) is unchanged by the structure view - keyed by the limits, first proposal found",
      len(baseline_cd1.all_readings(gd, FILLER_RANGE)[0]) == 1 and len(baseline_cd1.all_readings(gd, AMBIG)[0]) == 2)
MANY_CUTS = "0-40% for age 0-2 years , 0-70% for age 3-5 years , 0-80% for age 6-8 years"        # 295 ways to cut it into phrases, one grouping
with open(common.BENCH, encoding="utf-8") as fh:
    bench_texts = [g["text"] for g in json.load(fh)["gold"]] + [FILLER_RANGE, MANY_CUTS]


def kept_the_fewest(text):
    """for every reading (limits + grouping) the proposal kept is the one with the fewest phrases of all the proposals that make that reading"""
    valid, _, _ = baseline_cd1.valid_proposals(gd, text)
    t, toks = gd.cd1_tokens(text) if valid else (None, None)
    fewest = {}
    for show, _, prop in valid:
        key = (show, baseline_cd1.grouping_signature(gd, t, toks, prop))
        fewest[key] = min(fewest.get(key, 10 ** 6), baseline_cd1.phrase_count(prop))
    kept = baseline_cd1.all_structures(gd, text)[0]
    return len(kept) == len(fewest) and all(baseline_cd1.phrase_count(s["proposal"]) == fewest[(s["show"], baseline_cd1.grouping_signature(gd, t, toks, s["proposal"]))] for s in kept)


not_fewest = [x for x in bench_texts if not kept_the_fewest(x)]
check("hidden: for EVERY reading the proposal kept is the one with the fewest phrases (all hand-checked wordings and a wording with 295 cuts), so a stored rule never keeps an odd cut of a range",
      len(bench_texts) > 170 and not not_fewest and len(baseline_cd1.all_structures(gd, MANY_CUTS)[0]) < len(baseline_cd1.valid_proposals(gd, MANY_CUTS)[0]) // 10, not_fewest[:3])
real_valid = baseline_cd1.valid_proposals
cuts_found = real_valid(gd, FILLER_RANGE)[0]
fewest_of_all = min(baseline_cd1.phrase_count(p) for _, _, p in cuts_found)
for label, ordered in (("the coarsest cut found first", sorted(cuts_found, key=lambda v: baseline_cd1.phrase_count(v[2]))), ("the finest cut found first", sorted(cuts_found, key=lambda v: -baseline_cd1.phrase_count(v[2])))):
    baseline_cd1.valid_proposals = lambda gd_, text_, cells_=None, _o=ordered: (_o, "", False)
    try:
        kept_cut = baseline_cd1.all_structures(gd, FILLER_RANGE)[0]
    finally:
        baseline_cd1.valid_proposals = real_valid
    check(f"hidden: the proposal kept is the one with the fewest phrases whatever order the cuts were found in ({label})", len(kept_cut) == 1 and baseline_cd1.phrase_count(kept_cut[0]["proposal"]) == fewest_of_all and len({baseline_cd1.phrase_count(p) for _, _, p in cuts_found}) > 1,
          (len(kept_cut), fewest_of_all))
LONG = "; ".join(f"{i % 5}-{i % 5 + 1}yr for: {60 + i % 30}%" for i in range(80))
t0 = time.time()
res_l = approve.classify(gd, items(LONG)[0], {}, set(), False)
check("long: a wording of hundreds of pieces is refused at once with a reason a person can read (the enumeration would take minutes), and so is its baseline answer",
      res_l["kind"] == "refused" and "too long" in res_l["why"] and baseline_cd1.solve(gd, LONG)["status"] == "refused" and time.time() - t0 < 5, (res_l, time.time() - t0))

# a rules file that is not what this tool writes: a message that names the file, never a traceback, and the file is never touched
good_doc = '{"format":"learned_readings.v1","rules":[]}'
malformed = {
    "an array": b"[]", "no list of rules": b'{"format":"learned_readings.v1"}', "rules that are not a list": b'{"format":"learned_readings.v1","rules":{}}',
    "a rule that is a number": b'{"format":"learned_readings.v1","rules":[1]}', "an empty file": b"", "a byte-order mark": b"\xef\xbb\xbf" + good_doc.encode(),
    "bytes that are not UTF-8": b'{"format":"learned_readings.v1","rules":[]}\x96',
}
bad_msgs = {}
for label, content in malformed.items():
    mp = path("malformed_" + re.sub(r"\W+", "_", label) + ".json")
    with open(mp, "wb") as fh:
        fh.write(content)
    msgs = {name: stop_of(fn, *args) for name, fn, args in (("list", approve.list_rules, (gd, mp, lambda *_: None)), ("review", approve.plan, (gd, items(GAP_A), mp, False)),
                                                           ("remove", approve.remove_rule, (gd, mp, "cd1-0001", "person", Script(), lambda *_: None, True)), ("approve", approve.apply, (gd, items(GAP_A), mp, ["x"], [])))}
    bad_msgs[label] = (msgs, open(mp, "rb").read() == content)
check("malformed rules file: list / review / remove / apply each stop with a message that names the file (an array, no list of rules, rules that are not a list, a rule that is a number, an empty file, a byte-order mark, bytes that are not UTF-8) and leave it as it was",
      all(m and "UNEXPECTED" not in m and "malformed_" in m and "cannot be used" in m for msgs, _ in bad_msgs.values() for k, m in msgs.items() if k != "approve") and all(same for _, same in bad_msgs.values()),
      {k: v for k, v in bad_msgs.items() if not all(m and "UNEXPECTED" not in m for m in v[0].values())})
dir_path = path("a_folder.json")
os.makedirs(dir_path, exist_ok=True)
msg = stop_of(approve.list_rules, gd, dir_path, lambda *_: None)
check("malformed rules file: a folder where the file should be is a message too", msg and "UNEXPECTED" not in msg and "cannot be used" in msg, msg)
rc, so, se = cli("list", "--rules", path("malformed_a_byte_order_mark.json"))
rc2, so2, se2 = cli("review", "--text", GAP_A, "--rules", path("malformed_an_array.json"), "--dry-run")
rc3, so3, se3 = cli("remove", "cd1-0001", "--rules", dir_path, "--yes")
check("cli: a rules file that is not one is 'STOPPED - ...' on stderr and exit code 2 for list, review and remove - no traceback", all(r == 2 for r in (rc, rc2, rc3)) and all(s.startswith("STOPPED - ") and "Traceback" not in s for s in (se, se2, se3)), (se, se2, se3))

# files the tool cannot write: nothing half-done, nothing left behind, and a rule never exists without its history line
ro = path("readonly_rules.json")
go([GAP_A], ["y"], ro)
ro_bytes, ro_hist = open(ro, "rb").read(), approve.read_history(ro)
os.chmod(ro, stat.S_IREAD)
try:
    writable = os.access(ro, os.W_OK)
    msg_ro = stop_of(approve.approve_reading, gd, ro, items(GAP_B)[0], approve.readings_for(gd, items(GAP_B)[0])[0][0], 1, "person", "interactive", "typed")
finally:
    os.chmod(ro, stat.S_IWRITE)
check("read-only rules file: the approval stops with a message, the file is as it was, no temporary file is left beside it and nothing is added to the history",
      (writable and os.name != "nt") or (msg_ro and "cannot be written" in msg_ro and "nothing was saved" in msg_ro and open(ro, "rb").read() == ro_bytes and not os.path.exists(ro + ".tmp") and approve.read_history(ro) == ro_hist), (msg_ro, os.listdir(tmp)))
rh = path("readonly_history.json")
go([GAP_A], ["y"], rh)
rh_bytes, hp_ = open(rh, "rb").read(), approve.history_path(rh)
hist_bytes = open(hp_, "rb").read()
os.chmod(hp_, stat.S_IREAD)
try:
    writable = os.access(hp_, os.W_OK)
    reading_b = approve.readings_for(gd, items(GAP_B)[0])[0][0]
    msg_rh = stop_of(approve.approve_reading, gd, rh, items(GAP_B)[0], reading_b, 1, "person", "interactive", "typed")
    msg_rj = stop_of(approve.reject_reading, rh, items(GAP_B)[0], reading_b, "person", "typed")
finally:
    os.chmod(hp_, stat.S_IWRITE)
check("history that cannot be written: the approval stops, the new rule is NOT kept (the rules file is back byte for byte) and a rejection stops with a message - a rule never exists without its history line",
      (writable and os.name != "nt") or (msg_rh and "history file" in msg_rh and "was not kept" in msg_rh and open(rh, "rb").read() == rh_bytes and open(hp_, "rb").read() == hist_bytes and msg_rj and "history file" in msg_rj), (msg_rh, msg_rj))

# the sources: texts the way the person has them
cp = path("cp1252_wordings.txt")
with open(cp, "wb") as fh:
    fh.write("0-2 yr for – 0-60%; 3yr+ – 0-90%\n".encode("cp1252"))
u16 = path("utf16_wordings.txt")
with open(u16, "wb") as fh:
    fh.write((GAP_A + "\n").encode("utf-16"))
m_cp, m_u16 = stop_of(approve.read_textfile, cp), stop_of(approve.read_textfile, u16)
check("text file: one that is not UTF-8 (Windows-1252 as Excel / Notepad write it, UTF-16) stops with a message that says what to do - never a traceback, never a guess at the encoding",
      m_cp and "not UTF-8" in m_cp and "UNEXPECTED" not in m_cp and m_u16 and "not UTF-8" in m_u16 and "UNEXPECTED" not in m_u16, (m_cp, m_u16))
ff = path("formfeed.txt")
with open(ff, "w", encoding="utf-8", newline="") as fh:
    fh.write("0-2 yr for - 0-60%\x0c; 3yr+ - 0-90%\n# a comment\n\n" + GAP_B + "\r\n")
ff_entries, _ = approve.read_textfile(ff)
check("text file: a form feed or a line separator INSIDE a wording does not cut it in two (only a line break ends a wording), comments and blank lines are skipped, a Windows line ending is fine",
      len(ff_entries) == 2 and ff_entries[1]["raw"] == GAP_B and ff_entries[0]["raw"].startswith("0-2 yr for - 0-60%") and "3yr+ - 0-90%" in ff_entries[0]["raw"], ff_entries)
na_book = path("na_texts.xlsx")
with pd.ExcelWriter(na_book) as xw:
    pd.DataFrame([("N/A", 1, ""), ("None", 2, ""), ("NA", 3, ""), ("null", 4, ""), (GAP_A, 5, "")], columns=["text", "grid_rows", "payout_cells"]).to_excel(xw, sheet_name="CD1 unread", index=False)
na_entries, _ = approve.read_workbook(na_book)
check("workbook: a cell that says N/A, None, NA or null is a TEXT the converter left unread - it is listed, never dropped as an empty cell", [e["raw"] for e in na_entries] == ["N/A", "None", "NA", "null", GAP_A], [e["raw"] for e in na_entries])
rc, so, se = cli("review", na_book, "--dry-run", "--rules", path("na_rules.json"))
check("cli: those four are listed as STILL UNREAD in the summary, the real wording is proposed, and stderr is empty (no library warning)",
      rc == 0 and all(f"STILL UNREAD  {w!r}" in so for w in ("N/A", "None", "NA", "null")) and "[1 of 1]" in so and se.strip() == "", (rc, so[-600:], se))
real_read_source = approve.read_source
approve.read_source = lambda *a, **k: (_ for _ in ()).throw(PermissionError("the disk said no"))
err = io.StringIO()
try:
    with contextlib.redirect_stderr(err):
        rc_net = approve.main(["review", "--text", GAP_A, "--dry-run", "--rules", path("net_rules.json")], out=lambda *_: None)
except Exception as e:                                               # without the net the check below fails by its own name instead of the suite crashing
    rc_net = f"UNEXPECTED {type(e).__name__}: {e}"
finally:
    approve.read_source = real_read_source
check("main: a file problem nothing named (permission, disk) is 'STOPPED - ...' and exit code 2 - the last safety net, never a traceback", rc_net == 2 and err.getvalue().startswith("STOPPED - a file could not be read or written: the disk said no"), (rc_net, err.getvalue()))

# ================================================================ 12. what this tool is not
src = open(script_path, encoding="utf-8").read()
check("hygiene: the command imports no network library and no model library", not re.search(r"^\s*(?:import|from)\s+(socket|urllib|http|requests|httpx|aiohttp|transformers|torch|llama_cpp|ollama|openai|anthropic|llm_server|llm_proposer|fetch)\b", src, re.M))
conv = open(os.path.join(ROOT, "godigit_agency_to_config.py"), encoding="utf-8").read()
check("hygiene: the Go Digit script does not import the approval command (it only reads the rules file it writes)", not re.search(r"^\s*(?:import|from)\s+(approve|rules_store|baseline_cd1)\b", conv, re.M))
check("hygiene: nothing is written without a person: the only callers of approve_reading are the conversation (an explicit answer) and apply (explicit codes)",
      len(re.findall(r"\bapprove_reading\(", src)) == 3 and src.count("approve_reading(gd, rules_path, grp[\"rep\"], reading") == 2)

shutil.rmtree(tmp, ignore_errors=True)
passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
