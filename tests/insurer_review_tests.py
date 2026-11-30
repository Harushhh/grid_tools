"""Checks of the deterministic core of the insurer review flows (tools/insurer_review): the diff of a generated CSV against the user's manually verified CSV, its clusters and flag fates, the gate after a
fix, the rebuild, the code lint, and the nine insurer profiles.  No model, no agent: these are the steps the flows run as commands, so they must be exact.

  * the key parts joined equal the shared key_of; the counts the converters' own --ref comparison gives (diff_against_reference) are reproduced exactly on synthetic data AND on the real pairs of the repository;
  * a hand edit of ONE key column pairs up (not "N removed + N new"); systematic renames are one cluster; one-sided rows, duplicates, unequal groups, normalised makes / dates / numbers;
  * the fate of every flagged note; the gate after a fix (accepted differences only); strict equality for the rebuild check;
  * the rebuild through a profile's tested recipe reproduces a regression output byte for byte; the code lint flags every positional read it should and nothing it should not;
  * every converter script is covered by exactly one profile and every profile validates.
Run:  .venv\\Scripts\\python.exe tests\\insurer_review_tests.py"""
import json
import os
import subprocess
import sys
import tempfile

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "tools", "insurer_review"))
import helpers  # noqa: E402
import code_lint  # noqa: E402
import make_profiles  # noqa: E402
import profile_schema as ps  # noqa: E402
import review_lib as rl  # noqa: E402

mod = helpers.load_script("godigit_agency_to_config.py")
results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def base_row(**kw):
    r = {c: "" for c in mod.OUTPUT_COLUMNS}
    r.update(id="1", insurance_company="X GENERAL", insurer_vertical="V", product="GCV 4W", sub_product="1+1", policy_type="Renew", fuel_type="Diesel", make_model_class="NA",
             new_vehicle_makes="GCV_4W_ALL", new_rto_list="Delhi", vehicle_age_min="0", vehicle_age_max="99", cc_min="0", cc_max="99999", sc_min="0", sc_max="99", pi_od_rate="0", pi_tp_rate="0",
             pi_net_rate="20", pi_type="On Net", tariff_min="0", tariff_max="100.01", is_ncb="NA", is_cpa="NA", is_zd="NA", from_date="01/11/2026", to_date="31/03/2030", po_net_rate="13", remarks="")
    r.update(kw)
    return r


def frame(rows):
    return pd.DataFrame(rows, columns=mod.OUTPUT_COLUMNS)


def regions(n, **kw):
    """n rows that differ in the region AND in the first age (as real rows do): so a hand edit of the region has ONE counterpart and pairs up without a guess"""
    return [base_row(new_rto_list=f"R{i}", id=str(i), vehicle_age_min=str(i), **kw) for i in range(n)]


def kinds(rep):
    return sorted({(c["kind"], c["column"]) for c in rep["clusters"]})


# ================================================================ 1. the key
G = frame(regions(6) + [base_row(new_vehicle_makes="Tata,Ashok", new_rto_list="West UP", vehicle_age_min="1.5", add_tnc="CONTRACT CARRIAGE - TRANSPORTER")])
parts = rl.key_parts(G, mod)
check("key_parts joined equal the shared key_of (so the relaxed keys are built on the project's own normalisation)", (rl.join_parts(parts, list(mod.KEY_COLUMNS)) == mod.key_of(G)).all())
G2 = frame([base_row(new_vehicle_makes="ASHOK,tata", new_rto_list="WEST UP", vehicle_age_min="1.50", add_tnc="CONTRACT CARRIAGE – TRANSPORTER")])
check("makes and RTO lists in another order / case, numbers to 4 decimals, an en dash in add_tnc: the same key", mod.key_of(G2)[0] == mod.key_of(G.iloc[[6]].reset_index(drop=True))[0])

# ================================================================ 2. the diff
V = frame(regions(6))
rep = rl.diff(frame(regions(6)), V, mod)
check("identical files: no difference, no cluster", rep["summary"]["identical_rows"] == 6 and not rep["clusters"] and not rep["rows"], rep["summary"])
g = regions(6)
v = regions(6)
v[2]["pi_net_rate"] = "22.5"
v[3]["pi_net_rate"] = "22.5"
rep = rl.diff(frame(g), frame(v), mod)
c = rep["clusters"][0]
check("same key, other payin: one cluster 'differs by +2.5' with both rows, nothing else", len(rep["clusters"]) == 1 and c["kind"] == "value_change" and c["column"] == "pi_net_rate" and c["count"] == 2 and "+2.5" in c["label"], rep["clusters"])
check("... the project's own count agrees: 0 new, 0 removed, 2 changed", rep["summary"]["legacy_equivalent"] == dict(new=0, removed=0, changed=2), rep["summary"]["legacy_equivalent"])
v = regions(6)
v[1]["new_rto_list"] = "R1_ex_Mumbai"
v[4]["new_rto_list"] = "R4_ex_Mumbai"
rep = rl.diff(frame(regions(6)), frame(v), mod)
check("a hand edit of ONE key column pairs up as 'N rows changed new_rto_list' (not 2 removed + 2 new); the old count would have said 2 new / 2 removed",
      rep["summary"]["key_edited_pairs"] == 2 and rep["summary"]["only_generated"] == 0 and rep["summary"]["only_verified"] == 0 and rep["summary"]["legacy_equivalent"]["new"] == 2 and rep["summary"]["legacy_equivalent"]["removed"] == 2
      and all(c["kind"] == "key_edit" and c["column"] == "new_rto_list" for c in rep["clusters"]), (rep["summary"], kinds(rep)))
v = [dict(r, new_rto_list="PRE_" + r["new_rto_list"]) for r in regions(6)]
rep = rl.diff(frame(regions(6)), frame(v), mod)
check("a SYSTEMATIC rename (a prefix on every region) is ONE cluster, with the prefix named", len(rep["clusters"]) == 1 and rep["clusters"][0]["count"] == 6 and "prefix 'PRE_' added" in rep["clusters"][0]["label"], rep["clusters"][0]["label"])
v = regions(6)
v[2].update(new_rto_list="R2_x", pi_net_rate="30")
rep = rl.diff(frame(regions(6)), frame(v), mod)
check("a row with an edited key AND another value: both are found, the value change says it sits on an edited-key row", {"key_edit", "value_change"} == {c["kind"] for c in rep["clusters"]} and any("edited key" in c["label"] for c in rep["clusters"]), kinds(rep))
v = regions(6) + [base_row(new_rto_list="NEW1", id="9")]
rep = rl.diff(frame(regions(6) + [base_row(new_rto_list="OLD1", fuel_type="Petrol", id="8")]), frame(v), mod)
check("a row that exists only on one side is reported on that side (only_generated / only_verified), never paired with an unrelated row", rep["summary"]["only_generated"] == 1 and rep["summary"]["only_verified"] == 1
      and {c["kind"] for c in rep["clusters"]} == {"only_generated", "only_verified"}, (rep["summary"], kinds(rep)))
dupg = frame(regions(2) + [base_row(new_rto_list="R0", pi_net_rate="21", id="7")])
dupv = frame(regions(2))
rep = rl.diff(dupg, dupv, mod)
check("duplicate keys are aligned in order, the extra row is reported, and the duplicates are counted", rep["summary"]["duplicate_keys"] == dict(generated=1, verified=0) and rep["summary"]["only_generated"] == 1, rep["summary"])
amb_g = frame([base_row(new_rto_list="A", id=str(i)) for i in range(3)])
amb_v = frame([base_row(new_rto_list="B", id="1")])
rep = rl.diff(amb_g, amb_v, mod)
check("unequal groups under a relaxed key (3 rows against 1) are NOT paired by guess: left as one-sided rows and counted as ambiguous", rep["summary"]["key_edited_pairs"] == 0 and rep["summary"]["only_generated"] == 3
      and rep["summary"]["only_verified"] == 1 and rep["summary"]["ambiguous_relaxed_groups"] >= 1, rep["summary"])
og = frame([base_row(new_rto_list="A", id=str(i)) for i in range(2)])
ov = frame([base_row(new_rto_list="B", id=str(i)) for i in range(2)])
rep = rl.diff(og, ov, mod)
check("equal groups of IDENTICAL keys (2 against 2) are paired by file order - and the cluster says so, so nobody takes the pairing for a fact", rep["summary"]["key_edited_pairs"] == 2 and rep["clusters"][0]["ordered_pairs"] == 2
      and "paired by file order" in rl.describe(rep), rep["clusters"])
v = regions(2)
v[0].update(new_vehicle_makes="gcv_4w_all ", from_date="2026-11-01", pi_net_rate="20.0000001", id="999", remarks="whatever")
rep = rl.diff(frame(regions(2)), frame(v), mod)
check("case / spacing of makes, another date format, a number within 1e-6, a different id and different remarks are NOT differences", not rep["clusters"], rep["clusters"])
rep2 = rl.diff(frame(regions(6)), frame([dict(r, pi_net_rate="21") for r in regions(6)]), mod)
rep3 = rl.diff(frame(regions(6)), frame([dict(r, pi_net_rate="21") for r in regions(6)]), mod)
check("the report is deterministic: same input, same cluster ids and the same JSON", json.dumps(rep2["clusters"], sort_keys=True, default=str) == json.dumps(rep3["clusters"], sort_keys=True, default=str) and rep2["clusters"][0]["id"] == rl.cluster_id(rep2["clusters"][0]["signature"]))

# ================================================================ 3. the fate of the flagged notes
flag = lambda t: "Manual Review Required: [" + t + "]"
g = regions(5)
for i in range(5):
    g[i]["remarks"] = flag("Few RTOs 12 declined") if i < 4 else flag("only for TATA")
v = regions(5)
v[1]["pi_net_rate"] = "99"
v[2]["new_rto_list"] = "R2_fixed"
del v[3]                                                  # the user deleted a flagged row
rep = rl.diff(frame(g), frame(v), mod)
f = rep["fate"]
note = next(k for k in f if "Few RTOs" in k)
check("fate of a flagged note (numbers folded): of its 4 rows 1 stayed as written, 1 changed a value, 1 had its key edited, 1 was removed", f[note] == dict(rows=4, same=1, changed=1, key_edited=1, removed=1), f.get(note))
check("... and another note has its own fate (its row stayed)", f[next(k for k in f if "TATA" in k)]["same"] == 1 and rep["summary"]["flagged_rows"] == 5)

# ================================================================ 4. the gate after a fix
g = regions(6)
v = regions(6)
v[0]["pi_net_rate"] = "25"
v[5].update(new_rto_list="THEIRS")
rep = rl.diff(frame(g), frame(v), mod)
accept_one = [dict(id=c["id"], why="their_choice") for c in rep["clusters"] if c["kind"] == "key_edit"]
res = rl.after_fix(frame(g), frame(v), accept_one, mod)
check("after a fix: an accepted difference (their choice) is explained, the value change nobody accepted is UNEXPLAINED and fails the gate", not res["ok"] and len(res["explained"]) == 1 and len(res["unexplained"]) == 1 and res["unexplained"][0]["column"] == "pi_net_rate")
res = rl.after_fix(frame(g), frame(v), [dict(id=c["id"], why="document_wins") for c in rep["clusters"]], mod)
check("... with every cluster accepted the gate passes; a cluster can be accepted by its signature as well as by its id", res["ok"] and rl.after_fix(frame(g), frame(v), [dict(signature=c["signature"], why="other") for c in rep["clusters"]], mod)["ok"])
check("... and a rebuilt file equal to the verified file has nothing left", rl.after_fix(frame(v), frame(v), [], mod)["ok"])

# ================================================================ 5. strict equality, the report files, the command line
tmp = tempfile.mkdtemp()
a, b, c_ = (os.path.join(tmp, n) for n in ("a.csv", "b.csv", "c.csv"))
frame(regions(4)).to_csv(a, index=False)
frame(list(reversed(regions(4)))).to_csv(b, index=False)
frame([dict(r, pi_net_rate="21") if i == 0 else r for i, r in enumerate(regions(4))]).to_csv(c_, index=False)
check("strict equality ignores the ORDER of rows, nothing else", rl.same_files(a, b)["equal"] and not rl.same_files(a, c_)["equal"] and rl.same_files(a, c_)["rows_only_in_a"] == 1)
tool = os.path.join(ROOT, "tools", "insurer_review", "review_tool.py")
run = lambda *args: subprocess.run([sys.executable, "-I", tool, *args], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=ROOT)
p = run("diff", "--generated", a, "--verified", c_, "--out-dir", os.path.join(tmp, "out"))
check("review_tool diff: prints the summary and the clusters, writes report.json and diff_rows.csv", p.returncode == 0 and "1 clusters" in p.stdout and os.path.isfile(os.path.join(tmp, "out", "report.json")) and os.path.isfile(os.path.join(tmp, "out", "diff_rows.csv")), p.stdout[-300:] + p.stderr[-200:])
p = run("same", "--a", a, "--b", c_)
check("review_tool same: exit code 1 when the files differ", p.returncode == 1 and '"equal": false' in p.stdout)
rep = json.load(open(os.path.join(tmp, "out", "report.json"), encoding="utf-8"))
acc = os.path.join(tmp, "acc.json")
json.dump([dict(id=rep["clusters"][0]["id"], why="their_choice")], open(acc, "w"))
check("review_tool after: exit 0 when every cluster left is accepted, exit 1 otherwise", run("after", "--rebuilt", a, "--verified", c_, "--accepted", acc).returncode == 0
      and run("after", "--rebuilt", a, "--verified", c_, "--accepted", os.path.join(tmp, "nope.json")).returncode != 0)
json.dump([dict(id="x", why="because")], open(acc, "w"))
check("review_tool after: an accepted entry with an unknown 'why' is refused, not trusted", run("after", "--rebuilt", a, "--verified", c_, "--accepted", acc).returncode == 1)
p = run("intake", "--generated", a, "--verified", c_)
check("review_tool intake: describes both files (rows, products, dates) and exits 0 for two upload files", p.returncode == 0 and "generated: 4 rows" in p.stdout and "verified: 4 rows" in p.stdout, p.stdout[-300:])
open(os.path.join(tmp, "x.csv"), "w").write("a,b\n1,2\n")
check("review_tool intake: a file that is no upload file is a clear problem, exit 1", run("intake", "--generated", a, "--verified", os.path.join(tmp, "x.csv")).returncode == 1)

# ================================================================ 6. the real pairs of the repository: the counts of the converters' own comparison, reproduced exactly
cases = ps.case_names()
pairs = []
for key in ps.INSURERS:
    prof = json.load(open(os.path.join(ps.PROFILES, key + ".json"), encoding="utf-8")) if os.path.isdir(ps.PROFILES) else None
    if prof and prof["dry_run"]:
        d = prof["dry_run"]
        out = os.path.join(ROOT, "regression", "out", d["case"] + ".csv")
        if os.path.exists(out) and os.path.exists(os.path.join(ROOT, d["verified"])):
            pairs.append((key, d["case"], out, os.path.join(ROOT, d["verified"])))
small = [x for x in pairs if x[1] in ("shriram_nov26", "united_apr26", "shriram_2w_oct26", "icici_pc_tw_nov26", "indusind_oct26")]
for key, case, out, ref in small:
    Gc, Vc = rl.read_csv(out), rl.read_csv(ref)
    num = Gc.copy()
    for col in mod.NUMERIC_COLUMNS:
        num[col] = pd.to_numeric(num[col], errors="coerce").fillna(0.0)
    theirs = mod.diff_against_reference(num, ref, log=lambda *a_, **k: None)
    rep = rl.diff(Gc, Vc, mod)
    mine = rl.legacy_counts(*(lambda g_, v_: (g_.assign(_k=mod.key_of(g_)), v_.assign(_k=mod.key_of(v_))))(mod.to_csv_frame(num), Vc), mod)
    check(f"{case}: the converters' own comparison says new/removed/changed = {theirs}, the ported count says {(mine['new'], mine['removed'], mine['changed'])}", (mine["new"], mine["removed"], mine["changed"]) == tuple(theirs), (mine, theirs))
    check(f"{case}: the diff runs on the real pair ({rep['summary']['generated_rows']:,} / {rep['summary']['verified_rows']:,} rows) and finds {rep['summary']['clusters']} clusters, every one with an id and a count",
          rep["summary"]["clusters"] > 0 and all(x["id"] and x["count"] > 0 for x in rep["clusters"]) and sum(x["count"] for x in rep["clusters"]) == len(rep["rows"]), rep["summary"])
if not small:
    print("note: regression/out is empty - the real-pair checks were skipped (run check_regressions.py first)")

# ================================================================ 7. the rebuild through a profile's tested recipe
rb = os.path.join(tmp, "rb_2w.csv")
ref_out = os.path.join(ROOT, "regression", "out", "shriram_2w_oct26.csv")
if os.path.exists(ref_out):
    p = run("rebuild", "--insurer", "shriram", "--script", "shriram_2w_to_config.py", "--input", "grid=regression/inputs/shriram_2w_oct26.xlsx", "--input", "broker_grid=regression/inputs/shriram_2w_oct26_broker-grid.xlsx",
            "--from-date", "01/10/2026", "--to-date", "31/03/2030", "--ref", "regression/references/shriram_2w_oct26_rates_export.csv", "--answers", "", "--out", rb)
    check("rebuild: the profile's recipe rebuilds the Shriram two-wheeler October output from the grid byte for byte as the regression case wrote it (made with the same --ref)",
          p.returncode == 0 and rl.same_files(rb, ref_out)["equal"], p.stdout[-300:])
    p = run("rebuild", "--insurer", "shriram", "--script", "shriram_2w_to_config.py", "--from-date", "01/10/2026", "--to-date", "31/03/2030", "--out", rb)
    check("rebuild: a required input that is missing STOPS with a clear message (a regression input never leaks in)", p.returncode != 0 and "STOPPED" in (p.stdout + p.stderr), p.stdout[-200:] + p.stderr[-200:])
    p = run("rebuild", "--insurer", "shriram", "--input", "grid=regression/inputs/shriram_2w_oct26.xlsx", "--out", rb)
    check("rebuild: an insurer with two scripts needs --script (no guess)", p.returncode != 0 and "--script" in (p.stdout + p.stderr))
    p = run("rebuild", "--insurer", "shriram", "--script", "shriram_2w_to_config.py", "--input", "gird=x.xlsx", "--out", rb)
    check("rebuild: an input name the script does not take is refused with the names it does take", p.returncode != 0 and "unknown input" in (p.stdout + p.stderr) and "grid" in (p.stdout + p.stderr))

# ================================================================ 8. the code lint
bad = {"cell-address": ('v = ws["B7"].value', "FAIL"), "cell-by-coordinates": ("c = sheet.cell(3, 2)", "FAIL"), "fixed-row-or-column-window": ("for r in ws.iter_rows(min_row=4, values_only=True):", "FAIL"),
       "fixed-sheet-row": ("head = sheet.row(5)", "FAIL"), "column-letters": ('df = pd.read_excel(p, usecols="A:F")', "FAIL"), "positional-table-read": ("df = pd.read_excel(p, header=3)", "WARN"),
       "literal-row-index": ("x = rows[4][2]", "WARN"), "row-number-test": ("if grid_row == 57:", "WARN"), "month-in-rule": ('PREFIX = "LIBERTY_OCT26_"', "WARN"), "year-month-literal": ('d = "2026-11"', "WARN")}
for rule, (line, sev) in bad.items():
    h = code_lint.lint_lines([(1, line)])
    check(f"code lint: '{line}' is flagged {sev} as {rule}", any(x["rule"] == rule and x["severity"] == sev for x in h), h)
fine = ["for r in ws.iter_rows(min_row=1, max_row=hdr, values_only=True):", "rows = [r for r in sheet_rows if r]", "label = norm(row[col_of['payout']])", "hdr = find_header(sheet, ('premium', 'slab'))",
        "x = cells[i]  # the Excel cell A1 is not read here", "if g.cd1 is None:"]
check("code lint: ordinary header-driven code, a comment that mentions a cell and a 'from the top' window are NOT flagged", not code_lint.lint_lines(list(enumerate(fine, 1))), code_lint.lint_lines(list(enumerate(fine, 1))))
old, new = "a = 1\nb = 2\n", "a = 1\nv = ws[\"C9\"]\nb = 2\nc = 3\n"
check("code lint: only the lines a change ADDS are judged (the old code is not)", [n for n, _ in code_lint.added_lines(old, new)] == [2, 4] and len(code_lint.lint_lines(code_lint.added_lines(old, new))) == 1)
check("code lint: this very change set of the project adds no positional read to the Go Digit script (checked against the committed version)", code_lint.main(["--file", "godigit_agency_to_config.py", "--git", "HEAD"]) == 0)

# ================================================================ 9. the profiles
files = sorted(f for f in os.listdir(ps.PROFILES) if f.endswith(".json")) if os.path.isdir(ps.PROFILES) else []
check("there is one profile per insurer (nine)", [f[:-5] for f in files] == sorted(ps.INSURERS), files)
bad_profiles = {f: ps.validate(json.load(open(os.path.join(ps.PROFILES, f), encoding="utf-8"))) for f in files}
check("every profile validates (shape, files, cases, symbols, no cell reference)", all(not v_ for v_ in bad_profiles.values()), {k: v_[:2] for k, v_ in bad_profiles.items() if v_})
owned = [s["file"] for f in files for s in json.load(open(os.path.join(ps.PROFILES, f), encoding="utf-8"))["scripts"]]
used = {c["script"] for c in cases.values()}
check("every converter script of the regression cases is covered by exactly one profile (11 scripts)", sorted(owned) == sorted(used) and len(owned) == len(set(owned)) == 11, (sorted(set(used) ^ set(owned)), len(owned)))
check("the profiles are exactly what make_profiles.py writes from the repository now (nothing was edited by hand, nothing is stale)", make_profiles.main(["--check"]) == 0)
check("every profile points at a historical pair with the user's own export (the dry run of the flow)", all(json.load(open(os.path.join(ps.PROFILES, f), encoding="utf-8"))["dry_run"] for f in files))

# ================================================================ 10. the flows, the command and the documents
import glob  # noqa: E402
import make_flows  # noqa: E402
import re  # noqa: E402

check("the nine per-insurer flows are exactly what make_flows.py writes from the profiles (nothing stale, none edited by hand)", make_flows.main(["--check"]) == 0)
generated = glob.glob(os.path.join(ps.PROFILES, "*.json")) + glob.glob(os.path.join(make_flows.FLOWS, "*-review.js"))
stamps = {p_: os.path.getmtime(p_) for p_ in generated}
codes = [make_profiles.main(["--bogus"]), make_profiles.main(["--help"]), make_flows.main(["--bogus"]), make_flows.main(["-h"])]
check("the generators refuse an option they do not know and write nothing (only no option writes; --check compares)", codes == [2, 0, 2, 0] and stamps == {p_: os.path.getmtime(p_) for p_ in generated}, codes)
sbi_recipe = json.load(open(os.path.join(ps.PROFILES, "sbi.json"), encoding="utf-8"))["scripts"][0]["recipe"]
check("the SBI rebuild passes the premium slabs by name and asks nothing, so a run with other questions cannot swallow an answer",
      sbi_recipe["answers"] == [] and {"--pc-slab", "--cv-slab", "--no-prompt"} <= set(sbi_recipe["args"]), sbi_recipe["args"])
engine = open(os.path.join(ROOT, ".claude", "workflows", "insurer-review-engine.js"), encoding="utf-8").read()
meta_titles = re.findall(r"\{\s*title:\s*'([^']+)'", engine.split("// ----", 1)[0])
called = re.findall(r"phase\('([^']+)'\)", engine)
check("the engine's declared phases are exactly the phases it enters, in order (Intake, Audit, Analyse, Fix, Docs, Verify)", meta_titles == called == ["Intake", "Audit", "Analyse", "Fix", "Docs", "Verify"], (meta_titles, called))
wr = {k: open(os.path.join(ROOT, ".claude", "workflows", k + "-review.js"), encoding="utf-8").read() for k in ps.INSURERS}
check("each flow names its own insurer and hands over to the shared engine", all(f"insurer: '{k}'" in t and "workflow('insurer-review-engine'" in t and f"name: '{k}-review'" in t for k, t in wr.items()))
for needle, why in (("mode: 'audit'" if False else "MODE === 'audit'", "audit mode is read-only and returns before the Fix stage"), ("needs.length", "the decisions only a person can make stop the fix"),
                    ("rebuild_equals_generated", "an audit never runs against a generated file that the script does not give now"), ("verify:", "verification runs as checks of its own"),
                    ("lint-code", "the code lint is part of the fix and of the verification"), ("never bless", "no flow blesses a baseline"), ("document", "the document-wins rule is in the prompts")):
    check(f"engine: {why}", needle in engine, needle)
check("engine: the flow cannot be started without an insurer, a verified CSV and a generated CSV (it throws, it does not guess)", engine.count("throw new Error(") >= 3)
node = subprocess.run(["node", "--version"], capture_output=True, text=True).returncode == 0 if os.system("node --version >NUL 2>&1") == 0 else False
if node:
    bad_js = []
    for f in sorted(glob.glob(os.path.join(ROOT, ".claude", "workflows", "*.js"))):
        body = re.sub(r"^export const meta = \{.*?^\}\n", "const meta = {};\n", open(f, encoding="utf-8").read(), flags=re.S | re.M)
        p_ = os.path.join(tmp, os.path.basename(f) + ".cjs")
        open(p_, "w", encoding="utf-8").write("(async function (args, agent, parallel, pipeline, phase, log, workflow, budget) {\n" + body + "\n})\n")
        if subprocess.run(["node", "--check", p_], capture_output=True, text=True).returncode:
            bad_js.append(os.path.basename(f))
    check("the engine and the nine flows are valid JavaScript (wrapped as the Workflow tool runs a script)", not bad_js, bad_js)
else:
    print("note: node is not available - the JavaScript syntax check was skipped")
cmd_text = open(os.path.join(ROOT, ".claude", "commands", "review-insurer.md"), encoding="utf-8").read()
check("the /review-insurer command names the three inputs, the audit and fix modes, and says the document wins", all(x in cmd_text for x in ("MANUALLY VERIFIED", "GENERATED", "RAW GRID", 'mode: "audit"', 'mode: "fix"', "DOCUMENT wins")))
skills = {k: open(os.path.join(ROOT, ".claude", "skills", f"{k}-grid", "SKILL.md"), encoding="utf-8").read() for k in ps.INSURERS}
check("every insurer skill tells the agent to run its own flow for a corrected export (Job E)", all(f"`{k}-review`" in t and "/review-insurer" in t for k, t in skills.items()), [k for k, t in skills.items() if f"`{k}-review`" not in t])
check("grid-converter (Job E), CLAUDE.md and AGENT_CONTEXT.md 5.4 point at the flows", all("review-insurer" in open(os.path.join(ROOT, p_), encoding="utf-8").read() for p_ in (".claude/skills/grid-converter/SKILL.md", "CLAUDE.md", "AGENT_CONTEXT.md")))
readme = open(os.path.join(ROOT, "tools", "insurer_review", "README.md"), encoding="utf-8").read()
check("the README describes every stage and the rules the flows keep", all(x in readme for x in ("Intake", "Audit", "Analyse", "Decide", "Fix", "Docs", "Verify", "document wins")))

# ================================================================ 11. recorded decisions: the user's export is made BEFORE the decisions they take while reviewing it, so a decided difference must not be asked again
# (found by the first real run of a flow: the analyst asked the user, again, about a decision of 4 Nov 2026 that their own export pre-dates)
check("label_terms: a quoted suffix is split at the commas into the distinctive texts",
      rl.label_terms(dict(label="add_tnc: suffix ',Garbage Carrier,Garbage Compactor' removed (MISCD)")) == [",Garbage Carrier,Garbage Compactor".strip(",")] + ["Garbage Carrier", "Garbage Compactor"], rl.label_terms(dict(label="add_tnc: suffix ',Garbage Carrier,Garbage Compactor' removed (MISCD)")))
check("label_terms: numbers, filler words ('NA' / 'YES') and short texts say nothing about a decision and are dropped",
      rl.label_terms(dict(label="is_ncb: 'NA' -> 'YES' (GCV 4W)")) == [] and rl.label_terms(dict(label="cc_min: '1500.01' -> '0' (Private Car)")) == [])
check("label_terms: only group-like names (letters, an underscore, letters) of the make and RTO cells count, not a bare state code or a make",
      rl.label_terms(dict(label="only generated: x", makes={"Hyundai,KIA": 2, "SHRIRAM_PCV_4W_0-7_JUNE26": 4}, rto_lists={"HP, JK, SHRIRAM_Nov26_Delhi_NCR": 3})) == ["SHRIRAM_PCV_4W_0-7_JUNE26", "SHRIRAM_Nov26_Delhi_NCR"])
check("label_terms: a double-quoted value (a text that holds an apostrophe) is read like a single-quoted one",
      "New changes found, new mapping needs to be created: GRID NOV' 26 -" in rl.label_terms(dict(label="""new_vehicle_makes: prefix "New changes found, new mapping needs to be created: GRID NOV' 26 - " removed (PCV 4W)""")))
dh = os.path.join(tmp, "docs_root")
os.makedirs(dh, exist_ok=True)
open(os.path.join(dh, "SKILL.md"), "w", encoding="utf-8").write("# Skill\n## Rules the user has set (do not re-ask)\n- 4 Nov: a Decline Product line writes Garbage Carrier and Garbage Compactor into the exclusion T&C.\n- an unrelated taxi rule.\n")
open(os.path.join(dh, "PLAY.md"), "w", encoding="utf-8").write("# Playbook\n## Decisions\nGarbage Carrier and Garbage Compactor are written into the EX list (the user's choice).\n")
open(os.path.join(dh, "AGENT_CONTEXT.md"), "w", encoding="utf-8").write("# Log\nF-43: Garbage Carrier only here.\n")
rep_h = dict(clusters=[dict(id="c1", label="add_tnc: suffix ',Garbage Carrier,Garbage Compactor' removed (MISCD)", count=50), dict(id="c2", label="cc_min: '1500.01' -> '0' (Private Car)", count=3)])
n_h = rl.decision_hits(rep_h, dict(skill="SKILL.md", playbook_md="PLAY.md"), root=dh)
h1 = rep_h["clusters"][0]["decision_hits"]
check("decision_hits: the cluster that names Garbage Carrier / Garbage Compactor finds the recorded decision; the numeric cluster finds nothing", n_h == 1 and len(h1) == 3 and not rep_h["clusters"][1]["decision_hits"], (n_h, h1))
check("decision_hits: best match first (both texts), the skill before the playbook before the decision log; the heading is the nearest one above the line",
      [h["file"] for h in h1] == ["SKILL.md", "PLAY.md", "AGENT_CONTEXT.md"] and h1[0]["heading"] == "Rules the user has set (do not re-ask)" and "Garbage Compactor" in h1[0]["text"], h1)
check("decision_hits: a hit is a short snippet and hit_line names the file and the heading", len(h1[0]["text"]) <= 250 and rl.hit_line(h1[0]).startswith("SKILL.md > Rules the user has set"), rl.hit_line(h1[0]))
rep_h = dict(clusters=[dict(id="c1", label="x: 'Garbage Carrier' -> 'b'", count=1)])
check("decision_hits: a missing document is not an error (it just gives no line), and per_cluster caps the list",
      rl.decision_hits(rep_h, dict(skill="NOPE.md", playbook_md="PLAY.md"), root=dh) == 1 and len(rep_h["clusters"][0]["decision_hits"]) == 2
      and (rl.decision_hits(rep_h, dict(skill="SKILL.md", playbook_md="PLAY.md"), root=dh, per_cluster=1) == 1 and len(rep_h["clusters"][0]["decision_hits"]) == 1))
real_out = os.path.join(ROOT, "regression", "out", "shriram_nov26.csv")
real_ref = os.path.join(ROOT, "regression", "references", "shriram_nov26_rates_export.csv")
if os.path.exists(real_out) and os.path.exists(real_ref):
    rep_r = rl.diff(rl.read_csv(real_out), rl.read_csv(real_ref), mod)
    found_r = rl.decision_hits(rep_r, rl.load_profile("shriram"))
    garb = [c for c in rep_r["clusters"] if "Garbage Carrier" in c["label"]]
    big = max(garb, key=lambda c: c["count"]) if garb else None
    check("real pair (Shriram, November): the 70 rows that carry the user's decision of 4 Nov (Garbage Carrier / Garbage Compactor in the exclusion T&C) point at where the decision is recorded - the case the first flow run asked about again",
          found_r >= 1 and len(garb) == 2 and sum(c["count"] for c in garb) == 70 and all(c["decision_hits"] for c in garb) and "Garbage" in big["decision_hits"][0]["text"], (found_r, [(c["id"], c["count"], len(c["decision_hits"])) for c in garb]))
else:
    print("note: regression/out/shriram_nov26.csv or its reference is missing - the real-pair check of the recorded decisions was skipped")
out_h = os.path.join(tmp, "out_h")
p = run("diff", "--generated", a, "--verified", c_, "--out-dir", out_h, "--insurer", "shriram")
check("review_tool diff --insurer: says how many clusters name a recorded decision, and writes summary.txt (the tool's own words) next to the report",
      p.returncode == 0 and "recorded decisions:" in p.stdout and os.path.isfile(os.path.join(out_h, "summary.txt")) and "1 clusters" in open(os.path.join(out_h, "summary.txt"), encoding="utf-8").read(), p.stdout[-300:] + p.stderr[-200:])
p = run("diff", "--generated", a, "--verified", c_, "--insurer", "no_such_insurer")
check("review_tool diff --insurer: an insurer without a profile STOPS with a clear message (no silent run without the decision search)", p.returncode != 0 and "STOPPED" in (p.stdout + p.stderr), p.stdout[-200:] + p.stderr[-200:])
check("the audit step of the engine asks for the decision search and for verbatim strings (an agent paraphrased labels in the first real run)", "--insurer ' + INS" in engine and "VERBATIM" in engine and "summary.txt" in engine)

# ================================================================ 12. the engine's control flow with fake agents (no model): the stages, the guards, the repair rounds, what an agent is told
import itertools  # noqa: E402

harness = os.path.join(ROOT, "tools", "insurer_review", "engine_harness.js")
engine_js = os.path.join(ROOT, ".claude", "workflows", "insurer-review-engine.js")
counter = itertools.count()


def play(args, agents, engine_path=engine_js):
    """run the engine with fake agents -> dict(result, error, calls, phases, logs)"""
    sc = os.path.join(tmp, f"scenario{next(counter)}.json")
    json.dump(dict(args=args, agents=agents), open(sc, "w", encoding="utf-8"))
    p_ = subprocess.run(["node", harness, engine_path, sc], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=ROOT)
    try:
        return json.loads(p_.stdout.strip().splitlines()[-1])
    except (ValueError, IndexError):
        return dict(result=None, error="HARNESS OUTPUT: " + (p_.stdout + p_.stderr)[-400:], calls=[], phases=[], logs=[])


BASE = dict(insurer="shriram", script="shriram_broker_grid_to_config.py", verified="v.csv", generated="g.csv", inputs=dict(grid="g.xlsx"), from_date="01/11/2026", to_date="31/03/2030", ref="v.csv")
INTAKE_OK = dict(ok=True, script="shriram_broker_grid_to_config.py", rebuild_equals_generated=True, problems=[], summary="rebuilt")


def audit_of(*ids):
    return dict(summary=dict(generated_rows=10, verified_rows=10, clusters=len(ids)), clusters=[dict(id=i, kind="key_edit", label=f"label-{i}", count=9 - n, decision_hits=[f"SKILL > Rules: text-{i}"]) for n, i in enumerate(ids)], fate=[], report_dir="r")


def analysis(cid, category, needs):
    return dict(cluster=cid, category=category, cause=f"cause-{cid}", rule_in_words=f"rule-{cid}", where_in_script="w", test_idea="t", generalises="g", needs_decision=needs, decision_question=f"question-{cid}")


FIX_OK = dict(rule="r", files_changed=["x.py"], tests_run=[dict(command="t", passed=True)], lint_fails=0, summary="s")
DOCS_OK = dict(files_changed=["d.md"], tests_run=[dict(command="t", passed=True)], summary="s")
VERIFY = {f"verify:{n}": dict(check=n, ok=True, details="d", problems=[]) for n in ("accuracy gate", "regressions and tests", "lints", "adversarial review")}
labels = lambda r: [c["label"] for c in r["calls"]]

if node:
    # --- the audit: only a decision a person must make is asked
    r = play(dict(BASE, mode="audit", max_clusters=3), {"intake": INTAKE_OK, "audit": audit_of("a1", "b2", "c3"),
                                                          "analyse:*": [analysis("a1", "document_contradicts", True), analysis("b2", "known_by_decision", True), analysis("c3", "rule_from_resolved_note", False)]})
    res = r["result"] or {}
    check("engine, audit: stages run in order (Intake, Audit, Analyse) and nothing is fixed, documented or verified in an audit", r["error"] is None and r["phases"] == ["Intake", "Audit", "Analyse"] and labels(r) == ["intake", "audit", "analyse:a1", "analyse:b2", "analyse:c3"], (r["error"], labels(r)))
    check("engine, audit: ONLY the real contradiction is put to the user; a decision the user already gave (known_by_decision) is never asked again, whatever the analyst says",
          res.get("stage") == "audit" and res.get("ok") and [d["cluster"] for d in res.get("decisions_needed", [])] == ["a1"] and not any(a["needs_decision"] for a in res["analyses"] if a["cluster"] == "b2")
          and any("b2" in m and "not asked again" in m for m in r["logs"]), (res.get("decisions_needed"), r["logs"]))
    r_u = play(dict(BASE, mode="audit", max_clusters=1), {"intake": INTAKE_OK, "audit": audit_of("u1"), "analyse:*": analysis("u1", "user_constant", True)})
    check("engine, audit: a user_constant (a column the user always sets) is final as well", r_u["error"] is None and (r_u["result"] or {}).get("decisions_needed") == [], r_u["error"])
    pr = {c["label"]: c["prompt"] for c in r["calls"]}
    check("engine, audit: the analyst is told the recorded decisions the tool found for its cluster, to look at them first, to trust the file over the prompt, and never to ask what the user already decided",
          "text-a1" in pr["analyse:a1"] and "NEVER put a question" in pr["analyse:a1"] and "PRE-DATE" in pr["analyse:a1"] and "trust the file" in pr["analyse:a1"] and "known_by_decision" in pr["analyse:a1"] and "text-b2" in pr["analyse:b2"] and "text-a1" not in pr["analyse:b2"])
    check("engine, audit: the audit agent runs the diff with the decision search for THIS insurer, copies strings verbatim, and the intake agent rebuilds with the user's own grid, dates and --ref",
          "--insurer shriram" in pr["audit"] and "VERBATIM" in pr["audit"] and "diff --generated \"g.csv\" --verified \"v.csv\"" in pr["audit"]
          and "--input grid=\"g.xlsx\"" in pr["intake"] and "--from-date 01/11/2026" in pr["intake"] and "--to-date 31/03/2030" in pr["intake"] and "--ref \"v.csv\"" in pr["intake"] and "--script shriram_broker_grid_to_config.py" in pr["intake"], pr["intake"][:900])
    r = play(dict(BASE, mode="audit"), {"intake": INTAKE_OK, "audit": audit_of()})
    check("engine, audit: files that already agree end the run with 'nothing to correct' after intake and audit only", (r["result"] or {}).get("ok") and "nothing to correct" in r["result"]["message"] and labels(r) == ["intake", "audit"], (r["error"], labels(r)))
    # --- the stops before the audit
    r = play(dict(BASE, mode="audit"), {"intake": dict(INTAKE_OK, rebuild_equals_generated=False)})
    check("engine, intake: a generated file that is not what the script gives now STOPS the run (an audit would compare against a guess); nothing else runs",
          (r["result"] or {}).get("stage") == "intake" and not r["result"]["ok"] and r["result"]["message"].startswith("STOPPED") and labels(r) == ["intake"], (r["error"], labels(r)))
    r = play(dict(BASE, mode="audit", allow_rebuild_mismatch=True), {"intake": dict(INTAKE_OK, rebuild_equals_generated=False), "audit": audit_of()})
    check("engine, intake: ... unless the user says to go on", labels(r) == ["intake", "audit"], labels(r))
    r = play(dict(BASE, mode="audit"), {"intake": dict(INTAKE_OK, ok=False, problems=["not an upload file"])})
    check("engine, intake: files that are not upload files stop the run", (r["result"] or {}).get("stage") == "intake" and not r["result"]["ok"] and labels(r) == ["intake"])
    r = play(dict(BASE, mode="audit"), {"intake": {"$null": True}})
    check("engine, intake: an agent that died (null) is a stop, not a crash", (r["result"] or {}).get("stage") == "intake" and r["error"] is None)
    for bad_args, word in ((dict(BASE, insurer=None), "args.insurer"), (dict(BASE, verified=None), "args.verified"), (dict(BASE, generated=None), "args.verified"), (dict(BASE, mode="repair"), "args.mode")):
        r = play({k: v for k, v in bad_args.items() if v is not None}, {})
        check(f"engine: bad arguments throw ({word}) before any agent runs", r["error"] is not None and word in r["error"] and not r["calls"], r["error"])
    # --- the analysis is bounded and an analyst that died does not stop the run
    r = play(dict(BASE, mode="audit", max_clusters=2, skip_clusters=["k1"]), {"intake": INTAKE_OK, "audit": audit_of("k1", "k2", "k3", "k4", "k5"), "analyse:*": [analysis("k2", "unclear", False), analysis("k3", "unclear", False)]})
    check("engine, audit: max_clusters and skip_clusters bound the analysis, and what was not analysed is said (never silent)",
          labels(r)[2:] == ["analyse:k2", "analyse:k3"] and (r["result"] or {}).get("not_analysed") == 3 and any("NOT analysed in this run: 3" in m for m in r["logs"]), (labels(r), r["logs"]))
    r = play(dict(BASE, mode="audit", max_clusters=2), {"intake": INTAKE_OK, "audit": audit_of("d1", "d2"), "analyse:d1": {"$null": True}, "analyse:d2": analysis("d2", "unclear", True)})
    check("engine, audit: an analyst that died (null) is left out, the others still count", [a["cluster"] for a in (r["result"] or {}).get("analyses", [])] == ["d2"] and [d["cluster"] for d in r["result"]["decisions_needed"]] == ["d2"], r["error"])
    r = play(dict(BASE, mode="audit", max_clusters=2), {"intake": INTAKE_OK, "audit": audit_of("e1", "e2"), "analyse:*": [analysis("e1", "known_by_decision", False), analysis("e2", "not_derivable_from_grid", False)]})
    m = (r["result"] or {}).get("message", "")
    check("engine, audit: when nothing is a question and nothing can be fixed the message says so - it does not send the user on to a fix run", "nothing to fix" in m and 'mode "fix"' not in m, m)
    r = play(dict(BASE, mode="audit", max_clusters=2), {"intake": INTAKE_OK, "audit": audit_of("f1", "f2"), "analyse:*": [analysis("f1", "rule_from_resolved_note", False), analysis("f2", "known_by_decision", False)]})
    m = (r["result"] or {}).get("message", "")
    check("engine, audit: a rule that can be applied is counted and the fix run is pointed at the audit's cache (resumeFromRunId)", "1 rule(s) can be applied" in m and "resumeFromRunId" in m, m)
    r = play(dict(BASE, mode="audit", max_clusters=1), {"intake": INTAKE_OK, "audit": audit_of("g1", "g2", "g3"), "analyse:*": analysis("g1", "known_by_decision", False)})
    m = (r["result"] or {}).get("message", "")
    check("engine, audit: clusters that were not analysed are named in the message (never silent)", "2 smaller cluster(s) were NOT analysed" in m, m)
    # --- the fix: needs every decision, then fix / docs / verify
    ANS = {"intake": INTAKE_OK, "audit": audit_of("a1", "c3"), "analyse:a1": analysis("a1", "document_contradicts", True), "analyse:c3": analysis("c3", "rule_from_resolved_note", False)}
    r = play(dict(BASE, mode="fix", max_clusters=2), ANS)
    check("engine, fix: while a decision is missing the run STOPS before it touches anything", (r["result"] or {}).get("stage") == "decide" and not r["result"]["ok"] and "STOPPED" in r["result"]["message"] and not [x for x in labels(r) if x.startswith(("fix", "docs", "verify"))], labels(r))
    r = play(dict(BASE, mode="fix", max_clusters=2, decisions=[dict(cluster="a1", decision="document_wins", note="their slip")]), dict(ANS, **{"fix:c3": dict(FIX_OK, rule="applied-rule-c3"), "docs": DOCS_OK}, **VERIFY))
    res = r["result"] or {}
    pr = {c["label"]: c for c in r["calls"]}
    check("engine, fix: stages run in order, ONE fix for the rule the analysis approved, the contradiction the user settled is accepted (not fixed), docs once, four verifications - and the run is ok",
          r["error"] is None and r["phases"] == ["Intake", "Audit", "Analyse", "Fix", "Docs", "Verify"] and [x for x in labels(r) if x.startswith("fix")] == ["fix:c3"] and labels(r).count("docs") == 1
          and sorted(x for x in labels(r) if x.startswith("verify")) == sorted(VERIFY) and res.get("stage") == "done" and res.get("ok")
          and res.get("accepted") == [dict(cluster="a1", decision="document_wins", note="their slip")], (r["error"], labels(r), res.get("message")))
    check("engine, fix: the docs agent is told the applied rule and the accepted difference; the accuracy gate is told the accepted cluster; only the adversarial review runs at high effort",
          "applied-rule-c3" in pr["docs"]["prompt"] and "a1" in pr["docs"]["prompt"] and "document_wins" in pr["verify:accuracy gate"]["prompt"] and "a1" in pr["verify:accuracy gate"]["prompt"]
          and pr["verify:adversarial review"]["effort"] == "high" and all(pr[k]["effort"] == "low" for k in ("verify:accuracy gate", "verify:regressions and tests", "verify:lints")))
    check("engine, fix: the fix agent is told to back up first, to test the rule, to lint what it adds and never to use a cell address; the prompts forbid blessing and writing to output",
          all(w in pr["fix:c3"]["prompt"] for w in ("backups/", "FAILS without the change", "lint-code", "no address")) and "never bless" in pr["fix:c3"]["prompt"] and "never write under output/" in pr["fix:c3"]["prompt"])
    r = play(dict(BASE, mode="fix", max_clusters=2, decisions=[dict(cluster="a1", decision="apply")]), dict(ANS, **{"fix:*": FIX_OK, "docs": DOCS_OK}, **VERIFY))
    check("engine, fix: a decision 'apply' fixes the contradiction after all (in order), the user's word decides", [x for x in labels(r) if x.startswith("fix")] == ["fix:a1", "fix:c3"], labels(r))
    r = play(dict(BASE, mode="fix", max_clusters=2, decisions=[dict(cluster="a1", decision="skip")]), dict(ANS, **{"fix:*": FIX_OK, "docs": DOCS_OK}, **VERIFY))
    check("engine, fix: a decision 'skip' is accepted as it is, not fixed", [x for x in labels(r) if x.startswith("fix")] == ["fix:c3"] and (r["result"] or {}).get("accepted", [{}])[0].get("decision") == "skip")
    two = dict(ANS, audit=audit_of("c3", "d4"), **{"analyse:d4": analysis("d4", "note_read_wrongly", False), "docs": DOCS_OK}, **VERIFY)
    r = play(dict(BASE, mode="fix", max_clusters=2), dict(two, **{"fix:c3": dict(FIX_OK, tests_run=[dict(command="t", passed=False)]), "fix:d4": FIX_OK}))
    check("engine, fix: a failing test after a rule STOPS the fixes (the next rule is not started) and says so", [x for x in labels(r) if x.startswith("fix")] == ["fix:c3"] and any("STOP after rule 1" in m for m in r["logs"]), (labels(r), r["logs"]))
    r = play(dict(BASE, mode="fix", max_clusters=2), dict(two, **{"fix:c3": dict(FIX_OK, lint_fails=1), "fix:d4": FIX_OK}))
    check("engine, fix: a code-lint failure stops the fixes as well", [x for x in labels(r) if x.startswith("fix")] == ["fix:c3"])
    # --- verification and the repair rounds
    bad_lints = dict(check="lints", ok=False, details="d", problems=["a positional read"])
    r = play(dict(BASE, mode="fix", max_clusters=2), dict(two, **{"fix:*": FIX_OK, "repair*": FIX_OK, "verify:lints": bad_lints}))
    res = r["result"] or {}
    check("engine, verify: a check that keeps failing gets exactly TWO repair rounds, then the run says NOT finished (never ok)", labels(r).count("repair1") == 1 and labels(r).count("repair2") == 1 and "repair3" not in labels(r) and labels(r).count("verify:lints") == 3
          and not res.get("ok") and res.get("message", "").startswith("NOT finished"), (labels(r), res.get("message")))
    r = play(dict(BASE, mode="fix", max_clusters=2), dict(two, **{"fix:*": FIX_OK, "repair*": FIX_OK, "verify:lints": [bad_lints, VERIFY["verify:lints"]]}))
    check("engine, verify: ... and one repair that works ends the run ok", (r["result"] or {}).get("ok") and labels(r).count("repair1") == 1 and "repair2" not in labels(r), (labels(r), (r["result"] or {}).get("message")))
    r = play(dict(BASE, mode="full", max_clusters=2), dict(ANS, **{"fix:*": FIX_OK, "docs": DOCS_OK}, **VERIFY))
    check("engine, full: contradictions are listed, not applied; the rest is fixed (the user's word is needed to apply a contradiction)", [x for x in labels(r) if x.startswith("fix")] == ["fix:c3"] and (r["result"] or {}).get("stage") == "done")
    # --- the harness itself
    broken = os.path.join(tmp, "broken_engine.js")
    open(broken, "w", encoding="utf-8").write("const meta = {}\nconst x = (\n")
    r = play(BASE, {}, engine_path=broken)
    check("harness: an engine with a syntax error is reported, not run", r["error"] is not None and r["error"].startswith("SYNTAX"), r["error"])
    r = play(dict(BASE, mode="audit"), {"intake": INTAKE_OK})
    check("harness: an agent the scenario has no answer for is an error (no silent default)", r["error"] is not None and "no fake answer" in r["error"], r["error"])
else:
    print("note: node is not available - the engine scenarios (12.) were skipped")

passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
