"""Command line of the insurer review flows: the deterministic steps an agent runs (never ad-hoc code).

    review_tool.py intake  --generated G.csv --verified V.csv                      are the two files what they should be (columns, rows, products, dates)?
    review_tool.py same    --a A.csv --b B.csv                                     strict equality, row order aside: is the generated file the one the script gives NOW (the rebuild check)?
    review_tool.py diff    --generated G.csv --verified V.csv --out-dir D [--product P ...] [--two-column] [--insurer I]
                                                                                   the audit: identical / changed / key-edited / one-sided rows, clusters with stable ids, the fate of the flagged notes;
                                                                                   with --insurer each big cluster also lists the recorded decisions (skill, playbook, decision log) that name its texts
    review_tool.py after   --rebuilt R.csv --verified V.csv --accepted accepted.json --out-dir D
                                                                                   the gate after a fix: every difference left must be an ACCEPTED cluster (their choice / the document wins / not in the grid)
    review_tool.py lint-code --file script.py (--git HEAD | --base backup.py)      what the fix added: no grid read by address or fixed position, no month in a rule
    review_tool.py lint-docs                                                       the documents and skills (cellref_lint.py) - the same lint the tests run

`accepted.json` = [{"id": "<cluster id>" | "signature": "<cluster signature>", "why": "their_choice | document_wins | not_in_grid | other", "note": "..."}].  Exit code 1 = something to act on."""
import argparse
import json
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import code_lint  # noqa: E402
import review_lib as rl  # noqa: E402

WHY = ("their_choice", "document_wins", "not_in_grid", "other")
KEEP_ENV = {"GRID_PASSWORD"}                                                          # the only GRID_* variable a rebuild takes from the shell (the Go Digit password); the others come with --env


def _read(path, what):
    if not os.path.isfile(path):
        raise SystemExit(f"STOPPED - {what} not found: {path}")
    return rl.read_csv(path)


def cmd_intake(a):
    mod = rl.shared(a.script)
    out, problems = {}, []
    for name, path in (("generated", a.generated), ("verified", a.verified)):
        df = _read(path, f"the {name} CSV")
        miss = [c for c in mod.KEY_COLUMNS if c not in df.columns]
        extra = [c for c in df.columns if c not in mod.OUTPUT_COLUMNS]
        absent = [c for c in mod.OUTPUT_COLUMNS if c not in df.columns]
        out[name] = df
        print(f"{name}: {len(df):,} rows, {len(df.columns)} columns" + (f", columns not in the upload format: {extra}" if extra else "") + (f", upload columns missing: {absent}" if absent else ""))
        if miss:
            problems.append(f"the {name} CSV lacks the key column(s) {miss} - it does not look like an upload file")
        if len(df):
            dup = int(mod.key_of(df).duplicated().sum()) if not miss else 0
            print(f"  products: " + ", ".join(f"{p} {n:,}" for p, n in df["product"].value_counts().head(8).items()) + (f"; duplicate keys: {dup:,}" if dup else ""))
            if "from_date" in df.columns:
                print(f"  from_date: {', '.join(sorted(set(df['from_date']))[:4])}   to_date: {', '.join(sorted(set(df['to_date']))[:4])}")
            if "insurance_company" in df.columns:
                print(f"  insurance_company: {sorted(set(df['insurance_company']))[:3]}")
    g, v = out["generated"], out["verified"]
    if "insurance_company" in g.columns and "insurance_company" in v.columns and set(g["insurance_company"]) != set(v["insurance_company"]):
        problems.append(f"the two files name different insurers: {sorted(set(g['insurance_company']))[:2]} vs {sorted(set(v['insurance_company']))[:2]}")
    for p in problems:
        print("PROBLEM:", p)
    return 1 if problems else 0


def cmd_same(a):
    r = rl.same_files(a.a, a.b)
    print(json.dumps(r, indent=1, ensure_ascii=False))
    return 0 if r["equal"] else 1


def cmd_diff(a):
    mod = rl.shared(a.script)
    rep = rl.diff(_read(a.generated, "the generated CSV"), _read(a.verified, "the verified CSV"), mod, a.product, a.two_column)
    if a.insurer:
        try:
            profile = rl.load_profile(a.insurer)
        except OSError:
            raise SystemExit(f"STOPPED - no profile for the insurer {a.insurer!r} in tools/insurer_review/profiles")
        found = rl.decision_hits(rep, profile, top=max(a.limit, 40))
        print(f"recorded decisions: {found} of the biggest clusters are named in the insurer's skill, playbook or decision log (a hint to read, not a verdict)")
    text = rl.describe(rep, a.limit)
    print(text)
    if a.out_dir:
        print("report:", rl.write_report(rep, a.out_dir))
        with open(os.path.join(a.out_dir, "summary.txt"), "w", encoding="utf-8", newline="\n") as fh:      # the tool's own words: a report to the user is quoted from here, never re-typed from memory
            fh.write(text + "\n")
    return 0


def cmd_after(a):
    mod = rl.shared(a.script)
    with open(a.accepted, encoding="utf-8") as fh:
        accepted = json.load(fh)
    bad = [x for x in accepted if x.get("why") not in WHY or not (x.get("id") or x.get("signature"))]
    if bad:
        print(f"STOPPED - {len(bad)} accepted entries lack an id / signature or a why in {WHY}: {bad[:2]}")
        return 1
    res = rl.after_fix(_read(a.rebuilt, "the rebuilt CSV"), _read(a.verified, "the verified CSV"), accepted, mod, a.product)
    print(rl.describe(res["report"], a.limit))
    print(f"{len(res['explained'])} cluster(s) left are ACCEPTED differences, {len(res['unexplained'])} are UNEXPLAINED")
    for c in res["unexplained"][:a.limit]:
        print(f"  UNEXPLAINED [{c['id']}] {c['count']:,} x {c['label']}")
    if a.out_dir:
        print("report:", rl.write_report(res["report"], a.out_dir))
    return 0 if res["ok"] else 1


def load_profile(insurer):
    path = os.path.join(rl.ROOT, "tools", "insurer_review", "profiles", insurer + ".json")
    if not os.path.isfile(path):
        raise SystemExit(f"STOPPED - no profile for {insurer!r} ({path})")
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def rebuild_command(profile, script, inputs, dates, answers, extra, ref=None):
    """the command that rebuilds an output the TESTED way (the profile's recipe), from the user's own files: every input option the user did not give is dropped, so a regression input never leaks in"""
    sp = next((s for s in profile["scripts"] if s["file"] == script), None) if script else (profile["scripts"][0] if len(profile["scripts"]) == 1 else None)
    if sp is None:
        raise SystemExit(f"STOPPED - this insurer has several scripts {[s['file'] for s in profile['scripts']]}: say which one with --script")
    by_name = {i["name"]: i for i in sp["inputs"]}
    unknown = [n for n in inputs if n not in by_name]
    if unknown:
        raise SystemExit(f"STOPPED - unknown input name(s) {unknown}: this script takes {sorted(by_name)}")
    miss = [n for n, i in by_name.items() if i["required"] and n not in inputs]
    if miss:
        raise SystemExit(f"STOPPED - required input(s) missing: {miss}")
    drop = {i["option"] for i in sp["inputs"]} | {d["option"] for d in sp["dates"]} | {sp["ref_option"], sp["out_option"]}
    args, it = [], iter(sp["recipe"]["args"])
    for tok in it:
        if tok in drop:
            next(it, None)                                                          # the tested value of an input, a date, --ref or --out: replaced below
        else:
            args.append(tok)
    for name, path in inputs.items():
        args += [by_name[name]["option"], path]
    for opt, val in dates.items():
        args += [opt, val]
    if ref:
        args += [sp["ref_option"], ref]                                             # the earlier upload the generated file was made WITH (identical rows keep its from_date): a rebuild must be made the same way
    return [sys.executable, "-I", os.path.join(rl.ROOT, sp["file"]), *args, *extra], (answers if answers is not None else sp["recipe"]["answers"])


def cmd_rebuild(a):
    profile = load_profile(a.insurer)
    inputs = dict(x.split("=", 1) for x in a.input or [])
    sp = next((s for s in profile["scripts"] if s["file"] == a.script), profile["scripts"][0]) if a.script or len(profile["scripts"]) == 1 else None
    dates = {}
    for role, value in (("from", a.from_date), ("to", a.to_date)):
        if value:
            dates.update({d["option"]: value for d in (sp["dates"] if sp else []) if d["role"] == role and d["applies_to"] == "all"})
    dates.update({"--" + k.lstrip("-"): v for k, v in (x.split("=", 1) for x in a.set or [])})
    cmd, answers = rebuild_command(profile, a.script, inputs, dates, a.answers.split(",") if a.answers is not None else None, ["--out", a.out], a.ref)
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    env = {k: v for k, v in os.environ.items() if not k.startswith("GRID_") or k in KEEP_ENV}      # a controlled environment: a stray GRID_* setting of the shell must not change the rebuilt file
    env.update(dict(x.split("=", 1) for x in a.env or []), PYTHONIOENCODING="utf-8")
    print("environment:", ", ".join(f"{k}={v}" for k, v in env.items() if k.startswith("GRID_") and k not in KEEP_ENV) or "default (no GRID_ setting)")
    print("running:", " ".join(os.path.basename(c) if i < 2 else c for i, c in enumerate(cmd)), "| answers piped:", answers)
    p = subprocess.run(cmd, cwd=rl.ROOT, input="\n".join(answers) + "\n", capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=a.timeout, env=env)
    tail = [x for x in (p.stdout + p.stderr).splitlines() if x.strip()][-4:]
    print("\n".join("  " + x[:200] for x in tail))
    print(f"exit code {p.returncode}; output {'written' if os.path.isfile(a.out) else 'NOT written'}: {a.out}")
    return 0 if p.returncode == 0 and os.path.isfile(a.out) else 1


def cmd_lint_code(a):
    return code_lint.main(["--file", a.file] + (["--git", a.git] if a.git else ["--base", a.base]))


def cmd_lint_docs(a):
    path = os.path.join(rl.ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")
    return subprocess.run([sys.executable, path]).returncode


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p, gen=True):
        p.add_argument("--script", default=rl.SHARED_SCRIPT, help="the insurer's converter (only its shared block is used; every script has the same)")
        p.add_argument("--product", action="append", help="compare only this product (repeatable)")
        p.add_argument("--limit", type=int, default=12)
        p.add_argument("--out-dir")

    p = sub.add_parser("intake"); common(p); p.add_argument("--generated", required=True); p.add_argument("--verified", required=True); p.set_defaults(fn=cmd_intake)
    p = sub.add_parser("same"); p.add_argument("--a", required=True); p.add_argument("--b", required=True); p.set_defaults(fn=cmd_same)
    p = sub.add_parser("diff"); common(p); p.add_argument("--generated", required=True); p.add_argument("--verified", required=True); p.add_argument("--two-column", action="store_true")
    p.add_argument("--insurer", help="search this insurer's skill, playbook and the decision log for the texts of each cluster (recorded decisions are not asked again)"); p.set_defaults(fn=cmd_diff)
    p = sub.add_parser("after"); common(p); p.add_argument("--rebuilt", required=True); p.add_argument("--verified", required=True); p.add_argument("--accepted", required=True); p.set_defaults(fn=cmd_after)
    p = sub.add_parser("rebuild"); p.add_argument("--insurer", required=True); p.add_argument("--script"); p.add_argument("--input", action="append", help="name=path, once per input (the names are in the profile)")
    p.add_argument("--from-date"); p.add_argument("--to-date"); p.add_argument("--ref", help="the earlier upload the generated file was made with, if any"); p.add_argument("--set", action="append", help="name=value for any other option of the script, e.g. cv-from-date=01/11/2026")
    p.add_argument("--answers", help="comma separated answers piped to the script (default: the recipe's)")
    p.add_argument("--env", action="append", help="NAME=VALUE for a GRID_* setting the generated file was made with, e.g. GRID_RTO_NAMES=group (none by default)")
    p.add_argument("--out", required=True); p.add_argument("--timeout", type=int, default=1500); p.set_defaults(fn=cmd_rebuild)
    p = sub.add_parser("lint-code"); p.add_argument("--file", required=True); g = p.add_mutually_exclusive_group(required=True); g.add_argument("--git"); g.add_argument("--base"); p.set_defaults(fn=cmd_lint_code)
    p = sub.add_parser("lint-docs"); p.set_defaults(fn=cmd_lint_docs)
    a = ap.parse_args(argv)
    return a.fn(a)


if __name__ == "__main__":
    sys.exit(main())
