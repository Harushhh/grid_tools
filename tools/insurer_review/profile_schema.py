"""The contract of an INSURER PROFILE and the checker every profile must pass.

A profile is the one file that tells the review flow of an insurer (`.claude/workflows/<insurer>-review.js`, engine `insurer-review-engine.js`) what it needs to know about that insurer's converter
without reading the repository again: how to RUN the script on a grid (the tested way, taken from the regression cases), where the logic lives, how an output row is traced to its grid row, which
tests and documents to keep true after a fix, and the historical pair the flow can rehearse on.  What the user DECIDED, the traps and the open items are NOT copied here: they live in the insurer's
skill and playbook (`read_first` points at them), so there is one place to keep true.  A profile is DATA: files, options, functions and rules - never a cell address, a row number or a column letter.

    python tools/insurer_review/profile_schema.py tools/insurer_review/profiles/godigit.json       check one profile
    python tools/insurer_review/profile_schema.py --all --live                                    check all, and run every script's --help to see the declared options really exist

What is checked (deterministic, no model): the shape; every file named exists; every regression case named is in regression/cases.json; every symbol named is in the script; every declared option is in the
script's --help (--live); no string holds a cell reference (the project's own cellref_lint).  The profiles are written by make_profiles.py (mechanical facts from the repository + curated facts in
profile_facts.py): edit those, never a profile by hand.
"""
import importlib.util
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
PROFILES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "profiles")
FORMAT = "insurer_review_profile.v2"
INSURERS = ("shriram", "sbi", "icici", "liberty", "magma", "rsa", "united", "godigit", "indusind")
INPUT_KINDS = ("xlsx", "xlsb", "xls", "xlsx_or_xls", "pdf", "json", "csv", "pdf_or_json", "any_workbook")

# key -> (type, required)
TOP = {"format": (str, True), "insurer": (str, True), "display_name": (str, True), "skill": (str, True), "playbook_md": (str, True), "read_first": (list, True), "agent_context_sections": (list, True),
       "scripts": (list, True), "user_managed_columns": (list, True), "naming": (str, True), "where_logic_lives": (list, True), "tracing": (dict, True), "checks_after_fix": (list, True),
       "doc_targets": (list, True), "dry_run": ((dict, type(None)), True), "notes": (list, True)}
SCRIPT = {"file": (str, True), "product": (str, True), "inputs": (list, True), "dates": (list, True), "ref_option": (str, True), "out_option": (str, True), "no_prompt_option": (str, True),
          "recipe": (dict, True), "default_output_folder": (str, True), "regression_cases": (list, True), "tests": (list, True), "structure_shift_subject": ((str, type(None)), True),
          "web_app_id": ((str, type(None)), True)}
INPUT = {"name": (str, True), "option": (str, True), "kind": (str, True), "required": (bool, True), "repeatable": (bool, True), "secret_env": ((str, type(None)), False), "notes": (str, True)}
DATE = {"option": (str, True), "role": (str, True), "applies_to": (str, True)}
RECIPE = {"case": (str, True), "args": (list, True), "answers": (list, True), "how": (str, True)}
LOGIC = {"topic": (str, True), "symbols": (list, True), "how_to_extend": (str, True)}
TRACING = {"grid_row_id": (str, True), "hook": (str, True), "notes": (str, True)}
DRY = {"case": (str, True), "script": (str, True), "verified": (str, True), "grid": (list, True), "args": (list, True), "answers": (list, True), "expect": (str, True)}


def _lint():
    path = os.path.join(ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")
    spec = importlib.util.spec_from_file_location("cellref_lint", path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def _strings(x, where=""):
    if isinstance(x, str):
        yield where, x
    elif isinstance(x, list):
        for i, v in enumerate(x):
            yield from _strings(v, f"{where}[{i}]")
    elif isinstance(x, dict):
        for k, v in x.items():
            yield from _strings(v, f"{where}.{k}" if where else k)


def _shape(d, spec, where, problems):
    if not isinstance(d, dict):
        problems.append(f"{where}: must be an object")
        return False
    for k, (typ, req) in spec.items():
        if k not in d:
            if req:
                problems.append(f"{where}: missing '{k}'")
        elif not isinstance(d[k], typ) or (typ is bool and not isinstance(d[k], bool)):
            problems.append(f"{where}.{k}: wrong type ({type(d[k]).__name__})")
    for k in d:
        if k not in spec:
            problems.append(f"{where}: unknown key '{k}'")
    return True


def case_names():
    with open(os.path.join(ROOT, "regression", "cases.json"), encoding="utf-8") as fh:
        doc = json.load(fh)
    cases = doc["cases"] if isinstance(doc, dict) and "cases" in doc else doc
    return {c["name"]: c for c in (cases if isinstance(cases, list) else cases.values())}


def validate(profile, live=False):
    """-> a list of problems (empty = the profile is good)"""
    problems = []
    if not _shape(profile, TOP, "profile", problems):
        return problems
    if profile.get("format") != FORMAT:
        problems.append(f"format must be {FORMAT!r}")
    ins = profile.get("insurer")
    if ins not in INSURERS:
        problems.append(f"insurer must be one of {INSURERS}")
    for key in ("skill", "playbook_md"):
        if isinstance(profile.get(key), str) and not os.path.exists(os.path.join(ROOT, profile[key])):
            problems.append(f"{key}: the file {profile[key]!r} does not exist")
    if ins in INSURERS and isinstance(profile.get("skill"), str) and profile["skill"] != f".claude/skills/{ins}-grid/SKILL.md":
        problems.append("skill must be .claude/skills/<insurer>-grid/SKILL.md")
    for rf in profile.get("read_first") or []:
        if isinstance(rf, str) and not os.path.exists(os.path.join(ROOT, rf.split("#")[0])):
            problems.append(f"read_first: {rf!r} does not exist")
    if isinstance(profile.get("tracing"), dict):
        _shape(profile["tracing"], TRACING, "tracing", problems)
    cases = case_names()
    if isinstance(profile.get("dry_run"), dict):
        d = profile["dry_run"]
        _shape(d, DRY, "dry_run", problems)
        if d.get("case") not in cases:
            problems.append(f"dry_run.case: {d.get('case')!r} is not in regression/cases.json")
        for key in [d.get("verified")] + list(d.get("grid") or []):
            if isinstance(key, str) and not os.path.exists(os.path.join(ROOT, key)):
                problems.append(f"dry_run: the file {key!r} does not exist")
    scripts = profile.get("scripts") if isinstance(profile.get("scripts"), list) else []
    if not scripts:
        problems.append("scripts: at least one converter script")
    texts = {}
    for si, s in enumerate(scripts):
        where = f"scripts[{si}]"
        if not _shape(s, SCRIPT, where, problems):
            continue
        path = os.path.join(ROOT, s.get("file", ""))
        if not os.path.isfile(path):
            problems.append(f"{where}.file: {s.get('file')!r} is not a script in the project root")
            continue
        texts[s["file"]] = open(path, encoding="utf-8").read()
        for ii, inp in enumerate(s.get("inputs") or []):
            _shape(inp, INPUT, f"{where}.inputs[{ii}]", problems)
            if isinstance(inp, dict) and inp.get("kind") not in INPUT_KINDS:
                problems.append(f"{where}.inputs[{ii}].kind: one of {INPUT_KINDS}")
            if isinstance(inp, dict) and not str(inp.get("option", "")).startswith("--"):
                problems.append(f"{where}.inputs[{ii}].option must start with --")
        if not any(isinstance(i, dict) and i.get("required") for i in s.get("inputs") or []):
            problems.append(f"{where}.inputs: at least one input is required")
        for di, dd in enumerate(s.get("dates") or []):
            _shape(dd, DATE, f"{where}.dates[{di}]", problems)
            if isinstance(dd, dict) and dd.get("role") not in ("from", "to"):
                problems.append(f"{where}.dates[{di}].role: from or to")
        if isinstance(s.get("recipe"), dict):
            _shape(s["recipe"], RECIPE, f"{where}.recipe", problems)
            if s["recipe"].get("case") not in cases:
                problems.append(f"{where}.recipe.case: {s['recipe'].get('case')!r} is not in regression/cases.json")
            elif cases[s["recipe"]["case"]]["script"] != s["file"]:
                problems.append(f"{where}.recipe.case belongs to another script")
        for c in s.get("regression_cases") or []:
            if c not in cases:
                problems.append(f"{where}.regression_cases: {c!r} is not in regression/cases.json")
        for t in s.get("tests") or []:
            if not os.path.exists(os.path.join(ROOT, t)):
                problems.append(f"{where}.tests: {t!r} does not exist")
        if live:
            r = subprocess.run([sys.executable, "-I", path, "--help"], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120,
                               env=dict(os.environ, GRID_LEARNED_READINGS="off", PYTHONIOENCODING="utf-8"))
            helptext = r.stdout + r.stderr
            opts = [i.get("option") for i in s.get("inputs") or [] if isinstance(i, dict)] + [d.get("option") for d in s.get("dates") or [] if isinstance(d, dict)]
            opts += [s.get("ref_option"), s.get("out_option"), s.get("no_prompt_option")]
            for o in opts:
                if isinstance(o, str) and not re.search(re.escape(o) + r"(?![\w-])", helptext):
                    problems.append(f"{where}: the option {o!r} is not in `{s['file']} --help`")
    for i, w in enumerate(profile.get("where_logic_lives") or []):
        _shape(w, LOGIC, f"where_logic_lives[{i}]", problems)
        for sym in (w.get("symbols") or []) if isinstance(w, dict) else []:
            if texts and not any(re.search(r"\b" + re.escape(sym) + r"\b", t) for t in texts.values()):
                problems.append(f"where_logic_lives[{i}]: the symbol {sym!r} is not in any script of this insurer")
    lint = _lint()
    for where, text in _strings(profile):
        hits = lint.find(text)
        if hits:
            problems.append(f"{where}: holds a cell / row / column reference ({lint.describe(hits, 2)}) - say it by labels and rules")
    return problems


def main(argv):
    live = "--live" in argv
    files = [a for a in argv if not a.startswith("--")]
    if "--all" in argv:
        files = sorted(os.path.join(PROFILES, f) for f in os.listdir(PROFILES) if f.endswith(".json")) if os.path.isdir(PROFILES) else []
    if not files:
        print("no profile to check (give a file, or --all)")
        return 1
    bad = 0
    for f in files:
        try:
            with open(f, encoding="utf-8") as fh:
                profile = json.load(fh)
        except (OSError, ValueError) as e:
            print(f"FAIL {f}: cannot read ({e})")
            bad += 1
            continue
        problems = validate(profile, live)
        print(("ok   " if not problems else "FAIL ") + os.path.relpath(f, ROOT) + (f" ({len(profile.get('scripts', []))} script(s))" if not problems else ""))
        for p in problems:
            print("       - " + p)
        bad += bool(problems)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
