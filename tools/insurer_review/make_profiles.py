"""Writes tools/insurer_review/profiles/<insurer>.json for every insurer: the mechanical facts come from the repository itself (so they cannot drift), the rest from profile_facts.py.

    python tools/insurer_review/make_profiles.py            write all profiles (never edit a profile by hand: edit profile_facts.py or this file)
    python tools/insurer_review/make_profiles.py --check    rebuild in memory and say whether the files on disk are up to date

Mechanical sources: each script's --help (inputs, dates, ref / out / no-prompt options), regression/cases.json (the TESTED command line of every script: the recipe; the cases; the historical pair with the
user's own export for the dry run), tests/ (the insurer's test files), webapp/src/registry.js (the web-app id), tests/structure_shift_tests.py (the structure-shift subject), AGENT_CONTEXT.md (the playbook
section), OUTPUT_FOLDER of each script."""
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import profile_facts as pf  # noqa: E402
import profile_schema as ps  # noqa: E402

ROOT = ps.ROOT
INPUT_OPTIONS = ("--grid", "--cv-grid", "--pc-grid", "--tw-grid", "--tw-new-grid", "--satp", "--broker-grid", "--addendum")
PREFIXES = {"godigit": ("godigit_", "wording_proposer"), "shriram": ("shriram_",), "sbi": ("sbi_",), "icici": ("icici_",), "liberty": ("liberty",), "magma": ("magma",), "rsa": ("rsa_", "pvtcar"),
            "united": ("united_",), "indusind": ("indusind_",)}
HOW = ("Run `python -I <script> <args> --out <a scratch file>` from the project root with the answers piped to standard input, one per line. To REBUILD for a review keep every option and answer of this "
       "tested command line, replace the value of each input option by the user's own file, set the user's dates, and write under a scratch folder - never under output\\.")


def read(path):
    with open(os.path.join(ROOT, path), encoding="utf-8") as fh:
        return fh.read()


def help_options(script):
    r = subprocess.run([sys.executable, "-I", os.path.join(ROOT, script), "--help"], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120,
                       env=dict(os.environ, GRID_LEARNED_READINGS="off", PYTHONIOENCODING="utf-8"))
    return set(re.findall(r"(?m)^\s{1,6}(?:-\w,\s*)?(--[a-z0-9][a-z0-9-]*)", r.stdout + r.stderr))


def cases():
    doc = json.loads(read("regression/cases.json"))
    return doc["cases"] if isinstance(doc, dict) else doc


def shift_subjects():
    return {case: subject for subject, case in re.findall(r'"(\w+)":\s*\("(\w+)",\s*"--[\w-]+"\)', read("tests/structure_shift_tests.py"))}


def web_ids():
    text = read("webapp/src/registry.js")
    out, cur = {}, None
    for line in text.splitlines():
        m = re.match(r"\s*id:\s*'([\w]+)'", line)
        if m:
            cur = m.group(1)
        for f in re.findall(r"([a-z0-9_]+_to_config\.py)", line):
            if cur:
                out.setdefault(f, cur)
    return out


def playbook_sections(script):
    return re.findall(rf"(?m)^#{{2,4}}\s+(7\.\d+)\s.*{re.escape(script)}", read("AGENT_CONTEXT.md"))


def discover_tests(key):
    out = []
    for f in sorted(os.listdir(os.path.join(ROOT, "tests"))):
        if f.endswith(".py") and f.startswith(PREFIXES[key]) and f != "__init__.py":
            out.append("tests/" + f)
    return out


def script_profile(key, file, facts, all_cases, subjects, web, tests):
    mine = [c for c in all_cases if c["script"] == file]
    opts = help_options(file)
    inputs = []
    for opt in INPUT_OPTIONS:
        if opt not in opts:
            continue
        f = dict(facts.get("inputs", {}).get(opt, {}))
        required = f.get("required", bool(mine) and all(opt in c["args"] for c in mine))
        inputs.append(dict(name=f.get("name", opt[2:]), option=opt, kind=f.get("kind", "xlsx"), required=required, repeatable=f.get("repeatable", False), secret_env=f.get("secret_env"), notes=f.get("notes", "")))
    dates = []
    for opt in sorted(opts):
        m = re.fullmatch(r"--(?:([a-z0-9-]+)-)?(from|to)-date", opt)
        if m:
            dates.append(dict(option=opt, role=m.group(2), applies_to=m.group(1) or "all"))
    last = mine[-1]
    folder = re.search(r'(?m)^OUTPUT_FOLDER\s*=\s*"([^"]+)"', read(file))
    subject = next((subjects[c["name"]] for c in mine if c["name"] in subjects), None)
    args, answers = last["args"], last["answers"]
    if facts.get("recipe_named"):                       # the tested answers passed as named options, so the rebuild never depends on the order of questions
        args = [*args, *facts["recipe_named"], "--no-prompt"]
        answers = []
    return dict(file=file, product=facts["product"], inputs=inputs, dates=dates, ref_option="--ref", out_option="--out", no_prompt_option="--no-prompt",
                recipe=dict(case=last["name"], args=args, answers=answers, how=HOW), default_output_folder=("output\\" + folder.group(1)) if folder else "output",
                regression_cases=[c["name"] for c in mine], tests=tests, structure_shift_subject=subject, web_app_id=web.get(file))


def dry_run(key, script_files, all_cases):
    for file in script_files:
        for c in reversed([c for c in all_cases if c["script"] == file]):
            if "--ref" in c["args"]:
                a = c["args"]
                grid = [a[i + 1] for i, x in enumerate(a[:-1]) if x in INPUT_OPTIONS]
                e = c.get("expect", {})
                expect = "; ".join(f"{k}={e[k]}" for k in ("rows", "new", "removed", "changed", "flagged") if k in e) + " (the counts of the project's own comparison with the user's export at the time the case was recorded)"
                return dict(case=c["name"], script=file, verified=a[a.index("--ref") + 1], grid=grid, args=a, answers=c["answers"], expect=expect)
    return None


def build(key):
    f = pf.FACTS[key]
    all_cases, subjects, web = cases(), shift_subjects(), web_ids()
    files = list(f["scripts"])
    tests = discover_tests(key)
    scripts = [script_profile(key, file, f["scripts"][file], all_cases, subjects, web, tests) for file in files]
    sections = sorted({s for file in files for s in playbook_sections(file)})
    md = f"{key.upper()}_GRID.md"
    skill = f".claude/skills/{key}-grid/SKILL.md"
    checks = [f".venv/Scripts/python.exe {t}" for t in tests]
    checks += [f".venv/Scripts/python.exe check_regressions.py --only {c['name']}" for s in scripts for c in [{"name": n} for n in s["regression_cases"]]]
    checks += [f"SHIFT_ONLY={s['structure_shift_subject']} .venv/Scripts/python.exe tests/structure_shift_tests.py" for s in scripts if s["structure_shift_subject"]]
    checks += [".venv/Scripts/python.exe tests/run_tests.py", ".venv/Scripts/python.exe tools/insurer_review/review_tool.py lint-docs"]
    checks += [f".venv/Scripts/python.exe tools/insurer_review/review_tool.py lint-code --file {s['file']} --base <the backup copy made before the first edit>" for s in scripts]
    docs = [f"learn.py skill --insurer {key} --section status|rules|traps|open --text ... (the skill {skill})",
            f"{md}: keep its sections true (the grid, how it becomes rows, decisions, traps, open, files)",
            "AGENT_CONTEXT.md: the insurer's playbook section" + (f" {', '.join(sections)}" if sections else "") + "; learn.py note --section pattern|failure|decision|open for a technique, a trap or a decision",
            "lessons_learned.md: learn.py lesson (symptom, cause, fix, covered by)", "the insurer .md, section Current-state reference: the entry of the script (numbers and rules must stay true; CLAUDE.md is only the lean index)",
            "tests/skills_tests.py, tests/insurer_docs_tests.py and cellref_lint.py must pass after the edits"]
    return dict(format=ps.FORMAT, insurer=key, display_name=f["display_name"], skill=skill, playbook_md=md,
                read_first=[skill + "#Rules the user has set (do not re-ask)", skill + "#Traps seen", skill + "#Open items", md, "AGENT_CONTEXT.md#" + (sections[0] if sections else "7"), "lessons_learned.md"],
                agent_context_sections=sections, scripts=scripts, user_managed_columns=f["user_managed_columns"], naming=f["naming"], where_logic_lives=f["where_logic_lives"], tracing=f["tracing"],
                checks_after_fix=checks, doc_targets=docs, dry_run=dry_run(key, files, all_cases), notes=pf.COMMON_NOTES + f.get("notes", []))


def dumps(profile):
    return json.dumps(profile, indent=1, ensure_ascii=False) + "\n"


def main(argv):
    if any(a in ("-h", "--help") for a in argv):
        print(__doc__)
        return 0
    unknown = [a for a in argv if a != "--check"]
    if unknown:                                         # any other call used to WRITE every profile (30 Nov 2026): refuse, write nothing
        print(f"unknown option(s) {' '.join(unknown)}: run with no option to write the profiles, or --check to compare them. Nothing was written.", file=sys.stderr)
        return 2
    os.makedirs(ps.PROFILES, exist_ok=True)
    stale = 0
    for key in ps.INSURERS:
        text = dumps(build(key))
        path = os.path.join(ps.PROFILES, key + ".json")
        if "--check" in argv:
            same = os.path.exists(path) and open(path, encoding="utf-8").read() == text
            print(("ok     " if same else "STALE  ") + os.path.relpath(path, ROOT))
            stale += not same
        else:
            with open(path, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(text)
            print("written", os.path.relpath(path, ROOT))
    return 1 if stale else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
