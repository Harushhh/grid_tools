"""run_month.py - one month of one insurer, from the grid to a checked upload (PLAN_90_AUTOMATION.md, Phase 4).

    python run_month.py shriram "BROKER GRID.xlsx" --script shriram_broker --from-date 01/12/2026 --to-date 31/12/2026
    python run_month.py shriram --script shriram_broker --resume          (after your choices in the web app's approval queue)
    python run_month.py --ingest-qa <review folder>\\corrections.xlsx       (the testing team's corrections -> the same queue)

 1  preflight: the local-only check and the inputs (they stop the run); the layout and month-over-month reports (information).
 2  the converter, in service mode, given the rules already approved (the registry and the web app's memory) and this month's own choices.
 3  the flagged notes clustered, settled ones apart, with the local triage's proposals (--use-llm adds the local model).
 4  a pause while something waits for you.  --resume reruns, checks that nothing but your choices changed the draft, runs the converter's
    regression cases and writes final\\ (upload, review workbook, audit) in the run folder.  output\\ is written only with --publish, never over a file.

Nothing here approves anything: only your click in the approval queue does.
Exit: 0 done, 3 waiting for you, 2 stopped (preflight, the converter or a check), 4 final written but a regression case differs, 1 wrong command."""
import argparse
import csv
import getpass
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
for path in (os.path.join(ROOT, "tools"), ROOT):
    if path not in sys.path:
        sys.path.insert(0, path)

from approval import config, items as item_kit, masters, runstore  # noqa
from approval.ledger import Ledger  # noqa
from registry import search as registry_search  # noqa  (the difference guard only: nothing searched is ever applied)

DONE, USAGE, STOPPED, WAITING, REGRESSION = 0, 1, 2, 3, 4
MODEL = "qwen3-4b-2507"                          # the one local model the triage may start (--use-llm)
ROUNDS = 40                                       # a converter asks its questions one at a time
RESERVED = ("--out", "--no-prompt", "--from-date", "--to-date")
SHOWN = 12                                        # items listed at a pause; the queue shows them all
WEB = "npm start --prefix webapp   then open   http://localhost:3000/#/queue"


class Stop(Exception):
    def __init__(self, message, code=STOPPED):
        super().__init__(message)
        self.code = code


def say(text=""):
    print(text, flush=True)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def python(args, **kw):
    kw.setdefault("capture_output", True)
    return subprocess.run([sys.executable, "-X", "utf8", *args], text=True, encoding="utf-8", errors="replace", **kw)


# ------------------------------------------------------------------ inputs
def map_inputs(conv, files):
    """the files, in the order of the converter's inputs: the required ones first; a repeatable one takes the rest"""
    specs = sorted(conv["inputs"], key=lambda i: not i.get("required"))
    out, rest = [], list(files)
    for spec in specs:
        if not rest:
            break
        if spec.get("repeatable"):
            out += [(spec["option"], f) for f in rest]
            rest = []
        else:
            out.append((spec["option"], rest.pop(0)))
    if rest:
        raise Stop(f"{conv['id']} takes {', '.join(i['option'] for i in specs)}: too many files", USAGE)
    missing = [i["option"] for i in specs if i.get("required") and i["option"] not in [o for o, _ in out]]
    if missing:
        raise Stop(f"{conv['id']} needs a file for {', '.join(missing)}", USAGE)
    return [(o, os.path.abspath(f)) for o, f in out]


def secrets(conv):
    """a workbook password goes only into the converter's environment: asked when needed, never written anywhere"""
    out = {}
    for spec in conv["inputs"]:
        name = spec.get("secret_env")
        if not name or os.environ.get(name):
            continue
        if sys.stdin is not None and sys.stdin.isatty():
            value = getpass.getpass(f"password of the {spec['option']} workbook (Enter = none; it is not stored): ")
            if value:
                out[name] = value
    return out


def ask_date(value, label):
    if value:
        config.month_of(value)
        return value
    if sys.stdin is None or not sys.stdin.isatty():
        raise Stop(f"give --{label}-date DD/MM/YYYY", USAGE)
    value = input(f"{label}-date of this grid (DD/MM/YYYY): ").strip()
    config.month_of(value)
    return value


# ------------------------------------------------------------------ 1 preflight
def preflight(run, inputs, previous):
    lines = []
    check = python([os.path.join(ROOT, "tools", "preflight", "local_only_check.py")], cwd=ROOT)
    lines.append(f"local-only check: {'ok' if check.returncode == 0 else 'FAILED'}")
    if check.returncode != 0:
        lines.append(check.stdout + check.stderr)
    problems = [] if check.returncode == 0 else ["the local-only check failed (a script could send grid text to a hosted service)"]
    for option, path in inputs:
        if not os.path.isfile(path):
            problems.append(f"{option}: {path} is not a file")
        elif os.path.getsize(path) == 0:
            problems.append(f"{option}: {path} is empty")
    if not problems:
        for option, path in inputs:
            doctor = python([os.path.join(ROOT, "grid_doctor.py"), "check", path], cwd=ROOT)
            said = (doctor.stdout.strip() or doctor.stderr.strip() or "no answer").splitlines()
            lines += [f"layout ({os.path.basename(path)}):"] + [f"  {s}" for s in said[:12]]
        for old, (_, new) in zip(previous, inputs):
            report = run.file("month_over_month.xlsx")
            diff = python([os.path.join(ROOT, "tools", "preflight", "mom_diff.py"), os.path.abspath(old), new, "--report", report], cwd=ROOT)
            lines += [f"month over month against {os.path.basename(old)} (information; details in {os.path.basename(report)}):"]
            lines += [f"  {s}" for s in (diff.stdout.strip() or diff.stderr.strip()).splitlines()[-12:]]
    with open(run.file("preflight.txt"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n")
    return problems, lines


def structural(upload):
    """the portal's own hard rules on a finished upload: the 42 columns, ranges whose minimum is not below the maximum, negative rates (names are the queue's business)"""
    sys.path.append(os.path.join(ROOT, "tools", "preflight"))
    import preflight_check
    found, count = preflight_check.check_file(upload, None)
    return [f"{check}: {n:,} row(s), e.g. {example}" for level, check, n, example in found.rows() if level == "HARD"], count


# ------------------------------------------------------------------ 2 the converter
def command(conv, state, out_csv):
    args = ["-I", "-X", "utf8", os.path.join(ROOT, conv["file"]), "--no-prompt", "--from-date", state["from_date"], "--to-date", state["to_date"], "--out", out_csv]
    for i in state["inputs"]:
        args += [i["option"], i["path"]]
    if state.get("ref"):
        args += [conv["ref_option"], state["ref"]]
    return args + list(state.get("extra") or [])


def convert(run, conv, state, extra_env):
    """run the converter until it has its upload, needs an answer nobody has given, or fails; each round is one attempt folder"""
    seen = {q["id"]: q for q in state.get("questions") or []}
    for _ in range(ROUNDS):
        ledger, overrides = Ledger.load(), run.overrides()
        answers = []
        for q in seen.values():
            reply, by = ledger.answer_for(conv["insurer"], conv["id"], q, overrides)
            if reply is not None:
                answers.append(dict(reply, id=q["id"]))
        channels = {"answers": {"answers": answers}, "aliases": ledger.aliases_channel(conv["insurer"], conv["id"], overrides),
                    "standing": ledger.notes_channel(conv["insurer"], conv["id"], overrides)}
        number, folder = run.new_attempt()
        for name, data in channels.items():
            runstore.write_json(os.path.join(folder, f"{name}.json"), data)
        env = dict(os.environ, PYTHONIOENCODING="utf-8", GRID_SERVICE="1", GRID_REGISTRY="off",        # the channel files below ARE the approved rules
                   GRID_QUESTIONS_FILE=os.path.join(folder, "questions.json"), GRID_ANSWERS_FILE=os.path.join(folder, "answers.json"),
                   GRID_ALIASES_FILE=os.path.join(folder, "aliases.json"), GRID_STANDING_NOTES_FILE=os.path.join(folder, "standing.json"),
                   GRID_REPORT_FILE=os.path.join(folder, "report.json"), **extra_env)
        out_csv = os.path.join(folder, "out", config.upload_name(conv, state["from_date"]))
        proc = subprocess.run([sys.executable, *command(conv, state, out_csv)], cwd=folder, env=env, capture_output=True, text=True, encoding="utf-8", errors="replace")
        log = proc.stdout + ("\n--- errors ---\n" + proc.stderr if proc.stderr else "")
        for value in extra_env.values():
            log = log.replace(value, "***")
        with open(os.path.join(folder, "converter.log"), "w", encoding="utf-8", newline="\n") as fh:
            fh.write(log)
        report = runstore.read_json(os.path.join(folder, "report.json"))
        questions = (runstore.read_json(os.path.join(folder, "questions.json")) or {}).get("questions", [])
        seen.update({q["id"]: q for q in questions})
        state.update(attempts=number, questions=list(seen.values()))
        upload = os.path.join(folder, "out", report["csv"]) if report and report.get("csv") else ""
        base = {"attempt": number, "folder": folder, "report": report, "questions": questions, "channels": channels, "ledger": ledger}
        if proc.returncode == 0 and upload and os.path.isfile(upload):
            review = os.path.join(folder, "out", report["review"]) if report.get("review") else ""
            return dict(base, status="ok", upload=upload, review=review if os.path.isfile(review) else "")
        pending = [q for q in questions if q.get("status") == "pending"]
        if pending:
            given = {a["id"] for a in answers}
            if any(q["id"] not in given and ledger.answer_for(conv["insurer"], conv["id"], q, overrides)[0] is not None for q in pending):
                continue                                                   # an approved answer exists: give it in the next round
            return dict(base, status="questions", pending=pending)
        tail = "\n".join((proc.stderr or proc.stdout or "").strip().splitlines()[-15:])
        if "password" in tail.lower():
            tail += "\n(a password-protected workbook: set GRID_PASSWORD for this command, or run it in a terminal and type it when asked)"
        return dict(base, status="failed", message=f"the converter stopped (exit {proc.returncode}); its whole output is in {os.path.join(folder, 'converter.log')}\n{tail}")
    raise Stop(f"the converter asked more than {ROUNDS} questions in a row: something is wrong; see the last attempt folder")


# ------------------------------------------------------------------ 3 clusters, triage, the queue's items
def triage(run, use_llm):
    args = [os.path.join(ROOT, "tools", "wording_proposer", "triage.py"), "run", "--clusters", run.file("clusters.json"), "--out", run.file("proposals.jsonl"), "--live-master"]
    if use_llm:
        args += ["--model", MODEL]
    env = dict(os.environ, GRID_REGISTRY_FILE=config.registry_file())
    env.pop("GRID_REGISTRY", None)                  # the triage sorts with the same registry as the queue's items
    done = python(args, cwd=ROOT, env=env)
    return (done.stdout.strip().splitlines() or [""])[:3] if done.returncode == 0 else [f"the triage did not run (it proposes only, so the run goes on): {(done.stdout + done.stderr).strip()[-400:]}"]


def analyse(run, conv, state, result, use_llm, no_triage):
    """the queue's items for this conversion, kept with what earlier conversions settled"""
    from grid_core import flags, rules as grid_rules
    month = state["month"]
    if result["status"] == "questions":
        built = [i for i in run.items() if i["kind"] != "question"] + item_kit.question_items(conv, month, result["pending"])
    else:
        rows = item_kit.read_upload(result["upload"])
        rules = grid_rules.Rules.load(conv["insurer"], conv["id"], {"GRID_REGISTRY_FILE": config.registry_file()})
        names = masters.Names()
        built = item_kit.from_conversion(conv, month, rows, result["report"], rules, names)
        flagged = item_kit.rows_by_note(rows)
        flags.write(run.file("clusters.json"), flags.export([dict(insurer=conv["insurer"], note=n, case="run", rows=ids) for n, ids in flagged.items()], flags.Sorter(rules)))
        if built and not no_triage:
            for line in triage(run, use_llm):
                say(f"  triage: {line.strip()}")
            item_kit.attach_proposals(built, item_kit.read_proposals(run.file("proposals.jsonl")))
    ledger, overrides = result["ledger"], run.overrides()
    ids = {i["id"] for i in built}
    for old in run.items():
        if old["id"] in ids:
            continue
        if old["kind"] == "qa":
            built.append(old)
        elif ledger.status(old, overrides)["status"] != "pending":
            built.append(dict(old, gone=True))                       # decided, and the rerun no longer shows it: kept for the record
    run.write_items(built)
    return built


def split_pending(run, items, ledger):
    overrides = run.overrides()
    states = [(item, ledger.status(item, overrides)) for item in items]
    pending = [(i, s) for i, s in states if s["status"] == "pending" and not i.get("gone")]
    return pending, sum(s["status"] != "pending" for _, s in states)         # a decided item the rerun no longer raises still counts


def silence_warnings(result):
    """notes this run silenced with a rule that states another condition (the converters' match ignores numbers and signs)"""
    found = registry_search.loose_silences((result.get("report") or {}).get("notes_silenced", []), (result.get("channels") or {}).get("standing", []))
    return [f"a rule for another condition silenced '{note[:90]}' (the rule says '{rule[:90]}'; {registry_search.describe(diff)}): check those rows" for note, rule, diff in found]


def summary(run, conv, state, result, items):
    ledger = Ledger.load()
    pending, decided = split_pending(run, items, ledger)
    if result["status"] == "ok":
        report = result["report"]
        say(f"\nDraft: {report.get('rows', 0):,} rows, {report.get('flagged', 0):,} flagged (attempt {result['attempt']}).")
    else:
        say(f"\nThe converter needs {len(result['pending'])} answer(s) before it can finish.")
    rows = ""
    if result["status"] == "ok":
        flagged = item_kit.rows_by_note(item_kit.read_upload(result["upload"]))
        covered = set().union(*(flagged.get(w, set()) for i, _ in pending for w in i["wordings"])) if pending else set()
        rows = f" on {len(covered):,} flagged row(s)"
    say(f"Waiting for you: {len(pending)} decision(s){rows}; {decided} already settled or decided.")
    for item, _ in sorted(pending, key=lambda t: (t[0]["kind"] != "question", -(t[0].get("rows") or 0)))[:SHOWN]:
        proposal = item.get("proposal") or {}
        hint = f"   [proposal: {proposal.get('action')}, {proposal.get('tier')}]" if proposal else ""
        say(f"  {(str(item['rows']) if item.get('rows') is not None else '-'):>7}  {item['kind']:<9} {item['title'][:100]}{hint}")
    if len(pending) > SHOWN:
        say(f"  ... and {len(pending) - SHOWN} more in the queue")
    unreviewed = sum(1 for _, section, e, _, status in ledger.entries if section == "standing_notes" and status == "unreviewed")
    if unreviewed:
        say(f"(The queue also holds {unreviewed} standing reason(s) no person has reviewed.)")
    for warning in ledger.warnings()[:3]:
        say(f"note: {warning}")
    if result["status"] == "ok":
        for warning in silence_warnings(result):
            say(f"WARNING: {warning}")
    return pending


def next_steps(run, conv):
    say(f"\nNext:  {WEB}")
    say(f"       python run_month.py {conv['insurer']} --script {conv['id']} --resume" + ("" if config.inside(run.path, config.runs_root()) else f' --run-dir "{run.path}"'))


# ------------------------------------------------------------------ 4 final
def sanity(old_rows, new_rows, old_channels, new_channels):
    """a rerun may only differ from the draft where a choice says so"""
    def given(channels):
        return sorted((channels.get("answers") or {}).get("answers", []), key=lambda a: a["id"])
    if given(old_channels) != given(new_channels):
        return [], f"answers changed: {len(old_rows):,} -> {len(new_rows):,} rows"
    if len(old_rows) != len(new_rows):
        return [f"the rerun has {len(new_rows):,} rows, the draft had {len(old_rows):,}, and no answer explains it"], ""
    skip = {"remarks"}
    if old_channels.get("aliases") != new_channels.get("aliases"):
        skip |= {"new_rto_list", "new_vehicle_makes"}
    differing = sum(1 for a, b in zip(old_rows, new_rows) if any(a[k] != b.get(k) for k in a if k not in skip))
    if differing:
        return [f"{differing:,} row(s) of the rerun differ from the draft in columns no choice touches"], ""
    return [], "the rerun matches the draft in every column a choice cannot change"


def regressions(conv, skip):
    out = []
    if skip:
        return [{"case": "-", "ok": None, "said": "skipped (--skip-regressions)"}]
    for case in conv["cases"]:
        done = python([os.path.join(ROOT, "check_regressions.py"), "--only", case], cwd=ROOT)
        lines = done.stdout.strip().splitlines()
        said = []
        for n, line in enumerate(lines):
            if case in line.split():                                # the case's own verdict and its indented reasons
                said.append(line.strip())
                said += [x.strip() for x in lines[n + 1:n + 4] if x.startswith("  ")]
        if done.returncode != 0:                                    # a project check may have failed instead of the case
            said += [x.strip() for x in lines if x.startswith("FAIL") and case not in x.split()][:3]
        out.append({"case": case, "ok": done.returncode == 0, "said": " | ".join(said or lines[-1:])[:600]})
        say(f"  regression {case}: {'ok' if done.returncode == 0 else 'DIFFERS'}")
    return out


def rewrite(path, rows, columns):
    """the upload again with renames, in the converter's own bytes: the same byte-order mark and line ends"""
    with open(path, "rb") as fh:
        raw = fh.read()
    bom, ending = raw.startswith(b"\xef\xbb\xbf"), "\r\n" if b"\r\n" in raw else "\n"
    text = io.StringIO()
    writer = csv.DictWriter(text, columns, lineterminator=ending)
    writer.writeheader()
    writer.writerows(rows)
    with open(path, "wb") as fh:
        fh.write((b"\xef\xbb\xbf" if bom else b"") + text.getvalue().encode("utf-8"))


def apply_renames(upload, conv, ledger, overrides):
    """the renames the person approved for a column (testers' corrections), replayed as tools\\feedback does"""
    store = item_kit.feedback_store()
    rules, seen = [], set()
    for rule in ledger.renames(conv["insurer"], conv["id"]) + store.load_rules(conv["insurer"], config.feedback_store()) + overrides["renames"]:
        key = (rule["column"], rule["from"], rule["to"], tuple(rule.get("products") or ()), tuple(rule.get("sub_products") or ()))
        if key not in seen:
            seen.add(key)
            rules.append(rule)
    if not rules:
        return []
    with open(upload, encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        columns, rows = reader.fieldnames, list(reader)
    done = store.replay(rows, rules, masters.Names())
    if any(n for _, n, _ in done):
        rewrite(upload, rows, columns)
    return [{"rule": rid, "rows": n, "skipped": why} for rid, n, why in done]


def new_folder(run, base="final"):
    path, n = run.file(base), 1
    while os.path.exists(path):
        n += 1
        path = run.file(f"{base}-{n}")
    os.makedirs(path)
    return path


def git_head():
    done = subprocess.run(["git", "rev-parse", "--short", "HEAD"], cwd=ROOT, capture_output=True, text=True)
    return done.stdout.strip() if done.returncode == 0 else ""


def publish(conv, files):
    folder = os.path.join(ROOT, *conv["output_folder"].replace("/", "\\").split("\\"))
    targets = [os.path.join(folder, os.path.basename(f)) for f in files]
    taken = [t for t in targets if os.path.exists(t)]
    if taken:
        say(f"NOT published: {os.path.relpath(taken[0], ROOT)} exists and may have been uploaded. The final files stay in the run folder.")
        return []
    os.makedirs(folder, exist_ok=True)
    for source, target in zip(files, targets):
        shutil.copy2(source, target)
        say(f"published: {os.path.relpath(target, ROOT)}")
    return targets


def finalize(run, conv, state, result, items, args, check_line):
    hard, count = structural(result["upload"])
    if hard:
        raise Stop("the upload breaks the portal's hard rules, so no final file was written:\n  " + "\n  ".join(hard))
    cases = regressions(conv, args.skip_regressions)
    folder = new_folder(run)
    upload = shutil.copy2(result["upload"], os.path.join(folder, os.path.basename(result["upload"])))
    review = shutil.copy2(result["review"], os.path.join(folder, os.path.basename(result["review"]))) if result["review"] else ""
    ledger, overrides = result["ledger"], run.overrides()
    renamed = apply_renames(upload, conv, ledger, overrides)
    pending, decided = split_pending(run, items, ledger)
    counts = {}
    for item in items:
        status = ledger.status(item, overrides)["status"]
        counts[status] = counts.get(status, 0) + 1
    report = result["report"]
    audit = {"insurer": conv["insurer"], "script": conv["id"], "month": state["month"], "written": config.now(), "git": git_head(),
             "converter_sha256": sha256(os.path.join(ROOT, conv["file"])), "engine_sha256": sha256(os.path.join(ROOT, "grid_core", "engine.py")),
             "inputs": state["inputs"], "from_date": state["from_date"], "to_date": state["to_date"], "attempts": state["attempts"],
             "upload": os.path.basename(upload), "upload_sha256": sha256(upload), "rows": count, "flagged": report.get("flagged"),
             "answers": result["channels"]["answers"]["answers"], "aliases_used": report.get("aliases_used", []), "notes_silenced": report.get("notes_silenced", []),
             "renames": renamed, "items_by_status": counts, "left_pending": [i["title"] for i, _ in pending], "decisions": run.decisions(),
             "regressions": cases, "sanity": check_line, "warnings": silence_warnings(result) + report.get("warnings", []) + ledger.warnings()}
    runstore.write_json(os.path.join(folder, "audit.json"), audit)
    write_audit_text(os.path.join(folder, "audit.md"), audit)
    failed = [c["case"] for c in cases if c["ok"] is False]
    state.update(status="final", final={"folder": folder, "upload": os.path.basename(upload), "sha256": audit["upload_sha256"], "regressions_failed": failed})
    run.save(state)
    say(f"\nFinal: {upload}\n       {count:,} rows, {report.get('flagged', 0):,} flagged; audit in {os.path.join(folder, 'audit.md')}")
    if pending:
        say(f"       {len(pending)} decision(s) were left open: their rows stay flagged.")
    if args.publish and not failed:
        publish(conv, [f for f in (upload, review) if f])
    if failed:
        say(f"WARNING: regression case(s) differ from their blessed baseline: {', '.join(failed)}. Check before you upload" + (" (nothing was published)." if args.publish else "."))
        return REGRESSION
    return DONE


def write_audit_text(path, a):
    lines = [f"# {a['insurer']} / {a['script']} - {a['month']}", "",
             f"- upload `{a['upload']}`: {a['rows']:,} rows, {a['flagged']:,} flagged, SHA-256 `{a['upload_sha256']}`",
             f"- made {a['written']} from git `{a['git']}`, {a['from_date']} to {a['to_date']}, {a['attempts']} conversion(s)"]
    lines += [f"- input {i['option']} `{os.path.basename(i['path'])}` SHA-256 `{i['sha256']}`" for i in a["inputs"]]
    lines += [f"- decisions by status: {', '.join(f'{k} {v}' for k, v in sorted(a['items_by_status'].items())) or 'none'}", f"- check against the draft: {a['sanity']}", ""]
    for title, key, form in (("Your choices on this run", "decisions", lambda d: f"{d.get('action')}: {d.get('title')}" + (f" - {d['note']}" if d.get("note") else "")),
                             ("Names mapped by approved rules", "aliases_used", lambda d: f"{d.get('name')} -> {d.get('written')} ({d.get('rows')} rows)"),
                             ("Notes silenced by approved rules", "notes_silenced", lambda d: str(d)),
                             ("Renames applied to the upload", "renames", lambda d: f"{d['rule']}: {d['rows']} rows {d['skipped']}"),
                             ("Regression cases", "regressions", lambda d: " ".join(d["said"].split()) or d["case"]),
                             ("Left open (rows stay flagged)", "left_pending", str), ("Warnings", "warnings", str)):
        found = a.get(key) or []
        if found:
            lines += [f"## {title}", ""] + [f"- {form(d)}" for d in found[:200]] + [""]
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n")


# ------------------------------------------------------------------ the three commands
def proceed(run, conv, state, args, extra_env, previous):
    """convert, build the queue's items, and either pause or finish"""
    result = convert(run, conv, state, extra_env)
    if result["status"] == "failed":
        state.update(status="failed", error=result["message"])
        run.save(state)
        raise Stop(result["message"])
    run.save(state)
    check_line = "first conversion"
    if result["status"] == "ok" and previous and os.path.isfile(previous["upload"]):
        problems, check_line = sanity(item_kit.read_upload(previous["upload"]), item_kit.read_upload(result["upload"]), previous["channels"], result["channels"])
        if problems:
            state.update(status="failed", error=problems[0])
            run.save(state)
            raise Stop(problems[0] + "\nNo final file was written; the draft and the rerun are in the run folder.")
    items = analyse(run, conv, state, result, args.use_llm, args.no_triage)
    if result["status"] == "ok":
        state["draft"] = {"attempt": result["attempt"], "upload": result["upload"], "channels": result["channels"], "rows": result["report"].get("rows"),
                          "flagged": result["report"].get("flagged")}
    pending = summary(run, conv, state, result, items)
    if result["status"] == "ok" and (not pending or args.final):
        return finalize(run, conv, state, result, items, args, check_line)
    state["status"] = "waiting_answers" if result["status"] == "questions" else "waiting_approval"
    run.save(state)
    next_steps(run, conv)
    return WAITING


def start(args, extra):
    if not args.files:
        raise Stop("give the grid file(s), or --resume", USAGE)
    try:
        conv = config.converter(args.insurer, args.script)
        inputs = map_inputs(conv, args.files)
        if any(x.split("=")[0] == "--password" for x in extra):
            raise Stop("a password is never stored: set GRID_PASSWORD for this command instead of --password", USAGE)
        refused = [x for x in extra if x.split("=")[0] in RESERVED]
        if refused:
            raise Stop(f"run_month sets {', '.join(refused)} itself", USAGE)
        if args.ref and not conv["ref_option"]:
            raise Stop(f"{conv['id']} takes no reference upload", USAGE)
        from_date, to_date = ask_date(args.from_date, "from"), ask_date(args.to_date, "to")
        month = config.month_of(from_date)
        run = runstore.Run(args.run_dir or os.path.join(config.runs_root(), month, conv["id"]))
    except config.ApprovalError as e:                       # a wrong insurer, script, date or run folder is a wrong command
        raise Stop(str(e), USAGE)
    if run.exists() and (run.state().get("inputs") or run.state().get("attempts")):
        raise Stop(f"there is already a run in {run.path}: use --resume, or --run-dir for a second one", USAGE)
    os.makedirs(run.path, exist_ok=True)
    problems, lines = preflight(run, inputs, args.previous)
    for line in lines:
        say(line)
    if problems:
        raise Stop("preflight stopped the run:\n  " + "\n  ".join(problems))
    state = {"insurer": conv["insurer"], "script": conv["id"], "month": month, "from_date": from_date, "to_date": to_date, "created": config.now(), "attempts": 0,
             "inputs": [{"option": o, "path": p, "sha256": sha256(p)} for o, p in inputs], "ref": os.path.abspath(args.ref) if args.ref else "", "extra": extra,
             "previous": [os.path.abspath(p) for p in args.previous], "status": "converting"}
    run.save(state)
    say(f"\nRun folder: {run.path}")
    return proceed(run, conv, state, args, secrets(conv), None)


def locate(args):
    if args.run_dir:
        run = runstore.Run(args.run_dir)
        run.state()
        return run
    if not args.insurer:
        raise Stop("say which insurer (or --run-dir)", USAGE)
    found = [(s.get("month", ""), s.get("updated", ""), r, s) for r in runstore.list_runs() for s in [r.state()]
             if s.get("insurer") == args.insurer and (not args.script or s.get("script") == args.script) and s.get("attempts")]
    if not found:
        raise Stop(f"no run of {args.script or args.insurer} yet", USAGE)
    scripts = {s["script"] for _, _, _, s in found}
    if len(scripts) > 1:
        raise Stop(f"runs of more than one converter: add --script ({', '.join(sorted(scripts))})", USAGE)
    return max(found, key=lambda t: (t[0], t[1]))[2]


def resume(args):
    run = locate(args)
    state = run.state()
    conv = config.converter(state["insurer"], state["script"])
    if not state.get("inputs"):
        raise Stop("this run folder holds a testers' review only: there is nothing to rerun", USAGE)
    for i in state["inputs"]:
        if not os.path.isfile(i["path"]) or sha256(i["path"]) != i["sha256"]:
            raise Stop(f"{i['path']} is not the file this run started with: start a new run (--run-dir) for a changed grid")
    say(f"Resuming {conv['id']} {state['month']} in {run.path}")
    return proceed(run, conv, state, args, secrets(conv), state.get("draft"))


def ingest(args):
    """the testing team's corrections become items of the same queue; nothing is applied and nothing is written outside the run folder"""
    path = os.path.abspath(args.ingest_qa)
    if not os.path.isfile(path):
        raise Stop(f"{path} is not a file", USAGE)
    if path.lower().endswith(".csv"):
        review_dir, sheet_path = review_corrected(args, path)
    elif path.lower().endswith((".xlsx", ".xlsm")):
        review_dir, sheet_path = os.path.dirname(path), path
    else:
        raise Stop("give corrections.xlsx (tools\\feedback\\loop.py review), or the testers' corrected upload as .csv", USAGE)
    review = runstore.read_json(os.path.join(review_dir, "review.json"))
    if not review or "clusters" not in review:
        raise Stop(f"there is no review.json beside {os.path.basename(path)}: it comes from tools\\feedback\\loop.py review "
                   "(or give the testers' corrected upload as .csv and --run-dir)", USAGE)
    sheet = item_kit.read_sheet_decisions(sheet_path)
    conv = next((c for c in config.converters().values() if c["insurer"] == review["insurer"] and c["file"] == review.get("script")), None)
    if conv is None:
        raise Stop(f"the review names the converter {review.get('script')!r}, which {review['insurer']} does not have", USAGE)
    month = config.month_of(review.get("from_date"))
    run = runstore.Run(args.run_dir or os.path.join(config.runs_root(), month, conv["id"]))
    if not run.exists():
        os.makedirs(run.path, exist_ok=True)
        run.save({"insurer": conv["insurer"], "script": conv["id"], "month": month, "status": "qa", "attempts": 0, "inputs": [], "created": config.now()})
    kept = run.file("qa", review["id"])
    os.makedirs(kept, exist_ok=True)
    for source in (os.path.join(review_dir, "review.json"), sheet_path):
        target = os.path.join(kept, "review.json" if source.endswith("review.json") else "corrections.xlsx")
        if os.path.normcase(os.path.abspath(source)) != os.path.normcase(os.path.abspath(target)):
            shutil.copy2(source, target)
    found = item_kit.qa_items(review, kept, conv["id"], month, sheet, masters.Names())
    ids = {i["id"] for i in found}
    run.write_items([i for i in run.items() if i["id"] not in ids] + found)
    run.save(run.state())
    ledger, overrides = Ledger.load(), run.overrides()
    pending = [i for i in found if ledger.status(i, overrides)["status"] == "pending"]
    say(f"{conv['id']} {month}: {len(found)} group(s) of testers' changes, {len(pending)} waiting for your decision (nothing was applied)")
    for item in sorted(pending, key=lambda i: -(i.get("rows") or 0))[:SHOWN]:
        said = f"   [the sheet says: {item['sheet_decision']}]" if item.get("sheet_decision") else ""
        say(f"  {item['rows']:>7}  {item['verdict']:<22} {item['title'][:90]}{said}")
    say(f"\nDecide them:  {WEB}")
    return WAITING if pending else DONE


def review_corrected(args, corrected):
    """compare the testers' corrected upload with this run's upload and judge each change against the grid (tools\\feedback\\loop.py review)"""
    run = locate(args)
    state = run.state()
    conv = config.converter(state["insurer"], state["script"])
    final = state.get("final") or {}
    generated = os.path.join(final["folder"], final["upload"]) if final else (state.get("draft") or {}).get("upload")
    if not generated or not os.path.isfile(generated):
        raise Stop("this run has no upload to compare with", USAGE)
    grid = next((i["path"] for i in state["inputs"] if i["option"] == "--grid"), None) or next((i["path"] for i in state["inputs"]), None)
    out, n = run.file("qa", "review-1"), 1
    while os.path.exists(out):
        n += 1
        out = run.file("qa", f"review-{n}")
    done = python([os.path.join(ROOT, "tools", "feedback", "loop.py"), "review", "--corrected", corrected, "--generated", generated, "--grid", grid, "--out", out,
                   "--insurer", conv["insurer"], "--script", conv["file"]], cwd=ROOT)
    for line in done.stdout.strip().splitlines():
        say(f"  {line}")
    if done.returncode != 0:
        raise Stop("the review stopped: " + (done.stdout + done.stderr).strip()[-600:])
    return out, os.path.join(out, "corrections.xlsx")


def parser():
    p = argparse.ArgumentParser(prog="python run_month.py", description="One month of one insurer: preflight, convert with your approved rules, queue what needs you, finish.",
                                epilog="Options of the converter itself can follow after --")
    p.add_argument("insurer", nargs="?", help="godigit, icici, indusind, liberty, magma, rsa, sbi, shriram or united")
    p.add_argument("files", nargs="*", help="the grid file(s), in the order of the converter's inputs")
    p.add_argument("--script", help="which converter, when the insurer has more than one (e.g. shriram_broker)")
    p.add_argument("--from-date", help="DD/MM/YYYY (asked when missing)")
    p.add_argument("--to-date", help="DD/MM/YYYY (asked when missing)")
    p.add_argument("--previous", action="append", default=[], help="last month's grid, for the month-over-month report (once per input file)")
    p.add_argument("--ref", help="your last upload of this insurer, passed to the converter")
    p.add_argument("--run-dir", help="another folder for this run (default runs\\<yyyy-mm>\\<script>)")
    p.add_argument("--use-llm", action="store_true", help="let the local model help the triage (qwen3-4b-2507, offline, proposals only)")
    p.add_argument("--no-triage", action="store_true", help="skip the proposals")
    p.add_argument("--resume", action="store_true", help="rerun after your choices and finish")
    p.add_argument("--final", action="store_true", help="finish even with decisions still open (their rows stay flagged)")
    p.add_argument("--publish", action="store_true", help="also copy the final files into output\\ (never over an existing file)")
    p.add_argument("--skip-regressions", action="store_true", help="do not replay the converter's blessed regression cases")
    p.add_argument("--ingest-qa", metavar="FILE", help="queue the testing team's corrections (corrections.xlsx, or their corrected upload .csv)")
    return p


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    extra = []
    if "--" in argv:
        at = argv.index("--")
        argv, extra = argv[:at], argv[at + 1:]
    args = parser().parse_intermixed_args(argv)
    try:
        if args.ingest_qa:
            return ingest(args)
        if args.resume:
            return resume(args)
        if not args.insurer:
            raise Stop("which insurer? (python run_month.py --help)", USAGE)
        return start(args, extra)
    except Stop as e:
        say(f"STOPPED - {e}")
        return e.code
    except config.ApprovalError as e:
        say(f"STOPPED - {e}")
        return STOPPED


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
