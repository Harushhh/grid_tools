"""Run a converter with hooks on its manual-review flags, without editing it, and record one "case" per flagged note.

    .venv\\Scripts\\python.exe tools\\edge_cases\\capture.py --case shriram_nov26 --out-dir <folder>
    .venv\\Scripts\\python.exe tools\\edge_cases\\capture.py --script <converter>.py --out-dir <folder> [--answers 2 --answers ""] -- <the converter's own options, without --out>

The converter runs twice, once plain and once wrapped, and the two uploads must be byte-identical. In <folder> you get
`upload.csv` (the wrapped run), `plain\\upload.csv`, `records.json` (what the hooks saw) and `cases.jsonl` (one JSON per
note: the note as written and in full, where in the converter it was flagged, the grid labels it held there, the upload
rows it marks, what those rows are about and, where the converter keeps one, the grid rows they came from).
Nothing is written under output\\; no converter, rule or upload is changed. Standard library only."""
import argparse
import csv
import hashlib
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
PREFIX = "Manual Review Required: "
CHECK_COLUMNS = ("product", "sub_product", "fuel_type", "vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max")
SUMMARY_COLUMNS = ("product", "sub_product", "make_model_class", "new_vehicle_makes", "new_rto_list", "fuel_type")
TIMEOUT = 1800


# ------------------------------------------------------------------ the wrapped run (child process)
def _plain(value):
    return " ".join(str(value).split())


def _natural(value):
    """Sort 'NB2' before 'NB10' and 9 before 10."""
    return [(0, int(part)) if part.isdigit() else (1, part) for part in re.split(r"(\d+)", value) if part]


def _context(frame):
    """The short texts and numbers the caller held: the grid labels around the flag (local data, kept on this machine)."""
    out = {}
    for name, value in frame.f_locals.items():
        if name.startswith("__") or name in ("text", "self", "review"):
            continue
        if isinstance(value, str) and 0 < len(value) <= 300:
            out[name] = _plain(value)
        elif isinstance(value, dict) and len(value) <= 40:
            held = {str(k): _plain(v) for k, v in value.items() if isinstance(v, (str, int, float)) and 0 < len(str(v)) <= 300}
            if held:
                out[name] = dict(list(held.items())[:12])
        if len(out) >= 12:
            break
    return out


def _quietly(record, work):
    """A hook only watches: whatever goes wrong while recording is noted, never allowed to touch the converter's run."""
    try:
        work()
    except Exception as e:                                                      # noqa: BLE001
        record["hook_errors"].append(f"{type(e).__name__}: {e}")


def _install(mod, record):
    """Wrap the hooks of a loaded converter. Each wrapper calls the original and hands back exactly what it returned."""
    review = mod.ManualReview
    original_flag = review.flag

    def flag(self, text, rows=None):
        before = len(self.items)
        caller = sys._getframe(1)
        result = original_flag(self, text, rows)
        _quietly(record, lambda: record["flags"].append(
            {"text": _plain(text), "kept": len(self.items) > before, "caller": f"{caller.f_code.co_name}:{caller.f_lineno}",
             "context": _context(caller), "every_row": rows is None}))
        return result

    review.flag = flag
    if hasattr(mod, "_short"):
        original_short = mod._short

        def short(text, *a, **k):
            out = original_short(text, *a, **k)
            _quietly(record, lambda: _plain(text) != out and record["shortened"].setdefault(out, _plain(text)))
            return out

        mod._short = short
    if hasattr(mod, "make_row"):
        original_row = mod.make_row

        def keep_content(g, row):
            if isinstance(g, dict) and isinstance(row, dict) and "_r" in row:
                held = {str(k): _plain(v) for k, v in g.items() if isinstance(v, (str, int, float)) and str(v).strip()}
                record["grid_content"].setdefault(str(row["_r"]), dict(list(held.items())[:24]))

        def make_row(g, *a, **k):
            row = original_row(g, *a, **k)
            _quietly(record, lambda: keep_content(g, row))
            return row

        mod.make_row = make_row
    if hasattr(mod, "settle_duplicates"):
        original_settle = mod.settle_duplicates

        def keep_grid_rows(df, key_cols, kept):
            """Per row of the de-duplicated frame, in its order: the grid rows it stands for (its own and those of the rows dropped into it)."""
            if "_r" not in getattr(df, "columns", ()) or "_r" not in getattr(kept, "columns", ()):
                return
            numeric = set(getattr(mod, "NUMERIC_COLUMNS", ()))
            columns = [c for c in key_cols if c in df.columns]
            keys = {}
            for row in df[columns + ["_r"]].itertuples(index=False, name=None):
                keys.setdefault(tuple(map(str, row[:-1])), set()).add(str(row[-1]))     # a row number, or a sheet tag with a row number
            check = [c for c in CHECK_COLUMNS if c in kept.columns]
            positions = []
            for row, mark in zip(kept[columns + ["_r"]].itertuples(index=False, name=None), kept[check].itertuples(index=False, name=None)):
                found = keys.get(tuple(map(str, row[:-1])), {str(row[-1])})
                positions.append([sorted(found, key=_natural), [mod.fmt(v) if c in numeric else str(v) for c, v in zip(check, mark)]])
            record["grid_rows"] = {"check": check, "positions": positions}

        def settle(df, key_cols, *a, **k):
            kept = original_settle(df, key_cols, *a, **k)
            _quietly(record, lambda: keep_grid_rows(df, key_cols, kept))
            return kept

        mod.settle_duplicates = settle


def child(script, record_path, argv):
    import importlib.util
    path = os.path.abspath(script)
    name = os.path.splitext(os.path.basename(path))[0]
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)                    # defines everything; the script's own `if __name__ == "__main__"` does not run
    record = {"script": os.path.basename(path), "flags": [], "shortened": {}, "grid_rows": None, "grid_content": {}, "hook_errors": []}
    _install(mod, record)
    sys.argv = [path] + argv
    try:
        mod.cli()
    finally:
        with open(record_path, "w", encoding="utf-8") as fh:
            json.dump(record, fh, ensure_ascii=False, indent=1)


# ------------------------------------------------------------------ the parent
def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def inside(path, folder):
    path, folder = os.path.realpath(path), os.path.realpath(folder)
    return os.path.normcase(path) == os.path.normcase(folder) or os.path.normcase(path).startswith(os.path.normcase(folder) + os.sep)


def load_case(name):
    with open(os.path.join(ROOT, "regression", "cases.json"), encoding="utf-8") as fh:
        cases = json.load(fh)["cases"]
    cases = cases if isinstance(cases, list) else [dict(name=k, **v) for k, v in cases.items()]
    for case in cases:
        if case["name"] == name:
            return case
    sys.exit(f"no regression case called {name!r}; have: {', '.join(c['name'] for c in cases)}")


def run(command, answers, tested):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", GRID_LEARNED_READINGS="off")      # as check_regressions.py runs a converter
    if tested:
        env["GRID_MASTER_SOURCE"] = "excel"                  # a regression case reads the exported masters, never the portal's live API (as the runner does)
    return subprocess.run(command, cwd=ROOT, env=env, input="\n".join(answers) + "\n", capture_output=True, text=True,
                          encoding="utf-8", errors="replace", timeout=TIMEOUT)


def notes_of(remark):
    at = remark.find(PREFIX)
    if at < 0:
        return []
    body = remark[at + len(PREFIX):].strip()
    return body[1:-1].split("] | [") if body.startswith("[") and body.endswith("]") else [body]


def build_cases(upload, record, source):
    """One case per note of the upload. The rows come from the upload itself, so they are exact."""
    with open(upload, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    flagged = {}
    for number, row in enumerate(rows, 1):
        for note in notes_of(row.get("remarks", "")):
            flagged.setdefault(note, []).append(number)
    seen = {}
    for item in record["flags"]:
        seen.setdefault(item["text"], []).append(item)
    grid, trace = record.get("grid_rows"), None
    if grid and len(grid["positions"]) == len(rows) and all([row.get(c, "") for c in grid["check"]] == mark for row, (_, mark) in zip(rows, grid["positions"])):
        trace = [found for found, _ in grid["positions"]]              # the upload keeps the order of the de-duplicated frame (checked column by column)
    cases = []
    for note, numbers in flagged.items():
        calls = seen.get(note, [])
        about = {c: sorted({rows[n - 1].get(c, "") for n in numbers})[:40] for c in SUMMARY_COLUMNS}
        found = {g for n in numbers for g in trace[n - 1]} if trace else set()
        cases.append({
            "case_id": f"{os.path.splitext(record['script'])[0]}:{hashlib.sha1(note.encode('utf-8')).hexdigest()[:10]}",
            "script": record["script"], "source": source, "note": note,
            "note_full": record["shortened"].get(note, note),
            "calls": [{k: c[k] for k in ("caller", "context", "every_row")} for c in calls[:20]],
            "captured": bool(calls), "rows_flagged": len(numbers), "upload_rows": numbers, "about": about,
            "grid_rows": sorted(found, key=_natural) if trace else None,
        })
    silent = sorted({i["text"] for i in record["flags"] if not i["kept"]})
    unmarked = sorted({i["text"] for i in record["flags"] if i["kept"]} - set(flagged))
    tracing = "none" if not grid else "ok" if trace else "broken"
    return sorted(cases, key=lambda c: -c["rows_flagged"]), silent, unmarked, len(rows), tracing


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    own, passed = (argv[:argv.index("--")], argv[argv.index("--") + 1:]) if "--" in argv else (argv, [])
    ap = argparse.ArgumentParser(description="Record every manual-review flag of one converter run (the converter is not edited).")
    ap.add_argument("--case", help="a case of regression\\cases.json: its script, options and answers")
    ap.add_argument("--script", help="a converter script; its own options follow after --")
    ap.add_argument("--out-dir", required=True, help="folder for the results (never inside output\\)")
    ap.add_argument("--answers", action="append", default=[], help="one answer to a converter question, in order (repeat)")
    ap.add_argument("--no-verify", action="store_true", help="skip the plain run that proves the upload is unchanged")
    a = ap.parse_args(own)
    if bool(a.case) == bool(a.script):
        ap.error("give --case or --script (one of them)")
    if a.case:
        case = load_case(a.case)
        script, options, answers = case["script"], list(case["args"]) + passed, list(case["answers"]) + a.answers
    else:
        script, options, answers = a.script, passed, a.answers
    if "--out" in options:
        ap.error("leave --out away: capture writes its own copies in --out-dir")
    if not os.path.isfile(os.path.join(ROOT, script)):
        ap.error(f"no such converter in the project folder: {script}")
    out = os.path.abspath(a.out_dir)
    if inside(out, os.path.join(ROOT, "output")):
        ap.error("--out-dir is inside output\\: that folder holds your uploads and is never written by this tool")
    os.makedirs(os.path.join(out, "plain"), exist_ok=True)
    upload, plain, records = os.path.join(out, "upload.csv"), os.path.join(out, "plain", "upload.csv"), os.path.join(out, "records.json")
    for stale in (upload, plain, records, os.path.join(out, "cases.jsonl")):
        if os.path.exists(stale):
            os.remove(stale)
    source = {"case": a.case, "script_sha256": sha256(os.path.join(ROOT, script)),
              "inputs": {os.path.basename(x): sha256(os.path.join(ROOT, x)) for x in options if os.path.isfile(os.path.join(ROOT, x))}}
    if not a.no_verify:
        p = run([sys.executable, "-I", script, *options, "--out", plain], answers, bool(a.case))
        if p.returncode or not os.path.exists(plain):
            print((p.stdout + p.stderr)[-3000:])
            sys.exit(f"STOPPED - the converter did not finish on its own (exit {p.returncode}); nothing was captured")
    p = run([sys.executable, "-I", os.path.abspath(__file__), "--child", script, records, "--", *options, "--out", upload], answers, bool(a.case))
    if p.returncode or not os.path.exists(upload):
        print((p.stdout + p.stderr)[-3000:])
        sys.exit(f"STOPPED - the wrapped run did not finish (exit {p.returncode})")
    if not a.no_verify and sha256(upload) != sha256(plain):
        sys.exit(f"STOPPED - the wrapped run changed the upload: compare {upload} with {plain}")
    with open(records, encoding="utf-8") as fh:
        record = json.load(fh)
    record.update(options=options, answers=answers)                # how the run was made, so a later check can make it again
    with open(records, "w", encoding="utf-8") as fh:
        json.dump(record, fh, ensure_ascii=False, indent=1)
    cases, silent, unmarked, total, tracing = build_cases(upload, record, source)
    with open(os.path.join(out, "cases.jsonl"), "w", encoding="utf-8", newline="\n") as fh:
        for case in cases:
            fh.write(json.dumps(case, ensure_ascii=False) + "\n")
    flagged = len({n for c in cases for n in c["upload_rows"]})
    print(f"{script}: {total:,} upload rows, {flagged:,} flagged, {len(cases)} note(s) in {os.path.join(out, 'cases.jsonl')}")
    print("upload " + ("NOT verified against a plain run (--no-verify)" if a.no_verify else "byte-identical to a plain run"))
    print({"none": "grid rows: this converter keeps no grid row on its upload rows, so cases carry none",
           "ok": "grid rows: traced for every upload row",
           "broken": "WARNING: grid rows not traced - the upload no longer matches the de-duplicated frame row by row"}[tracing])
    missed = [c for c in cases if not c["captured"]]
    if missed:
        print(f"WARNING: {len(missed)} note(s) of the upload did not pass through the flag hook (kept, without caller or context)")
    if silent:
        print(f"{len(silent)} note(s) were silenced by an earlier answer of yours and are not in the upload")
    if unmarked:
        print(f"{len(unmarked)} flag(s) marked no upload row")
    if record.get("hook_errors"):
        print(f"WARNING: {len(record['hook_errors'])} recording problem(s), first: {record['hook_errors'][0]} (the upload is unaffected)")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--child":
        child(sys.argv[2], sys.argv[3], sys.argv[sys.argv.index("--") + 1:])
    else:
        main()
