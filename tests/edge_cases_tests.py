"""tools\\edge_cases: capture wraps a converter without editing it (the upload byte-identical, nothing in output\\), and
triage sorts every flag, joins the person's earlier answers and never guesses. Everything is written to a temporary folder.
Run:  .venv\\Scripts\\python.exe tests\\edge_cases_tests.py"""
import contextlib
import csv
import io
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
os.environ.setdefault("GRID_MASTER_SOURCE", "excel")      # the tests read the exported master workbooks, never the portal's API
TOOLS = os.path.join(ROOT, "tools", "edge_cases")
sys.path.insert(0, TOOLS)
import capture  # noqa: E402
import triage  # noqa: E402

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def snapshot(folder):
    return sorted((os.path.relpath(os.path.join(d, f), folder), os.path.getsize(os.path.join(d, f)), os.path.getmtime(os.path.join(d, f)))
                  for d, _, files in os.walk(folder) for f in files) if os.path.isdir(folder) else []


def run_capture(*args):
    return subprocess.run([sys.executable, "-I", os.path.join(TOOLS, "capture.py"), *args], cwd=ROOT, capture_output=True, text=True,
                          encoding="utf-8", errors="replace", timeout=900)


tmp = tempfile.mkdtemp(prefix="edge-")
OUTPUT = os.path.join(ROOT, "output")
before = snapshot(OUTPUT)

# ---- capture on a real, small case: the Shriram two-wheeler September grid
work = os.path.join(tmp, "tw")
p = run_capture("--case", "shriram_2w_sep26", "--out-dir", work)
check("capture: the two-wheeler case runs and says the upload is byte-identical to a plain run", p.returncode == 0 and "byte-identical" in p.stdout, (p.stdout + p.stderr)[-800:])
cases = []
if os.path.exists(os.path.join(work, "cases.jsonl")):
    with open(os.path.join(work, "cases.jsonl"), encoding="utf-8") as fh:
        cases = [json.loads(line) for line in fh]
upload, plain = os.path.join(work, "upload.csv"), os.path.join(work, "plain", "upload.csv")
check("capture: both uploads exist and hold the same bytes", os.path.exists(upload) and os.path.exists(plain) and open(upload, "rb").read() == open(plain, "rb").read())
check("capture: at least one case, and every note of the upload passed through the flag hook", cases and all(c["captured"] and c["calls"] for c in cases), cases[:1])
with open(upload, encoding="utf-8-sig", newline="") as fh:
    rows = list(csv.DictReader(fh))
flagged = {i for i, r in enumerate(rows, 1) if capture.notes_of(r["remarks"])}
check("capture: the rows of the cases are exactly the flagged rows of the upload", flagged and flagged == {n for c in cases for n in c["upload_rows"]},
      (len(flagged), len({n for c in cases for n in c["upload_rows"]})))
check("capture: every case carries the grid rows its upload rows came from", cases and all(c["grid_rows"] for c in cases), [c["grid_rows"] for c in cases][:3])
check("capture: the context of a call holds text the converter had in hand", cases and any(c["calls"][0]["context"] for c in cases))

# ---- refusals
refused = os.path.join(OUTPUT, "_edge_refusal_test")
p = run_capture("--case", "shriram_2w_sep26", "--out-dir", refused)
check("capture refuses an --out-dir inside output\\ and creates nothing there", p.returncode != 0 and not os.path.exists(refused) and "output" in p.stderr, p.stderr[-300:])
p = run_capture("--case", "shriram_2w_sep26", "--out-dir", os.path.join(tmp, "x"), "--", "--out", os.path.join(tmp, "y.csv"))
check("capture refuses --out among the converter's options", p.returncode != 0 and "--out" in p.stderr, p.stderr[-300:])
broken = os.path.join(tmp, "broken")
p = run_capture("--script", "shriram_2w_to_config.py", "--out-dir", broken, "--", "--grid", "no_such_grid.xlsx", "--no-prompt")
check("capture: a converter that stops gives no cases and a plain STOPPED", p.returncode != 0 and "STOPPED" in p.stdout + p.stderr and not os.path.exists(os.path.join(broken, "cases.jsonl")),
      (p.stdout + p.stderr)[-300:])
check("capture and the refusals wrote nothing under output\\", snapshot(OUTPUT) == before)


# ---- a hook that fails while recording never touches the converter
class Review:
    def __init__(self):
        self.items = []

    def flag(self, text, rows=None):
        self.items.append((text, rows))
        return "original result"


class Bad:
    ManualReview = Review

    @staticmethod
    def settle_duplicates(df, key_cols, warnings):
        return "kept as the original returns it"


record = {"flags": [], "shortened": {}, "grid_rows": None, "hook_errors": []}
mod = type("M", (), {"ManualReview": type("R", (Review,), {}), "settle_duplicates": Bad.settle_duplicates})
capture._install(mod, record)
review = mod.ManualReview()
got = review.flag("a note", None)
kept = mod.settle_duplicates(object(), ["x"], [])          # an object without columns: recording cannot work
check("hooks hand back exactly what the original returned, and a flag is recorded", got == "original result" and record["flags"][0]["text"] == "a note")
check("a recording problem is noted, never raised into the converter", kept == "kept as the original returns it")

# ---- triage
book = triage.load_book()
check("blockers.json loads: every rule's category exists and every pattern compiles", len(book["rules"]) > 10 and book["decisions"])
sbi = os.path.join(tmp, "sbi_upload.csv")
liberty = os.path.join(tmp, "liberty_upload.csv")


def write_upload(path, remarks):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["sub_product", "remarks"])
        for r in remarks:
            w.writerow(["1+1", r])


note_missing = "new_vehicle_makes 'X_MAKES' is not in the make / model master"
note_decline = "Decline Cluster :- A, B"
note_old = "a note the person explained long ago and nothing else"
note_unknown = "an entirely new wording nobody has sorted"
write_upload(sbi, [f"Manual Review Required: [{note_missing}] | [{note_decline}]", f"Manual Review Required: [{note_old}]",
                   f"Manual Review Required: [{note_unknown}]", f"Manual Review Required: [{note_missing}]", ""])
write_upload(liberty, ["Manual Review Required: [HCV3 upto 43.5T for the GEOs highlighted in green]"])
db = os.path.join(tmp, "app.db")
con = sqlite3.connect(db)
con.execute("create table rules (kind text, match_text text, data text, enabled int, created_at text)")
con.execute("insert into rules values ('kept_note', ?, null, 1, '2026-11-28 10:00')", (note_missing,))
con.execute("insert into rules values ('note_explanation', ?, null, 1, '2026-10-29 10:00')", (note_old,))
con.execute("insert into rules values ('kept_note', ?, null, 0, '2026-11-28 10:00')", (note_unknown,))        # switched off: not an answer
con.commit()
con.close()
out = os.path.join(tmp, "triage.xlsx")
buf = io.StringIO()
with contextlib.redirect_stdout(buf):
    got = triage.main(["--upload", f"sbi:{sbi}", "--upload", liberty, "--out", out, "--web-db", db])
by = {r["note"]: r for r in got}
check("triage: a missing master name is sorted, with its 2 rows", by[note_missing]["category"] == "missing_group" and by[note_missing]["rows_flagged"] == 2, by.get(note_missing))
check("triage: a 28 Nov 'keep flagged' answer is re-opened for the resolver", by[note_missing]["reopened"] == "yes" and "keep flagged" in by[note_missing]["earlier_ruling"])
check("triage: the SBI decline list is a code fix the resolver skips", by[note_decline]["category"] == "code_fix" and by[note_decline]["resolver"].startswith("skip") and not by[note_decline]["reopened"])
check("triage: an older explained note is not re-opened", by[note_old]["reopened"] == "" and by[note_old]["resolver"].startswith("skip"), by[note_old])
check("triage: an unknown wording is 'not sorted yet', never guessed; a switched-off answer does not count", by[note_unknown]["category"] == "unsorted" and by[note_unknown]["earlier_ruling"] == ""
      and "not sorted" in buf.getvalue(), by[note_unknown])
lib = [r for r in got if r["insurer"] == "liberty"]
check("triage: the insurer comes from the file's name; Liberty's green note carries the 30 Nov decision", lib and lib[0]["resolver"] == "skip: decided" and "43.5T" in lib[0]["earlier_ruling"], lib)
check("triage writes the workbook", os.path.exists(out))
p = subprocess.run([sys.executable, "-I", os.path.join(TOOLS, "triage.py"), "--upload", f"sbi:{sbi}", "--out", os.path.join(OUTPUT, "t.xlsx")], capture_output=True, text=True, timeout=120)
check("triage refuses to write into output\\", p.returncode != 0 and not os.path.exists(os.path.join(OUTPUT, "t.xlsx")), p.stderr[-300:])
current = [os.path.join(ROOT, "regression", "out", f"{c}.csv") for c in ("liberty_sep26", "magma_oct26", "rsa_gcv4w_v2_oct22", "rsa_pvtcar_oct26", "united_oct26", "shriram_nov26",
                                                                        "shriram_2w_oct26", "godigit_nov26", "sbi_nov26", "icici_cv_nov26", "icici_pc_tw_nov26", "indusind_nov26")]
if all(os.path.exists(c) for c in current):
    with contextlib.redirect_stdout(io.StringIO()):
        got = triage.main([x for c in current for x in ("--upload", c)] + ["--out", os.path.join(tmp, "all.xlsx"), "--web-db", "none"])
    new = [r["note"][:90] for r in got if r["category"] == "unsorted"]
    check("triage: every note of the current regression uploads is sorted", got and not new, new[:5])
else:
    print("(current regression uploads not all present: the full-coverage check is skipped)")
check("the whole suite wrote nothing under output\\", snapshot(OUTPUT) == before)

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
