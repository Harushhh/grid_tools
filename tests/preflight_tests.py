"""tools\\preflight: the pre-upload check, the month-over-month grid diff, the local-only check and the standing-note
reasons. Synthetic files in a temporary folder; the project's files are only read.
Run:  .venv\\Scripts\\python.exe tests\\preflight_tests.py"""
import contextlib
import csv
import io
import json
import os
import shutil
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools", "preflight"))
import helpers  # noqa: E402
import local_only_check  # noqa: E402
import mom_diff  # noqa: E402
import preflight_check as pf  # noqa: E402
import standing_notes  # noqa: E402
from openpyxl import Workbook  # noqa: E402

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def quiet(fn, *a):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        out = fn(*a)
    return out, buf.getvalue()


tmp = tempfile.mkdtemp(prefix="preflight-")

# ================================================================ the pre-upload check
module = helpers.load_script("liberty_grid_to_config.py")
check("the checker's 42 columns are the converters' upload contract", pf.COLUMNS == module.OUTPUT_COLUMNS)
master = os.path.join(tmp, "make_model_master.xlsx")
wb = Workbook()
wb.active.append(["ID", "MAKE MODEL NAME", "MAKE MODEL CLUSTER"])
for i, n in enumerate(["TATA", "Ashok", "GCV_4W_ALL", "Private_Car_ALL"], 1):
    wb.active.append([i, n, ""])
wb.save(master)
BASE = dict.fromkeys(pf.COLUMNS, "")
BASE.update(product="GCV 4W", sub_product="1+1", policy_type="New", fuel_type="Diesel", make_model_class="NA", new_vehicle_makes="TATA,Ashok", new_rto_list="AP",
            vehicle_age_min="0", vehicle_age_max="1", cc_min="0", cc_max="2500.01", sc_min="0", sc_max="999", tariff_min="0", tariff_max="100", is_ncb="Yes", is_cpa="No",
            is_zd="No", from_date="01/11/2026", to_date="30/11/2026", pi_od_rate="0", pi_tp_rate="0", pi_net_rate="30", po_od_rate="0", po_tp_rate="0", po_net_rate="23")


def card(**changes):
    row = dict(BASE)
    row.update({k: str(v) for k, v in changes.items()})
    return row


def write_csv(name, rows, columns=pf.COLUMNS):
    path = os.path.join(tmp, name)
    with open(path, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, columns, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return path


def findings(rows, names=("TATA", "Ashok", "GCV_4W_ALL", "Private_Car_ALL")):
    out, _ = pf.check_file(write_csv("u.csv", rows), set(names))
    return {(level, chk): (n, ex) for level, chk, n, ex in out.rows()}


def has(f, level, words):
    return any(lv == level and words in chk for lv, chk in f)


clean = [card(), card(vehicle_age_min=1, vehicle_age_max=5.01), card(vehicle_age_min=5.01, vehicle_age_max=99)]
path = write_csv("clean.csv", clean)
before = open(path, "rb").read()
code, text = quiet(pf.main, [path, "--master", master])
check("a clean upload passes (exit 0) and the contiguous 0-1, 1-5.01, 5.01-99 bands raise nothing", code == 0 and "WARNING" not in text and "HARD " not in text, text)
check("the checker never changes the file", open(path, "rb").read() == before)
f = findings([card(vehicle_age_min=5, vehicle_age_max=5)])
check("min not below max is HARD", has(f, "HARD", "vehicle_age range"), f)
f = findings([card(new_vehicle_makes="TATA,Ashook")])
check("a make not verbatim in the master is HARD, named", has(f, "HARD", "verbatim") and "Ashook" in str(f), f)
f = findings([card(new_vehicle_makes="New changes found, new mapping needs to be created: X"), card(new_vehicle_makes="", vehicle_age_min=1, vehicle_age_max=99)])
check("the new-mapping warning text and a blank make are HARD", has(f, "HARD", "new mapping") and has(f, "HARD", "blank"), f)
f = findings([card(product="TW", sub_product="1+5", pi_net_rate=0, pi_od_rate=15, po_net_rate=0, po_od_rate=8)])
check("an IRDA row (OD at 15 against the table) is allowed", has(f, "INFO", "IRDA") and not has(f, "WARNING", "routing"), f)
tw = dict(product="TW", sub_product="1+5", pi_net_rate=0, pi_od_rate=13, po_net_rate=0, po_od_rate=6)
f = findings([card(**tw)])
check("OD at 13 against the table is a warning when no note modifier covers the row", has(f, "WARNING", "routing") and "OD 13" in str(f), f)
f = findings([card(**tw, insurance_company="MAGMA HDI GENERAL INSURANCE CO LTD", is_cpa="Yes")])
check("Magma two-wheeler with CPA: 13 = the IRDA base less the grid's CPA note, allowed (the person, 30 Nov 2026)", has(f, "INFO", "note modifier") and not has(f, "WARNING", "routing"), f)
f = findings([card(**tw, insurance_company="MAGMA HDI GENERAL INSURANCE CO LTD", is_cpa="No"), card(**{**tw, "pi_od_rate": 12, "po_od_rate": 5}, insurance_company="MAGMA HDI GENERAL INSURANCE CO LTD", is_cpa="Yes", vehicle_age_min=1, vehicle_age_max=99),
              card(**tw, insurance_company="SHRIRAM GENERAL INSURANCE CO LTD", is_cpa="Yes", vehicle_age_min=2, vehicle_age_max=3)])
check("the modifier covers only its insurer, its condition and its cut (CPA No, a 12, another insurer stay warnings)", f.get(("WARNING", "rate column differs from the routing table"), (0,))[0] == 3, f)
f = findings([card(sub_product="STP", pi_net_rate=0, po_net_rate=0, pi_tp_rate=20, po_tp_rate=13, is_ncb="NA", is_zd="NA"),
              card(product="Private Car", sub_product="1+3", new_vehicle_makes="Private_Car_ALL", pi_net_rate=0, po_net_rate=0, pi_od_rate=20, po_od_rate=13),
              card(sub_product="SAOD", pi_net_rate=0, po_net_rate=0, pi_od_rate=20, po_od_rate=13)])
check("STP on TP, Private Car 1+3 on OD and SAOD on OD follow the table", not has(f, "WARNING", "routing"), f)
f = findings([card(product="Private Car", sub_product="1+1", new_vehicle_makes="Private_Car_ALL")])
check("Private Car 1+1 on Net differs from the table", has(f, "WARNING", "routing"), f)
f = findings([card(po_net_rate=25), card(sub_product="STP", pi_net_rate=0, po_net_rate=0, pi_tp_rate=5, po_tp_rate=0, vehicle_age_min=1, vehicle_age_max=99)])
check("payout not payin - 7 is a warning; floor 0 is accepted", f.get(("WARNING", "po_net_rate is not pi_net_rate - 7 (floor 0)"), (0,))[0] == 1 and not has(f, "WARNING", "po_tp_rate"), f)
check("an STP row without NA in is_ncb / is_zd is a warning", has(f, "WARNING", "STP row"), f)
f = findings([card(fuel_type="Petrol / CNG"), card(sub_product="1+1 & SAOD", vehicle_age_min=1, vehicle_age_max=99)])
check("combined values are listed", has(f, "WARNING", "combined value in fuel_type") and has(f, "WARNING", "combined value in sub_product"), f)
f = findings([card(vehicle_age_min=0, vehicle_age_max=5.01), card(vehicle_age_min=1, vehicle_age_max=99)])
check("overlapping age bands of one card are listed", has(f, "WARNING", "overlap"), f)
f = findings([card(vehicle_age_min=0, vehicle_age_max=1), card(vehicle_age_min=5.01, vehicle_age_max=99)])
check("a gap between the age bands of one card is listed", has(f, "WARNING", "gap"), f)
f = findings([card(), card(pi_net_rate=31, po_net_rate=24)])
check("the same card written twice is listed", has(f, "WARNING", "more than once"), f)
f = findings([card(tariff_max=70.01), card(vehicle_age_min=1, vehicle_age_max=99, tariff_max=60.01), card(vehicle_age_min=0, vehicle_age_max=1, tariff_min=70.01, tariff_max=80.01, pi_net_rate=20, po_net_rate=13)])
check("a discount band that differs by age is not a gap, and two bands of one age are not a repeated card", not has(f, "WARNING", "gap") and not has(f, "WARNING", "more than once"), f)
f = findings([card(pi_net_rate=-1, po_net_rate=0)])
check("a negative rate is HARD", has(f, "HARD", "negative"), f)
code, text = quiet(pf.main, [write_csv("short.csv", [card()], pf.COLUMNS[:-1]), "--master", master])
check("a wrong column list is HARD (exit 2)", code == 2 and "42-column" in text, text)


# ================================================================ the month-over-month diff
def grid(path, month, note, cluster_codes, hidden_value, extra_make=None):
    wb = Workbook()
    ws = wb.active
    ws.title = f"GRID {month}'26"
    ws.append([f"Broker grid from 1st {month} 26", None, None, None])
    ws.append(["State", "Product", "Comp", "SATP"])
    ws.append(["DELHI", "GCV 4W", 30, 20])
    ws.append(["GOA", "GCV 4W", 25, 15])
    ws.append([hidden_value, "SECRET HIDDEN ROW", 99, 99])
    ws.row_dimensions[5].hidden = True
    ws.append([None, note])
    if extra_make:
        ws.append([None, extra_make])
    hidden = wb.create_sheet("old notes")
    hidden.append([f"hidden sheet text for {month} that must never be compared at all"])
    hidden.sheet_state = "hidden"
    rto = wb.create_sheet("RTO mapping")
    rto.append(["RTO Code", "Cluster"])
    for cluster, codes in cluster_codes.items():
        for code in codes:
            rto.append([code, cluster])
    wb.save(path)


north = [f"DL{i:02d}" for i in range(1, 15)]
south = [f"KA{i:02d}" for i in range(1, 15)]
old, new = os.path.join(tmp, "oct.xlsx"), os.path.join(tmp, "nov.xlsx")
grid(old, "Oct", "PO will be reduced by 2% for school buses", {"North": north, "South": south}, "only in October")
grid(new, "Nov", "PO will be reduced by 3% for school buses", {"North": north[:-1], "South": south + [north[-1]]}, "only in November",
     extra_make="Tata Ace is declined in Delhi")
found, _ = quiet(mom_diff.compare, old, new)
changes, skipped, mapped = found
flat = json.dumps(changes)
check("a changed number inside a note is an edited note", any(k == "edited" and "[2% -> 3%]" in w for k, _, w in changes["Notes"]), changes["Notes"])
check("a new make condition is listed", any(k == "new" and "Tata Ace" in w for k, _, w in changes["Make conditions"]), changes["Make conditions"])
check("a code that moves between clusters is a mapping change for both", sum(1 for k, _, w in changes["RTO mappings"] if k == "codes changed" and "DL14" in w) == 2, changes["RTO mappings"])
check("hidden rows and hidden sheets are ignored and counted", "SECRET" not in flat and "hidden sheet text" not in flat and skipped["new"]["hidden rows with data"] == 1
      and skipped["new"]["hidden sheets"] == 1, (skipped, flat[:300]))
check("a new month in a title or heading is not a new sheet or heading", not any(k in ("new sheet", "sheet gone") for k, _, _ in changes["Sheets"]) and not changes["Headings"],
      (changes["Sheets"], changes["Headings"]))
check("the rows are matched by their labels: nothing new or gone", not changes["Rows"], changes["Rows"])
same, _ = quiet(mom_diff.compare, new, new)
check("a grid compared with itself shows no change", all(not v for v in same[0].values()), {k: v[:2] for k, v in same[0].items() if v})
report = os.path.join(tmp, "diff.xlsx")
quiet(mom_diff.main, [old, new, "--report", report])
check("the diff writes its report", os.path.exists(report))
try:
    quiet(mom_diff.read, os.path.join(tmp, "circular.pdf"))
    stopped = False
except SystemExit as e:
    stopped = "only Excel" in str(e)
check("a PDF is refused plainly, never half read", stopped)

# ================================================================ the local-only check
env = os.path.join(tmp, ".env")


def settings(text, process=None):
    with open(env, "w", encoding="utf-8") as fh:
        fh.write(text)
    return local_only_check.check_settings(env, process or {})


p, n = settings("ADVISOR=1\nADVISOR_PROVIDER=openai\nADVISOR_API_KEY=sentinel-key-123\nADVISOR_AUTO_APPLY=1\n")
check("a hosted advisor with auto-apply is a problem (the default host of the provider)", any("api.groq.com" in x for x in p) and any("auto-apply" in x for x in p), (p, n))
check("a key never appears in what is reported", "sentinel" not in str(p) + str(n))
p, n = settings("ADVISOR=0\nADVISOR_API_KEY=sentinel-key-123\nADVISOR_AUTO_APPLY=0\n")
check("ADVISOR=0 is off, whatever keys are set", not p and any("off" in x for x in n), (p, n))
p, n = settings("ADVISOR=1\nADVISOR_PROVIDER=openai\nADVISOR_BASE_URL=http://127.0.0.1:8080/v1\nADVISOR_API_KEY=local\n")
check("a model on this machine is allowed", not p and any("this machine" in x for x in n), (p, n))
p, n = settings("ADVISOR=0\n", {"ADVISOR": "1", "ANTHROPIC_API_KEY": "sentinel"})
check("the process environment wins over the file, as in the app", any("api.anthropic.com" in x for x in p), (p, n))
p, n = settings("ADVISOR=1\nADVISOR_BASE_URL=http://localhost:1\nADVISOR_API_KEY=a\nADVISOR_FALLBACK_API_KEY=b\n")
check("a hosted fallback is a problem even when the first model is local", any("fallback" in x for x in p), (p, n))
code_root = os.path.join(tmp, "proj")
os.makedirs(code_root)
with open(os.path.join(code_root, "x_to_config.py"), "w", encoding="utf-8") as fh:
    fh.write("import anthropic\nURL = 'https://api.openai.com/v1'\n")
p, n, files = local_only_check.check_code(code_root)
check("hosted code in a runtime script is a problem", files == 1 and p and "api.openai.com" in p[0] and "anthropic" in p[0], (p, n))
p, n, files = local_only_check.check_code(ROOT)
check("the project's runtime code holds no hosted channel except the gated advisor", not p and any("advisor.js" in x for x in n), p)

# ================================================================ standing notes that hold a number
rows = standing_notes.survey()
check("every standing note of the converters that holds a number carries a reason or is on the list", rows and all(r[2] is not None for r in rows), [r[:2] for r in rows if r[2] is None])
fake = os.path.join(tmp, "fake")
os.makedirs(fake)
with open(os.path.join(fake, "z_to_config.py"), "w", encoding="utf-8") as fh:
    fh.write('STANDING_NOTES = [\n    "Title of the grid",\n    "Payout reduces by 2% for old vehicles",\n    "Covered " "by 5 rules",\n]\nSTANDING_WHY = {STANDING_NOTES[2]: "x"}\n')
reviewed = os.path.join(fake, "reviewed.json")
found = standing_notes.survey(fake, reviewed)
check("a new numeric standing note without a reason is caught; a STANDING_WHY entry counts", [r[1] for r in found if r[2] is None] == ["Payout reduces by 2% for old vehicles"] and len(found) == 2, found)
standing_notes.record_new(found, reviewed)
check("recording lists it as not yet reviewed", all(r[2] for r in standing_notes.survey(fake, reviewed))
      and standing_notes.survey(fake, reviewed)[0][2].startswith(standing_notes.NOT_REVIEWED), standing_notes.survey(fake, reviewed))

# ================================================================ the playbook
here, there = os.path.join(ROOT, "docs", "master-playbook.md"), os.path.join(ROOT, "reviews", "MASTER_PLAYBOOK.md")


def rules(path):
    with open(path, encoding="utf-8") as fh:
        text = fh.read()
    return text[text.index("## Rules"):text.index("## Open points")].split()


check("docs\\master-playbook.md holds the rules and its open points", os.path.exists(here) and rules(here))
if os.path.exists(there):
    check("reviews\\MASTER_PLAYBOOK.md holds the same rules word for word", rules(here) == rules(there))

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
