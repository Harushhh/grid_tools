"""tools\\feedback: the testing team's feedback loop on synthetic files - verdicts against the grid, the approval gate,
the three stores, replay and verify. Everything is written to a temporary folder; nothing under output\\.
Run:  .venv\\Scripts\\python.exe tests\\feedback_tests.py"""
import contextlib
import csv
import io
import json
import os
import shutil
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for folder in ("feedback", "preflight", "insurer_review", "edge_cases"):
    sys.path.insert(0, os.path.join(ROOT, "tools", folder))
import gridcheck as gc  # noqa: E402
import loop  # noqa: E402
import preflight_check as pf  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def run(*args):
    """(exit code or message, printed text) of loop.main, never a crash of the suite"""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        try:
            code = loop.main(list(args))
        except SystemExit as e:
            code = str(e)
    return code, buf.getvalue()


tmp = tempfile.mkdtemp(prefix="feedback-")
masters = os.path.join(tmp, "master")
os.makedirs(masters)


def book(path, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(r)
    wb.save(path)


book(os.path.join(masters, "make_model_master.xlsx"), {"m": [["ID", "MAKE MODEL NAME", "MAKE MODEL CLUSTER"]] + [[i, n, ""] for i, n in
     enumerate(["TATA", "Mahindra", "Mahindra_ex_Bolero", "GCV_4W_ALL", "TATA_NEW"], 1)]})
book(os.path.join(masters, "rto_master.xlsx"), {"r": [["ID", "RTO NAME", "RTO CLUSTER"], [1, "AP", "AP01"], [2, "DL", "DL01"]]})
grid = os.path.join(tmp, "grid.xlsx")
book(grid, {"GRID NOV": [["State", "Product", "% PO", "Remarks"],
                         ["AP", "GCV 4W", 30, "Mahindra Except Bolero model"],
                         ["DL", "GCV 4W", 35, ""],
                         ["AP", "PCV 4W", 40, "for NIL dep cases payout is 42.5"]]})
BASE = dict.fromkeys(pf.COLUMNS, "")
BASE.update(insurance_company="SHRIRAM GENERAL INSURANCE CO LTD", product="GCV 4W", sub_product="1+1", policy_type="Renew", fuel_type="Diesel", make_model_class="NA",
            new_vehicle_makes="TATA", new_rto_list="AP", vehicle_age_min="0", vehicle_age_max="99", cc_min="0", cc_max="99999", sc_min="0", sc_max="999",
            pi_od_rate="0", pi_tp_rate="0", pi_net_rate="30", po_od_rate="0", po_tp_rate="0", po_net_rate="23", tariff_min="0", tariff_max="100", is_ncb="NA", is_cpa="No",
            is_zd="NA", from_date="01/11/2026", to_date="30/11/2026", pi_type="On Net")


def card(**changes):
    row = dict(BASE)
    row.update({k: str(v) for k, v in changes.items()})
    return row


def write_csv(path, rows):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, pf.COLUMNS)
        w.writeheader()
        w.writerows(rows)
    return path


bolero = card(new_vehicle_makes="Mahindra_ex_Bolero")
rate = card(new_rto_list="DL", pi_net_rate=35, po_net_rate=28)
both = card(product="PCV 4W", sub_product="STP", pi_net_rate=0, po_net_rate=0, pi_tp_rate=40, po_tp_rate=33)
removed = card(new_rto_list="DL", new_vehicle_makes="GCV_4W_ALL", pi_net_rate=35, po_net_rate=28)
stp = card(sub_product="STP", pi_net_rate=0, po_net_rate=0, pi_tp_rate=35, po_tp_rate=28, new_rto_list="DL")
rename = card(new_vehicle_makes="TATA", vehicle_age_min="0", vehicle_age_max="5.01", cc_max="2500.01")
ours = [bolero, rate, both, removed, stp, rename]
theirs = [dict(bolero, new_vehicle_makes="Mahindra"), dict(rate, pi_net_rate="36", po_net_rate="29"), dict(both, pi_tp_rate="42.5", po_tp_rate="35.5"),
          dict(stp, is_ncb="Yes"), dict(rename, new_vehicle_makes="TATA_NEW"), card(new_rto_list="AP", new_vehicle_makes="TATA", cc_min="2500.01")]
generated = write_csv(os.path.join(tmp, "shriram_generated.csv"), ours)
corrected = write_csv(os.path.join(tmp, "shriram_corrected.csv"), theirs)
capture = os.path.join(tmp, "capture")
os.makedirs(capture)
write_csv(os.path.join(capture, "upload.csv"), ours)
rows_of = {"2": {"state": "AP", "product": "GCV 4W", "po": "30", "uw": "Mahindra Except Bolero model"}, "3": {"state": "DL", "product": "GCV 4W", "po": "35"},
           "4": {"state": "AP", "product": "PCV 4W", "po": "40", "uw": "for NIL dep cases payout is 42.5"}}
with open(os.path.join(capture, "records.json"), "w", encoding="utf-8") as fh:
    json.dump({"grid_rows": {"check": [], "positions": [[[g], []] for g in ("2", "3", "4", "3", "3", "2")]}, "grid_content": rows_of}, fh)

out = os.path.join(tmp, "review")
code, text = run("review", "--corrected", corrected, "--generated", generated, "--grid", grid, "--out", out, "--insurer", "shriram", "--master", masters)
check("an insurer with two converters needs to be told which one made our upload", "--script" in str(code), code)
with open(os.path.join(capture, "records.json"), encoding="utf-8") as fh:
    record = json.load(fh)
with open(os.path.join(capture, "records.json"), "w", encoding="utf-8") as fh:
    json.dump(dict(record, script="shriram_broker_grid_to_config.py"), fh)
code, text = run("review", "--corrected", corrected, "--generated", generated, "--grid", grid, "--capture", capture, "--out", out, "--insurer", "shriram", "--master", masters)
check("review runs, takes the converter from the capture and traces grid rows", code == 0 and "traced grid rows" in text, (code, text))
with open(os.path.join(out, "review.json"), encoding="utf-8") as fh:
    data = json.load(fh)


def cluster(column=None, kind=None, product=None, theirs=None):
    for c in data["clusters"]:
        if (column is None or c["column"] == column) and (kind is None or c["kind"] == kind) and \
           (product is None or c["rows"][0]["card"]["product"] == product) and (theirs is None or c["rows"][0]["theirs"] == theirs):
            return c
    return {"verdict": "missing", "id": "?", "keeps": "", "rows": [{"why": ""}], "playbook": ""}


c_bolero = cluster("new_vehicle_makes", theirs="Mahindra")
c_rate = cluster("pi_net_rate")
c_both = cluster("pi_tp_rate")
c_stp = cluster("is_ncb")
c_new = cluster("new_vehicle_makes", theirs="TATA_NEW")
c_gone = cluster(kind="only_generated")
c_add = cluster(kind="only_verified")
check("a make group that drops 'Bolero', which the grid row says: likely a tester slip", c_bolero["verdict"] == "likely a tester slip", c_bolero)
check("a rate the grid row does not write, where it writes ours: likely a tester slip", c_rate["verdict"] == "likely a tester slip", c_rate)
check("a rate where the grid writes both: check", c_both["verdict"] == "check" and "both" in c_both["rows"][0]["why"], c_both)
check("NCB on an STP row breaks a rule, with the playbook warning", c_stp["verdict"] == "breaks a rule" and "STP" in c_stp["playbook"], c_stp)
check("a rename to a master name: their valid choice, and an approval would make a rule", c_new["verdict"] == loop.VALID_NAME and "rename rule" in c_new["keeps"], c_new)
check("a removed card is raised as a check about 0% rows", c_gone["verdict"] == "check" and "0%" in c_gone["rows"][0]["why"], c_gone)
check("an added card found only by labels is never called supported", c_add["verdict"] == "check", c_add)
check("the date format of a portal export is not reported as a playbook problem", all("date" not in c["playbook"] for c in data["clusters"]))
check("a label-search match never takes a side", gc.judge("pi_net_rate", "30", "36", {}, gc.Evidence("label search", [36]), None)[0] == gc.UNSURE)
check("a payout that is not payin - 7 breaks a rule", gc.judge("po_net_rate", "23", "25", {"pi_net_rate": "30"}, gc.Evidence("traced grid row", []), None)[0] == gc.BREAKS)

# ---- the approval gate
sheet = os.path.join(out, "corrections.xlsx")


def decide(choices):
    wb = load_workbook(sheet)
    ws = wb["Corrections"]
    head = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        pick = choices.get(row[head.index("id")].value, ("", ""))
        row[head.index("DECISION")].value, row[head.index("your note")].value = pick
    wb.save(sheet)


store_dir = os.path.join(tmp, "store")
args = ["apply", "--review", sheet, "--store", store_dir, "--master", masters]
code, text = run(*args)
check("with no decision filled, nothing is kept", "nothing to keep" in text and not os.path.exists(store_dir), (code, text))
decide({c_new["id"]: ("aprove", "")})
code, text = run(*args)
check("an unknown decision stops, nothing applied", "STOPPED" in str(code) and not os.path.exists(store_dir), code)
decide({c_new["id"]: ("approve", ""), c_stp["id"]: ("approve", "")})
code, text = run(*args)
check("approving a change that breaks a rule without a note stops everything", "note" in str(code) and not os.path.exists(store_dir), code)
decide({c_new["id"]: ("approve", ""), c_both["id"]: ("approve", "nil dep"), c_stp["id"]: ("slip", "typed by mistake"), c_gone["id"]: ("later", "")})
code, text = run(*args, "--dry-run")
check("--dry-run says what would be kept and writes nothing", "[dry run]" in text and not os.path.exists(store_dir), (code, text))
code, text = run(*args)
check("apply keeps the decisions", code == 0 and "rename rule" in text and "converter rule" in text, (code, text))
rules = json.load(open(os.path.join(store_dir, "rules", "shriram.json"), encoding="utf-8"))["rules"]
memory = [json.loads(line) for line in open(os.path.join(store_dir, "memory", "corrections.jsonl"), encoding="utf-8")]
cases = sorted(os.listdir(os.path.join(store_dir, "cases", "shriram")))
check("one rename rule, only for the approved name change (never a rate)", [(r["column"], r["from"], r["to"]) for r in rules] == [("new_vehicle_makes", "TATA", "TATA_NEW")], rules)
check("the memory holds both approvals and the slip, with grid evidence", sorted(m["decision"] for m in memory) == ["approve", "approve", "slip"] and all(m["examples"][0]["evidence"] for m in memory), memory)
check("tests for the approvals only: a rename test and a waiting converter test", len(cases) == 2, cases)
code, text = run(*args)
check("applying the same review again replaces, never duplicates", len(json.load(open(os.path.join(store_dir, "rules", "shriram.json"), encoding="utf-8"))["rules"]) == 1
      and sum(1 for _ in open(os.path.join(store_dir, "memory", "corrections.jsonl"), encoding="utf-8")) == 3, text)

# ---- replay and verify
upload = write_csv(os.path.join(tmp, "next_month.csv"), [card(new_vehicle_makes="TATA"), card(new_vehicle_makes="TATA", product="PCV 4W"), card(new_vehicle_makes="Mahindra")])
before = open(upload, "rb").read()
target = os.path.join(tmp, "replayed.csv")
code, text = run("replay", "--insurer", "shriram", "--upload", upload, "--out", target, "--store", store_dir, "--master", masters)
got = list(csv.DictReader(open(target, encoding="utf-8")))
check("replay renames only the rows of the rule's product and sub_product, in a new file", [r["new_vehicle_makes"] for r in got] == ["TATA_NEW", "TATA", "Mahindra"] and open(upload, "rb").read() == before, got)
code, text = run("replay", "--insurer", "shriram", "--upload", upload, "--out", target, "--store", store_dir, "--master", masters)
check("replay never overwrites an existing file", "STOPPED" in str(code), code)
code, text = run("replay", "--insurer", "shriram", "--upload", upload, "--out", os.path.join(ROOT, "output", "x_replay.csv"), "--store", store_dir, "--master", masters)
check("replay refuses output\\", "output" in str(code) and not os.path.exists(os.path.join(ROOT, "output", "x_replay.csv")), code)
code, text = run("review", "--corrected", corrected, "--generated", generated, "--grid", grid, "--out", os.path.join(ROOT, "output", "_feedback"), "--insurer", "shriram", "--master", masters)
check("review refuses output\\", "output" in str(code) and not os.path.exists(os.path.join(ROOT, "output", "_feedback")), code)
with open(os.path.join(store_dir, "cases", "shriram", cases[0]), encoding="utf-8") as fh:
    check("every test records the converter to rebuild with", json.load(fh)["script"] == "shriram_broker_grid_to_config.py")
code, text = run("verify", "--store", store_dir, "--master", masters)
check("verify: the rename test holds, the converter test waits", code == 0 and "holds" in text and "waits" in text, (code, text))
os.remove(os.path.join(store_dir, "rules", "shriram.json"))
code, text = run("verify", "--store", store_dir, "--master", masters)
check("verify fails when an enforced rule no longer gives the approved cards", code == 1 and "FAILS" in text, (code, text))
check("card_holds: a waiting card is satisfied only by the same key with the tester's value",
      loop.card_holds({"kind": "value_change", "column": "pi_tp_rate", "after": theirs[2], "before": ours[2]}, [theirs[2]], ["product", "sub_product", "new_rto_list"]) is None
      and loop.card_holds({"kind": "value_change", "column": "pi_tp_rate", "after": theirs[2], "before": ours[2]}, [ours[2]], ["product", "sub_product", "new_rto_list"]) == "another value")

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
