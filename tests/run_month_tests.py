"""run_month.py, the approval queue (tools\\approval) and --ingest-qa (PLAN_90_AUTOMATION.md, Phase 4).

Every store is a temporary one (GRID_RUNS_DIR, GRID_REGISTRY_FILE, GRID_FEEDBACK_STORE, a GRID_WEB_DB that does not exist), master names come from the exported workbooks and
nothing is published: the end of the suite checks that output\\ and registry\\ are as they were.  Most checks drive a stand-in converter that speaks the same service-mode files
as a real one; the last part drives the real Shriram broker converter on its regression grid (left out when that grid is not on this computer)."""
import collections
import contextlib
import csv
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for path in (os.path.join(ROOT, "tools", "preflight"), os.path.join(ROOT, "tools"), ROOT):
    sys.path.insert(0, path)

TMP = tempfile.mkdtemp(prefix="run_month_tests_")


def stores(name="main"):
    """point every store at a folder of its own"""
    base = os.path.join(TMP, name)
    os.environ.update(GRID_RUNS_DIR=os.path.join(base, "runs"), GRID_REGISTRY_FILE=os.path.join(base, "registry.json"),
                      GRID_FEEDBACK_STORE=os.path.join(base, "feedback"), GRID_WEB_DB=os.path.join(base, "no-app.db"))
    os.makedirs(base, exist_ok=True)
    return base


stores()
os.environ["GRID_MASTER_SOURCE"] = "excel"
for name in ("GRID_MASTER_DIR", "GRID_RTO_NAMES"):
    os.environ.pop(name, None)

import preflight_check                                            # noqa
import run_month                                                  # noqa
from approval import board, config, decide, masters, runstore      # noqa
from approval.ledger import Ledger                                 # noqa
from registry import migrate_legacy, registry                      # noqa

results = []


def check(name, cond, detail=""):
    results.append(bool(cond))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {str(detail)[:400]}"))


def fingerprint(path):
    if not os.path.isfile(path):
        return "absent"
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def listing(folder):
    return sorted((os.path.relpath(os.path.join(d, f), folder), os.path.getsize(os.path.join(d, f)), os.stat(os.path.join(d, f)).st_mtime_ns)
                  for d, _, files in os.walk(folder) for f in files)


BEFORE = (listing(os.path.join(ROOT, "output")), fingerprint(os.path.join(ROOT, "registry", "rules_registry.json")))


def cli(*argv):
    """(exit code, everything it printed)"""
    said = io.StringIO()
    with contextlib.redirect_stdout(said):
        code = run_month.main(list(argv))
    return code, said.getvalue()


def refused(call, words):
    try:
        call()
    except config.ApprovalError as e:
        return words.lower() in str(e).lower() or str(e)
    return "it was accepted"


def read_rows(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def read_text(path):
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def write_text(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    return path


def pending(kind=None):
    return [i for i in board.view()["items"] if kind is None or i["kind"] == kind]


def item_titled(words, show="all"):
    return next(i for i in board.view(show)["items"] if words in i["title"])


def choose(item_id, action, **kw):
    item, run = board.find(item_id)
    return decide.decide(item, action, run=run, names=masters.Names(), **kw)


def entries(section):
    reg = registry.Registry.load(os.environ["GRID_REGISTRY_FILE"], missing_ok=True)
    return [e for _, sec, e in reg.entries() if sec == section]


# ------------------------------------------------------------------ the stand-in converter
FAKE = r'''
import argparse, csv, json, os, re, sys

p = argparse.ArgumentParser()
p.add_argument("--no-prompt", action="store_true")
for option in ("--from-date", "--to-date", "--out", "--grid"):
    p.add_argument(option)
a = p.parse_args()


def channel(name, default):
    path = os.environ.get(name)
    if path and os.path.isfile(path):
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    return default


def save(name, data):
    with open(os.environ[name], "w", encoding="utf-8") as fh:
        json.dump(data, fh)


def fold(text):
    return re.sub(r"\d+", "#", str(text)).strip().lower()


with open(a.grid, encoding="utf-8") as fh:
    told = json.load(fh)
if told.get("fail"):
    sys.exit("boom: the stand-in converter was told to fail")
answers = {x["id"]: x for x in channel("GRID_ANSWERS_FILE", {}).get("answers", [])}
column = "Payout A"
if told.get("ask"):
    if "q-payout" not in answers:
        save("GRID_QUESTIONS_FILE", {"questions": [{"id": "q-payout", "fp": "fake-fp-payout", "kind": "choose", "status": "pending", "multi": False,
                                                    "problem": "Two payout columns look alike", "question": "Which column holds the payout?",
                                                    "options": [{"n": 1, "label": "Payout A"}, {"n": 2, "label": "Payout B"}]}]})
        sys.exit(3)
    column = {1: "Payout A", 2: "Payout B"}[answers["q-payout"]["pick"][0]]
aliases = channel("GRID_ALIASES_FILE", {})
quiet = {fold(t) for t in channel("GRID_STANDING_NOTES_FILE", [])}
used, silenced, rows, seen, flagged = [], [], [], [], 0
NOTES = [["Special deal for 3 yrs only"], ["Special deal for 5 yrs only"], ["Hazardous goods need approval"], ["Subject to inspection by branch"], []]
for number, notes in enumerate(NOTES):
    row = dict.fromkeys(COLUMNS, "")
    row.update(insurance_company="STAND-IN", product="Private Car", sub_product="Comprehensive", vehicle_age_min="0", vehicle_age_max="5", cc_min="0", cc_max="1000",
               sc_min="0", sc_max="10", tariff_min="0", tariff_max="100", pi_od_rate="20", po_od_rate="13", is_ncb="Yes", is_zd="No", new_vehicle_makes="ALL MAKES",
               new_rto_list="ALL RTO", from_date=a.from_date, to_date=a.to_date, add_tnc=f"row {number} from {column}")
    if number == 2:
        name = "ZZ NOWHERE"
        target = (aliases.get("rto") or {}).get(name)
        row["new_rto_list"] = target or name
        if target:
            used.append({"name": name, "written": target, "rows": 1})
        else:
            notes = notes + [f"new_rto_list '{name}' is not in the RTO master"]
    left = [n for n in notes if fold(n) not in quiet]
    silenced += [n for n in notes if fold(n) in quiet]
    if left:
        row["remarks"] = "Manual Review Required: [" + "] | [".join(left) + "]"
        flagged += 1
        seen += left
    if number == 4 and os.path.exists(a.grid + ".drift"):
        row["pi_od_rate"] = "21"
    if number == 4 and told.get("negative"):
        row["pi_od_rate"] = "-1"
    rows.append(row)
with open(a.out, "w", encoding="utf-8-sig", newline="") as fh:
    writer = csv.DictWriter(fh, COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
save("GRID_REPORT_FILE", {"csv": os.path.basename(a.out), "review": "", "rows": len(rows), "flagged": flagged, "notes": [{"note": n, "grid_note": ""} for n in seen],
                          "warnings": [], "aliases_used": used, "notes_silenced": silenced})
'''
FAKE_PATH = write_text(os.path.join(TMP, "stand_in.py"), f"COLUMNS = {preflight_check.COLUMNS!r}\n{FAKE}")
FAKE_CONV = {"id": "stand_in", "insurer": "shriram", "file": FAKE_PATH, "inputs": [{"option": "--grid", "required": True}], "ref_option": None, "cases": [],
             "output_folder": "output\\stand_in", "prefix": "STANDIN"}
DATES = ("--from-date", "01/12/2026", "--to-date", "31/12/2026")


def grid(name, **told):
    return write_text(os.path.join(TMP, "grids", f"{name}.json"), json.dumps(told))


# ------------------------------------------------------------------ 1 wrong commands change nothing
code, said = cli("nobody", "x.xlsx", *DATES)
check("an unknown insurer is a wrong command", code == run_month.USAGE and "no converter" in said, (code, said))
code, said = cli("shriram", "x.xlsx", *DATES)
check("two converters of one insurer: say which, never guess", code == run_month.USAGE and "--script" in said, (code, said))
code, said = cli("shriram", "--script", "shriram_broker", "x.xlsx", "--from-date", "31/02/2026", "--to-date", "31/12/2026")
check("a date that does not exist is refused", code == run_month.USAGE and "calendar date" in said, (code, said))
code, said = cli("shriram", "--script", "shriram_broker", *DATES)
check("no grid file is a wrong command", code == run_month.USAGE and "grid file" in said, (code, said))
code, said = cli("shriram", "--script", "shriram_broker", "x.xlsx", *DATES, "--", "--password", "secret-word")
check("a password on the command line is refused and never echoed", code == run_month.USAGE and "never stored" in said and "secret-word" not in said, (code, said))
code, said = cli("shriram", "--script", "shriram_broker", "x.xlsx", *DATES, "--", "--out", "elsewhere.csv")
check("run_month's own converter options are refused", code == run_month.USAGE and "--out" in said, (code, said))
code, said = cli("shriram", "--script", "shriram_broker", "x.xlsx", *DATES, "--run-dir", os.path.join(ROOT, "output", "never"))
check("a run folder inside output\\ is refused", code == run_month.USAGE and "output" in said and not os.path.exists(os.path.join(ROOT, "output", "never")), (code, said))
code, said = cli("--resume", "shriram")
check("resume without a run says so", code == run_month.USAGE and "no run" in said, (code, said))
check("the registry was not created by wrong commands", not os.path.exists(os.environ["GRID_REGISTRY_FILE"]))

# ------------------------------------------------------------------ 2 a question stops the run; only a person's answer goes back in
real_converter = config.converter
config.converter = lambda insurer, script=None: dict(FAKE_CONV)
asking = grid("asking", ask=True)
code, said = cli("shriram", asking, *DATES, "--no-triage", "--final")
run = runstore.Run(os.path.join(config.runs_root(), "2026-12", "stand_in"))
check("an unanswered question pauses the run even with --final", code == run_month.WAITING and "needs 1 answer" in said, (code, said))
check("run.json says it waits for answers", run.state()["status"] == "waiting_answers", run.state().get("status"))
queue = pending()
check("the question is the one item of the queue", [i["kind"] for i in queue] == ["question"], [i["kind"] for i in queue])
question = queue[0]
check("a question cannot be kept flagged or escalated", bool(question["actions"]["keep_flagged"]) and bool(question["actions"]["escalate"]) and not question["actions"]["permanent"],
      question["actions"])
check("an option that does not exist is refused", refused(lambda: choose(question["id"], "permanent", value={"pick": [3]}), "choose one") is True)
check("a refused choice writes nothing", not os.path.exists(os.environ["GRID_REGISTRY_FILE"]))
choose(question["id"], "permanent", value={"pick": [2]})
answered = entries("qa_overrides")
check("the answer is a registry rule approved by the user", len(answered) == 1 and answered[0]["approved"]["by"] == "user" and answered[0]["data"]["answer"]["labels"] == ["Payout B"],
      answered)
check("an answered question leaves the queue", pending() == [], pending())

# ------------------------------------------------------------------ 3 the draft, its items, the four choices
before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
code, said = cli("shriram", "--resume", "--no-triage")
draft = read_rows(run.state()["draft"]["upload"])
check("resume gives the approved answer to the converter and pauses on the flags", code == run_month.WAITING and draft[0]["add_tnc"].endswith("Payout B"), (code, said))
check("the pause names the open decisions and their rows", "Waiting for you: 4 decision(s) on 4 flagged row(s)" in said, said)
check("a resume writes no rule", fingerprint(os.environ["GRID_REGISTRY_FILE"]) == before)
queue = pending()
by_title = {i["title"]: i for i in queue}
special = next((i for i in queue if i["title"].startswith("Special deal")), None)
check("wordings that differ only in a number are one decision", special is not None and special["rows"] == 2 and len(special["wordings"]) == 2, by_title.keys())
check("the largest decision comes first", next(iter(queue))["rows"] == 2, [(i["title"], i["rows"]) for i in queue])
name = next(i for i in queue if i["kind"] == "name")
check("a missing group name is a name item of its own", name["name"] == "ZZ NOWHERE" and name["name_kind"] == "rto" and name["column"] == "new_rto_list", name)
everything = board.view("all")["items"]
check("the answered question is kept for the record, as decided", any(i["kind"] == "question" and i["status"] == "permanent" for i in everything),
      [(i["kind"], i["status"]) for i in everything])

before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
check("'explain' without your words is refused", refused(lambda: choose(special["id"], "permanent", value={"how": "explain"}), "write your explanation") is True)
check("a name target that is no group of the master is refused", refused(lambda: choose(name["id"], "permanent", value="NOT A GROUP AT ALL"), "not a group") is True)
check("an unknown action is refused", refused(lambda: choose(name["id"], "approve_all"), "unknown action") is True)
check("refused choices leave the registry as it was", fingerprint(os.environ["GRID_REGISTRY_FILE"]) == before)

choose(special["id"], "permanent", value={"how": "ignore"})
quieted = [e for e in entries("standing_notes") if e["data"]["action"] == "ignore"]
check("'permanent' on a note is one registry rule approved by the user", len(quieted) == 1 and quieted[0]["approved"]["by"] == "user" and quieted[0]["scope"]["script"] == "stand_in", quieted)
check("deciding it again is refused", refused(lambda: choose(special["id"], "keep_flagged"), "undo it first") is True)

choose(name["id"], "keep_flagged", note="the portal team will add it")
check("'keep flagged' is remembered and the item leaves the pending list", item_titled("ZZ NOWHERE")["status"] == "keep_flagged" and not any(i["id"] == name["id"] for i in pending()))
check("the decided item can be undone", item_titled("ZZ NOWHERE")["undoable"])
item, its_run = board.find(name["id"])
decide.undo(item["id"], run=its_run)
check("undo removes the rule and the item waits again", not [e for e in entries("aliases") if e["data"]["action"] == "keep"] and item_titled("ZZ NOWHERE")["status"] == "pending")
check("there is nothing left to undo", refused(lambda: decide.undo(item["id"], run=its_run), "no choice") is True)

try:
    group = next(g for g in masters.Names().groups("rto")[0] if "," not in str(g))
except (config.ApprovalError, StopIteration):
    group = None
check("an RTO master workbook is there for the one-off mapping", group is not None)
before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
choose(name["id"], "one_off", value=str(group))
hazard = item_titled("Hazardous goods")
choose(hazard["id"], "one_off")
overrides = run.overrides()
check("'this month only' goes into the run's overrides", overrides["aliases"]["rto"] == {"ZZ NOWHERE": str(group)} and overrides["notes"] == ["Hazardous goods need approval"], overrides)
check("'this month only' writes no rule", fingerprint(os.environ["GRID_REGISTRY_FILE"]) == before)

inspection = item_titled("Subject to inspection")
choose(inspection["id"], "escalate", note="needs an inspection column")
rulings = [e for e in entries("standing_notes") if e["data"]["action"] == "ruling"]
check("'escalate' files a ruling that waits for code", len(rulings) == 1 and rulings[0]["data"]["resolver"].startswith("skip: code") and rulings[0]["approved"]["by"] == "user", rulings)
check("an escalated note shows as escalated, not settled", item_titled("Subject to inspection")["status"] == "escalated")
check("the escalation is listed for the code change", "needs an inspection column" in read_text(run.file("escalations.md")))
check("nothing waits any more", pending() == [], pending())

# ------------------------------------------------------------------ 4 the final files
before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
code, said = cli("shriram", "--resume", "--no-triage", "--skip-regressions")
final = run.state().get("final") or {}
upload = read_rows(os.path.join(final["folder"], final["upload"])) if final else []
check("with nothing open the resume finishes", code == run_month.DONE and run.state()["status"] == "final", (code, said))
check("the summary counts what you decided, also what the rerun no longer raises", "Waiting for you: 0 decision(s)" in said and "5 already settled or decided" in said, said)
check("the final upload carries the approved and one-off choices", upload and upload[2]["new_rto_list"] == str(group) and [bool(r["remarks"]) for r in upload] == [False, False, False, True, False],
      [r["remarks"] for r in upload])
audit = json.loads(read_text(os.path.join(final["folder"], "audit.json"))) if final else {}
check("the audit records the choices, the answer and the check against the draft",
      len(audit.get("decisions", [])) >= 5 and audit.get("answers") == [{"pick": [2], "id": "q-payout"}] and "matches the draft" in audit.get("sanity", ""), audit.get("sanity"))
check("the audit text is written", final and "## Your choices on this run" in read_text(os.path.join(final["folder"], "audit.md")))
check("finishing writes no rule", fingerprint(os.environ["GRID_REGISTRY_FILE"]) == before)
check("nothing was published", not os.path.exists(os.path.join(ROOT, "output", "stand_in")))
code, said = cli("shriram", asking, *DATES)
check("a second start in the same run folder is refused", code == run_month.USAGE and "already a run" in said, (code, said))

# ------------------------------------------------------------------ 5 the stops
drifting = grid("drifting")
where = os.path.join(TMP, "run-drift")
code, said = cli("shriram", drifting, *DATES, "--no-triage", "--run-dir", where)
check("a run folder of your own is used", code == run_month.WAITING and os.path.isfile(os.path.join(where, "run.json")) and "--run-dir" in said, (code, said))
write_text(drifting + ".drift", "the next conversion changes a rate")
code, said = cli("shriram", "--resume", "--no-triage", "--run-dir", where)
check("a rerun that moves a column no choice touches stops", code == run_month.STOPPED and "no choice touches" in said, (code, said))
check("a stopped rerun writes no final file", not os.path.isdir(os.path.join(where, "final")) and runstore.Run(where).state()["status"] == "failed")
write_text(drifting, json.dumps({"changed": True}))
code, said = cli("shriram", "--resume", "--run-dir", where)
check("a changed grid cannot be resumed", code == run_month.STOPPED and "not the file this run started with" in said, (code, said))

where = os.path.join(TMP, "run-negative")
code, said = cli("shriram", grid("negative", negative=True), *DATES, "--no-triage", "--final", "--skip-regressions", "--run-dir", where)
check("an upload that breaks the portal's hard rules is never made final", code == run_month.STOPPED and "negative rate" in said and not os.path.isdir(os.path.join(where, "final")), (code, said))
where = os.path.join(TMP, "run-fail")
code, said = cli("shriram", grid("failing", fail=True), *DATES, "--run-dir", where)
check("a converter that fails stops the run with its message", code == run_month.STOPPED and "boom" in said and runstore.Run(where).state()["status"] == "failed", (code, said))
where = os.path.join(TMP, "run-empty")
code, said = cli("shriram", write_text(os.path.join(TMP, "grids", "empty.xlsx"), ""), *DATES, "--run-dir", where)
check("an empty grid stops at preflight", code == run_month.STOPPED and "is empty" in said and runstore.Run(where).attempts() == [], (code, said))
config.converter = real_converter

# ------------------------------------------------------------------ 6 publishing never writes over a file
real_root = run_month.ROOT
run_month.ROOT = os.path.join(TMP, "published")
try:
    source = write_text(os.path.join(TMP, "made", "STANDIN_UPLOAD_2026-12.csv"), "first")
    with contextlib.redirect_stdout(io.StringIO()):
        targets = run_month.publish(FAKE_CONV, [source])
    check("publish copies into the converter's output folder", len(targets) == 1 and read_text(targets[0]) == "first", targets)
    write_text(targets[0], "the person's own upload")
    said = io.StringIO()
    with contextlib.redirect_stdout(said):
        again = run_month.publish(FAKE_CONV, [source])
    check("an existing file is never written over", again == [] and read_text(targets[0]) == "the person's own upload" and "NOT published" in said.getvalue(), said.getvalue())
finally:
    run_month.ROOT = real_root

# ------------------------------------------------------------------ 7 the web app's memory: a switched-off rule stays off, an empty database deletes nothing
base = stores("lineage")
scripts, by_name, _ = migrate_legacy.read_scripts(config.APP_SCRIPTS)
web_rule = {"id": 7, "kind": "standing_note", "scope": "global", "fp": None, "match_text": "", "data": {"text": "TP payout applies after three years"}, "explanation": "",
            "enabled": True, "created_at": "2026-11-01T00:00:00"}
row = (7, "standing_note", "global", None, "", json.dumps(web_rule["data"]), "", 1, web_rule["created_at"])
found = migrate_legacy.web_candidate(row, scripts, by_name)
imported = registry.Registry.load(os.environ["GRID_REGISTRY_FILE"], missing_ok=True)
imported.add(found["insurer"], found["section"], found["data"], approved=found["approved"], source={"store": "webapp_memory", "ref": "rules:7", "legacy_kind": found["legacy_kind"]},
             script=found["script"], explanation=found["explanation"], created=found["created"])
imported.save(os.environ["GRID_REGISTRY_FILE"])
nothing = {"aliases": {"rto": {}, "makes": {}}, "notes": [], "answers": [], "renames": []}
text = web_rule["data"]["text"]
same = Ledger.load(web_rules=[web_rule])
check("an imported web rule applies while the web app holds it", text in same.notes_channel("shriram", "shriram_broker", nothing) and not same.warnings(), same.warnings())
off = Ledger.load(web_rules=[dict(web_rule, enabled=False)])
check("switched off in the web app, it is not applied", text not in off.notes_channel("shriram", "shriram_broker", nothing) and off.switched_off == 1, off.warnings())
empty = Ledger.load(web_rules=[])
check("a new, empty web database does not read as 'you deleted them all'",
      text in empty.notes_channel("shriram", "shriram_broker", nothing) and any("holds none" in w for w in empty.warnings()), empty.warnings())
no_database = Ledger.load()
check("no web database: the registry's copy is used without a warning", text in no_database.notes_channel("shriram", "shriram_broker", nothing) and not no_database.warnings(),
      no_database.warnings())

# ------------------------------------------------------------------ 8 the standing reasons nobody has reviewed
stores("standing")
reg = registry.Registry.load(os.environ["GRID_REGISTRY_FILE"], missing_ok=True)
for words in ("Rates exclude GST on every card", "Brokers see the circular for terms"):
    reg.add("sbi", "standing_notes", {"action": "standing_reason", "text": words, "reason": "not yet reviewed (imported)"}, approved=None, status="unreviewed",
            source={"store": "preflight", "ref": f"test#{words[:12]}", "legacy_kind": "standing_reason"}, script="sbi", created="2026-12-01")
reg.save(os.environ["GRID_REGISTRY_FILE"])
queue = pending("standing_review")
check("unreviewed standing reasons wait in the queue", len(queue) == 2 and not queue[0]["actions"]["permanent"] and queue[0]["actions"]["keep_flagged"]
      and queue[0]["actions"]["one_off"], [(i["title"], i["actions"]) for i in queue])
gst = item_titled("exclude GST")
check("approving one needs the reason", refused(lambda: choose(gst["id"], "permanent"), "reason") is True)
check("the imported placeholder is not a reason", refused(lambda: choose(gst["id"], "permanent", value="not yet reviewed (imported)"), "reason") is True)
choose(gst["id"], "permanent", value="the upload has no GST column: nothing to apply")
reviewed = next(e for e in entries("standing_notes") if "GST" in e["data"]["text"])
check("the approved reason is in the registry, approved by the user", reviewed["status"] == "approved" and reviewed["approved"]["by"] == "user" and "GST column" in reviewed["data"]["reason"], reviewed)
check("a reviewed reason shows as decided and can be undone", item_titled("exclude GST")["status"] == "permanent" and item_titled("exclude GST")["undoable"])
decide.undo(gst["id"])
reviewed = next(e for e in entries("standing_notes") if "GST" in e["data"]["text"] and e["data"]["action"] == "standing_reason")
check("undo puts it back to unreviewed", reviewed["status"] == "unreviewed" and reviewed["approved"] is None and item_titled("exclude GST")["status"] == "pending", reviewed)
circular = item_titled("circular for terms")
choose(circular["id"], "escalate", note="this note must be flagged")
kept = [e for e in entries("standing_notes") if "circular" in e["data"].get("text", "")]
check("escalating one switches the reason off and files a code ruling",
      kept and kept[0]["status"] == "disabled" and any(e["data"]["action"] == "ruling" for e in entries("standing_notes")) and item_titled("circular for terms")["status"] == "escalated", kept)


# ------------------------------------------------------------------ 9 the web page's door (api.py)
def api(request):
    done = subprocess.run([sys.executable, "-I", "-X", "utf8", os.path.join(ROOT, "tools", "approval", "api.py")], input=request if isinstance(request, str) else json.dumps(request),
                          capture_output=True, text=True, encoding="utf-8")
    return json.loads(done.stdout)


answer = api({"op": "view", "show": "all"})
check("api view answers with the items and counts", answer["ok"] and answer["total"] == 2 and answer["counts"]["pending"] == 1 and answer["counts"]["escalated"] == 1, answer.get("counts"))
check("api refuses an unknown request", api({"op": "approve everything"}) == {"ok": False, "error": "unknown request 'approve everything'"})
check("api refuses a decision without an item", api({"op": "decide", "action": "permanent"})["error"] == "no item was named")
check("api refuses an item that is not in the queue", "no longer in the queue" in api({"op": "decide", "item": "it-nothing", "action": "permanent"})["error"])
broken = api("{not json")
check("api says a crash is a crash", broken["ok"] is False and broken.get("crash") is True, broken)
before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
bulk = api({"op": "bulk", "items": [gst["id"], "it-nothing"], "action": "permanent", "value": "no upload column holds GST"})
check("a bulk approval reports each failure and applies the rest", bulk["ok"] and [d["item"] for d in bulk["done"]] == [gst["id"]] and [f["item"] for f in bulk["failed"]] == ["it-nothing"], bulk)
check("the bulk approval wrote the registry", fingerprint(os.environ["GRID_REGISTRY_FILE"]) != before)
undone = api({"op": "undo", "item": gst["id"]})
check("api undo takes the choice back", undone["ok"] and undone["undone"]["action"] == "undo" and api({"op": "view"})["counts"]["pending"] == 1, undone)

# ------------------------------------------------------------------ 10 the live master (the portal's API, then the exported workbook)
os.environ.pop("GRID_MASTER_SOURCE")
try:
    engine = dict(masters.engine())
    engine.update(_api_settings=lambda: ("http://127.0.0.1:9/api", "k"), _makes_from_api=lambda url, key: {"FROM_THE_API": []})
    names, where = masters.load("makes", ns=engine)
    check("make groups come from the portal's API when it answers", list(names) == ["FROM_THE_API"] and where["source"] == "api", where)

    def down(url, key):
        raise engine["GridError"]("the API did not answer")

    engine["_makes_from_api"] = down
    names, where = masters.load("makes", ns=engine)
    check("when it does not, the exported workbook is read and the reason kept", where["source"] == "excel" and "did not answer" in where.get("api_unavailable", "") and names, where)
    sys.path.insert(0, os.path.join(ROOT, "tools", "wording_proposer"))
    import triage                                                         # noqa
    real_load = masters.load
    masters.load = lambda kind, live=True, ns=None: ({"A": [], "B": []}, {"source": "api", "file": "stub", "modified": "2026-12-07"})
    try:
        names, where = triage.live_master_loader(None, "makes")
        check("the triage's --live-master reads through the same loader", where["names"] == 2 and where["source"] == "api", where)
    finally:
        masters.load = real_load
finally:
    os.environ["GRID_MASTER_SOURCE"] = "excel"

# ------------------------------------------------------------------ 11 the real Shriram broker converter, end to end
GRID = os.path.join(ROOT, "regression", "inputs", "shriram_oct26.xlsx")
if not os.path.isfile(GRID):
    print("SKIP the real-converter checks: regression\\inputs\\shriram_oct26.xlsx is not on this computer")
else:
    stores("real")
    code, said = cli("shriram", GRID, "--script", "shriram_broker", "--from-date", "01/10/2026", "--to-date", "31/10/2026")
    run = runstore.Run(os.path.join(config.runs_root(), "2026-10", "shriram_broker"))
    state = run.state()
    queue = pending("note")
    check("the real converter drafts the grid and pauses on its flags", code == run_month.WAITING and state["status"] == "waiting_approval" and queue, (code, said[-900:]))
    check("the triage proposed on every note, without a model", queue and all((i.get("proposal") or {}).get("model") is False for i in queue),
          [(i["title"][:40], i.get("proposal")) for i in queue][:3])
    flagged_before = state["draft"]["flagged"]
    smallest = min(queue, key=lambda i: i["rows"])
    answer = api({"op": "decide", "item": smallest["id"], "action": "permanent", "value": {"how": "ignore"}, "note": "test choice"})
    check("a choice through the web page's door is taken", answer["ok"] and answer["done"][0]["action"] == "permanent", answer)
    code, said = cli("shriram", "--resume", "--final", "--skip-regressions", "--script", "shriram_broker")
    state = run.state()
    final = state.get("final") or {}
    check("resume applies the approved note and writes the final files", code == run_month.DONE and final and os.path.isfile(os.path.join(final["folder"], final["upload"]))
          and os.path.isfile(os.path.join(final["folder"], "audit.md")), (code, said[-900:]))
    check("no flagged row was added and the approved note is gone from the upload",
          state["draft"]["flagged"] <= flagged_before and not any(w in r["remarks"] for r in read_rows(os.path.join(final["folder"], final["upload"])) for w in smallest["wordings"]))
    check("the decision is no longer pending", not any(i["id"] == smallest["id"] for i in pending()))

    # the testing team's corrections: one text renamed on every row of one card kind, one rate changed
    generated = os.path.join(final["folder"], final["upload"])
    rows = read_rows(generated)
    with open(generated, "rb") as fh:
        raw = fh.read()
    groups = collections.Counter((r["add_tnc"], r["product"], r["sub_product"]) for r in rows if r["add_tnc"].strip())
    (old_text, product, sub_product), _ = min(groups.items(), key=lambda kv: (kv[1], kv[0]))          # the smallest group: quick to judge
    card_kind = (product, sub_product)
    new_text = old_text + " - confirmed by the testing team"
    renamed = 0
    for r in rows:
        if r["add_tnc"] == old_text and (r["product"], r["sub_product"]) == card_kind:
            r["add_tnc"] = new_text
            renamed += 1
    other = next(r for r in rows if float(r["pi_od_rate"] or 0) > 20 and r["add_tnc"] != new_text)
    other["pi_od_rate"] = f"{float(other['pi_od_rate']) + 1:g}"
    corrected = os.path.join(TMP, "real", "testers", "SHRIRAM_corrected.csv")
    os.makedirs(os.path.dirname(corrected))
    text = io.StringIO()
    writer = csv.DictWriter(text, preflight_check.COLUMNS, lineterminator="\r\n" if b"\r\n" in raw else "\n")
    writer.writeheader()
    writer.writerows(rows)
    with open(corrected, "wb") as fh:
        fh.write((b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b"") + text.getvalue().encode("utf-8"))

    before = fingerprint(os.environ["GRID_REGISTRY_FILE"])
    code, said = cli("shriram", "--ingest-qa", corrected, "--script", "shriram_broker")
    changes = pending("qa")
    check("--ingest-qa queues the testers' changes and applies nothing", code == run_month.WAITING and len(changes) >= 2 and "nothing was applied" in said, (code, said[-900:]))
    check("ingesting writes no rule and nothing to the testers' store",
          fingerprint(os.environ["GRID_REGISTRY_FILE"]) == before and not os.path.exists(os.environ["GRID_FEEDBACK_STORE"]))
    rename = next((i for i in changes if i.get("renameable") and i["column"] == "add_tnc"), None)
    rate = next((i for i in changes if i["column"] == "pi_od_rate"), None)
    check("the text change is a rename that can be a rule", rename is not None and rename["rows"] == renamed and rename["rename"]["to"] == new_text,
          [(i["column"], i.get("renameable"), i["rows"], i.get("needs_code_because")) for i in changes])
    check("a rate change can only be escalated or rejected: rates come from the grid", rate is not None and not rate["renameable"] and rate["actions"]["permanent"] and rate["actions"]["one_off"],
          rate and rate["actions"])
    if rename is not None and rate is not None:
        needs_note = rename.get("verdict") == "breaks a rule"
        check("the rate change cannot be made a rule", refused(lambda: choose(rate["id"], "permanent"), "not a rename") is True)
        choose(rename["id"], "permanent", note="the testing team's wording" if needs_note else "")
        choose(rate["id"], "keep_flagged", note="a slip: the grid shows our rate")
        store = os.environ["GRID_FEEDBACK_STORE"]
        memory = read_text(os.path.join(store, "memory", "corrections.jsonl"))
        check("the choices are kept as the feedback loop keeps them", '"decision": "approve"' in memory and '"decision": "slip"' in memory, memory[:300])
        aliases = [e for e in entries("aliases") if e["data"].get("column") == "add_tnc"]
        check("the approved rename is a registry rule approved by the user", len(aliases) == 1 and aliases[0]["approved"]["by"] == "user" and aliases[0]["data"]["to"] == new_text, aliases)
        code, said = cli("shriram", "--resume", "--final", "--skip-regressions", "--script", "shriram_broker")
        state = run.state()
        latest = read_rows(os.path.join(state["final"]["folder"], state["final"]["upload"]))
        check("the next final upload carries the approved rename, in a new folder", code == run_month.DONE and state["final"]["folder"] != final["folder"]
              and sum(r["add_tnc"] == new_text for r in latest) == renamed and not any(r["add_tnc"] == old_text and (r["product"], r["sub_product"]) == card_kind for r in latest),
              (code, state["final"]["folder"], said[-600:]))
        check("the rejected rate is not applied", [r["pi_od_rate"] for r in latest] == [r["pi_od_rate"] for r in read_rows(generated)])
        item, its_run = board.find(rename["id"])
        decide.undo(item["id"], run=its_run)
        check("undoing the rename removes it from the registry and the testers' store",
              not [e for e in entries("aliases") if e["data"].get("column") == "add_tnc"] and item_titled(rename["title"])["status"] == "pending")

check("output\\ and the project's registry are untouched",
      BEFORE == (listing(os.path.join(ROOT, "output")), fingerprint(os.path.join(ROOT, "registry", "rules_registry.json"))))
shutil.rmtree(TMP, ignore_errors=True)
failed = results.count(False)
print(f"\n{results.count(True)} passed, {failed} failed")
sys.exit(1 if failed else 0)
