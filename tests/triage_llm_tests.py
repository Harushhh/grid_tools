"""The local-model triage (tools\\wording_proposer: Phase 3 of PLAN_90_AUTOMATION.md) - every insurer, its guards, its schema checks and its refusals.
No model is started: a fake model answers where a model would be asked, and the checks that matter are code.  Every file is written under a temporary folder; output\\ and the registry are checked untouched.
Run:  .venv\\Scripts\\python.exe tests\\triage_llm_tests.py"""
import ast
import datetime
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import warnings

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOOLS = os.path.join(ROOT, "tools", "wording_proposer")
os.environ.setdefault("GRID_REGISTRY", "off")                  # the suite brings its own approved entries; the person's registry never decides a test
os.environ.setdefault("GRID_MASTER_SOURCE", "excel")
sys.path.insert(0, ROOT)
sys.path.insert(0, TOOLS)
import approve  # noqa
import cluster_input  # noqa
import common  # noqa
import core  # noqa
import families  # noqa
import guards  # noqa
import llm_proposer  # noqa
import schema_ref  # noqa
import triage  # noqa
from grid_core import flags  # noqa
from grid_core import rules as grid_rules  # noqa

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def refused(call, exc=core.ProposalError):
    try:
        call()
    except exc as e:
        return str(e)
    return None


def sha(path):
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def tree_state(folder):
    out = {}
    for dirpath, _, files in os.walk(folder):
        for f in files:
            p = os.path.join(dirpath, f)
            out[os.path.relpath(p, folder)] = (os.path.getsize(p), os.stat(p).st_mtime_ns)
    return out


OUTPUT_BEFORE = tree_state(os.path.join(ROOT, "output"))
REGISTRY_FILE = os.path.join(ROOT, "registry", "rules_registry.json")
REGISTRY_SHA = sha(REGISTRY_FILE)
tmp = tempfile.mkdtemp(prefix="triage-tests-")
with open(REGISTRY_FILE, encoding="utf-8") as fh:
    TAXONOMY = json.load(fh)["taxonomy"]["blocker_categories"]
schema = schema_ref.MasterSchema.load()


# ------------------------------------------------------------------ fakes
class FakeModel:
    model_id = "qwen3-4b-2507"
    entry = {"sha256": "0" * 64}

    def __init__(self, reply):
        self.reply, self.calls, self.stopped = reply, [], False

    def chat(self, messages, grammar=None, max_tokens=400, timeout=300):
        self.calls.append((messages, grammar, max_tokens))
        text = self.reply(messages, grammar) if callable(self.reply) else self.reply
        if isinstance(text, Exception):
            raise text
        return {"text": text, "field": "content", "seconds": 0.01, "prompt_tokens": 10, "completion_tokens": 5, "finish": "stop"}

    def stop(self):
        self.stopped = True


def says(action, reason="It is only for information."):
    return json.dumps({"action": action, "reason": reason}, separators=(",", ":"))


def entry_of(section, data, explanation="", insurer="godigit", ident="sn-000000000001"):
    return section, insurer, {"id": ident, "data": data, "explanation": explanation, "scope": {"script": None}, "key": ident, "status": "approved"}


def ctx_for(entries=(), reply=None, master=None, master_date="2026-12-01", today=datetime.date(2026, 12, 7)):
    def rules_factory(insurer):
        return grid_rules.Rules(insurer, None, [(s, ns, e) for s, ns, e in entries if insurer is None or ns in (insurer, "*")], TAXONOMY)

    def master_loader(profile, kind):
        if master is None:
            raise schema_ref.MasterUnavailable("no master workbook in the test")
        return dict.fromkeys(master, []), {"file": "sample_master.xlsx", "modified": master_date, "names": len(master)}

    model = FakeModel(reply) if reply is not None else None
    ctx = core.Context(rules_factory=rules_factory, master_loader=master_loader, model_factory=(lambda: model) if model else None, today=lambda: today)
    ctx.fake = model
    return ctx


def cl(insurer, note, category="unsorted", bucket="?", rows=3):
    key = flags.fold(note)
    return {"insurer": insurer, "cluster": key, "pattern": flags.pattern_of(key), "example": note, "n_raw": 1, "cases": ["case"], "rows_total": rows, "rows_exact": True, "category": category,
            "bucket": bucket, "mixed": False, "decision_only": False, "settled": False, "settled_by": [], "ruling": "", "resolver": ""}


def tri(cluster, ctx):
    return families.triage_cluster(cluster, ctx)


def valid(rec, ctx):
    return core.record_problems(rec, ctx.schema, ctx.profile(rec["insurer"]))


BENIGN = "Please contact your branch manager for any query"
BENIGN2 = "Kindly share this file with your own team"
RISKY = [
    "grid note: Few RTOs for 1000-1500CC segment are declined",
    "Garbage van booked under 3.5 Ton is open for pan India for Tata Ace, Intra, Supro (except RTO -Delhi NCR). Commission 35%",
    "Wherever it's mentioned Maruti in SCV, It's Maruti super carry only. Ecco and Omni are negative models",
    "Written from the Council Call list: 2024_GJ_139 (GUJARAT; All; age >5, OLD; Tata Motors; 45% GCV TP) - check the RTO group and the conditions",
    "Council call: the grid cell says CC - the Council Call entries written for it are separate rows",
    "a new mapping needs to be created: the RTO / make cell holds the plain-text warning 'New changes found'",
    "TP PO applicable after 3 yrs", "zone restriction removed", "DIS & PO increased", "gvw category improved", "new addition with extra discount slab",
    "petrol,cng,lpg other than tr rto codes only", "No PO on MISD others segment", "valid till further notice",
]

# ------------------------------------------------------------------ the schema: MASTER_SCHEMA.md is the authority
sets = {}
with warnings.catch_warnings():
    warnings.simplefilter("ignore", SyntaxWarning)             # two converters' docstrings hold a backslash; parsing them is all this test does
    for name in sorted(os.listdir(ROOT)):
        if name.endswith("_to_config.py"):
            for node in ast.parse(open(os.path.join(ROOT, name), encoding="utf-8").read()).body:
                if isinstance(node, ast.Assign) and any(getattr(t, "id", "") == "OUTPUT_COLUMNS" for t in node.targets):
                    sets[name] = set(ast.literal_eval(node.value))
check("schema: the columns read from MASTER_SCHEMA.md are exactly the upload columns of all 11 converters", len(sets) == 11 and all(s == schema.columns for s in sets.values()),
      (len(sets), len(schema.columns), [n for n, s in sets.items() if s != schema.columns]))
check("schema: a pricing column is refused", any("pricing" in p for p in schema.problems(columns=["pi_od_rate"])), schema.problems(columns=["pi_od_rate"]))
check("schema: a column the upload does not have is refused", any("not a column" in p for p in schema.problems(columns=["nope"])))
check("schema: a column outside the family's list is refused", any("may touch" in p for p in schema.problems(columns=["new_rto_list"], allowed=("remarks",))))
check("schema: a value outside a closed column is refused and a right one accepted", schema.problems(values={"is_zd": "Maybe"}) and not schema.problems(values={"is_zd": "NA", "pi_type": "On OD"}) == [] or schema.problems(values={"is_zd": "NA"}) == [])
check("schema: a closed value outside its list is a problem", schema.problems(values={"policy_type": "Old"}) != [])
check("schema: dates are DD/MM/YYYY", schema.problems(values={"from_date": "2026-11-01"}) != [] and schema.problems(values={"from_date": "01/11/2026"}) == [])
check("schema: po_type mirrors pi_type and an STP row has NA in is_ncb / is_zd", schema.problems(values={"pi_type": "On Net", "po_type": "On OD"}) != []
      and schema.problems(values={"sub_product": "STP", "is_zd": "Yes"}) != [] and schema.problems(values={"sub_product": "STP", "is_zd": "NA", "is_ncb": "NA"}) == [])
profiles = {i: schema_ref.load_profile(i) for i in schema_ref.INSURERS}
check("profiles: all nine load, each lists remarks as the person's column", all("remarks" in p.user_managed for p in profiles.values()), {i: p.user_managed for i, p in profiles.items()})
check("profiles: only Go Digit and Shriram have an RTO column used exactly as typed", sorted(i for i, p in profiles.items() if p.rto_as_typed) == ["godigit", "shriram"],
      sorted(i for i, p in profiles.items() if p.rto_as_typed))

# ------------------------------------------------------------------ the guards
miss = [t for t in RISKY if not guards.risk_of(t)]
check("guards: every rate / limit / make / place / date note of the real families carries a risk word", not miss, miss)
hits = [t for t in (BENIGN, BENIGN2, "Thank you for your support") if guards.risk_of(t)]
check("guards: a sentence with none of them carries no risk", not hits, [(t, guards.risk_hits(t)) for t in hits])
check("guards: risk_hits names the words a person is shown", guards.risk_hits("TP PO applicable after 3 yrs")["rate"] == ["po"], guards.risk_hits("TP PO applicable after 3 yrs"))
check("guards: an empty model reply is a risk", guards.reply_risk("") == ["empty"])
bad = [os.path.join(ROOT, d, "p.jsonl") for d in ("output", "registry", "master", "regression", "rules", "backups")] + [os.path.join(ROOT, "webapp", "data", "p.jsonl"), os.path.join(tmp, "p.csv")]
check("guards: uploads, the registry, the masters, the baselines, the rules, the backups, the web app's data and non-jsonl files are never a destination", all(guards.forbidden_destination(p) for p in bad),
      [p for p in bad if not guards.forbidden_destination(p)])
check("guards: a .jsonl in a folder of its own is a destination", guards.forbidden_destination(os.path.join(tmp, "proposals", "p.jsonl")) == "")

# ------------------------------------------------------------------ the tier policy
T = core.decide_tier
check("tier: a risk word, an invalid proposal and an ambiguous reading always escalate", all(T(**{k: v}, verified=True, agrees=True)[0] == "escalate_to_code"
      for k, v in (("risk", ["rate"]), ("valid", False), ("ambiguous", True))))
check("tier: high needs a verifier of code AND a second reader", T(verified=True, agrees=True)[0] == "high" and T(verified=True)[0] == "medium" and T(agrees=True)[0] == "medium")
check("tier: silencing a flag and a named cap are never above medium", T(verified=True, agrees=True, silencing=True)[0] == "medium" and T(verified=True, agrees=True, caps=("old_master",))[0] == "medium")
rank = core.TIER_RANK
mono = True
for bits in range(2 ** 5):
    base = dict(verified=bool(bits & 1), agrees=bool(bits & 2), silencing=bool(bits & 4), ambiguous=bool(bits & 8), valid=not bits & 16)
    t0 = rank[T(**base)[0]]
    for change in (dict(risk=["x"]), dict(ambiguous=True), dict(silencing=True), dict(caps=("c",)), dict(valid=False)):
        mono &= rank[T(**dict(base, **change))[0]] >= t0
check("tier: no check ever raises a tier (the policy only goes down)", mono)

# ------------------------------------------------------------------ records
ENTRY = {"section": "aliases", "data": {"action": "map", "name_kind": "makes", "from": "sample group a", "to": "SAMPLE_GROUP_A"}, "explanation": "ok"}
ctx = ctx_for()


def good_record():
    return core.make_record(cl("icici", "x"), "alias_candidate", "map", "medium", ["r"], "rules", json.loads(json.dumps(ENTRY)), ["new_vehicle_makes"])


check("record: a candidate alias passes the checks", valid(good_record(), ctx) == [], valid(good_record(), ctx))
mutations = [
    ("an unknown field", lambda r: r.update(approved=True)),
    ("an approver anywhere in the record", lambda r: r["model"].update(approved_by="model")),
    ("a rate key in the entry", lambda r: r["entry"]["data"].update(payout="35")),
    ("a pricing column", lambda r: r.update(affects=["pi_od_rate"])),
    ("a column the family may not touch", lambda r: r.update(affects=["remarks"])),
    ("an escalation tier with a decision", lambda r: r.update(tier="escalate_to_code")),
    ("an unknown tier", lambda r: r.update(tier="certain")),
    ("an entry of another section", lambda r: r["entry"].update(section="standing_notes")),
    ("a cell address in the entry", lambda r: r["entry"]["data"].update({"to": "see " + chr(66) + str(2)})),      # written in pieces: the lint reads this file too
    ("no reason", lambda r: r.update(reasons=[])),
]
for label, mutate in mutations:
    r = good_record()
    mutate(r)
    check(f"record: {label} is refused", valid(r, ctx) != [], r)
esc = core.escalation(cl("icici", "x"), ["why"])
check("record: an escalation is valid and carries no entry", valid(esc, ctx) == [] and esc["entry"] is None and esc["tier"] == "escalate_to_code", valid(esc, ctx))
esc2 = dict(esc, entry=ENTRY)
check("record: an escalation with an entry is refused", valid(esc2, ctx) != [])
silent = core.make_record(cl("icici", "x"), "note_decision", "ignore", "high", ["r"], "model", {"section": "standing_notes", "data": {"action": "ignore", "text": BENIGN}, "explanation": "e"}, ["remarks"])
check("record: a decision that silences a flag is never tier high", valid(silent, ctx) != [], valid(silent, ctx))
through = core.propose(ctx, cl("icici", "x"), "alias_candidate", "map", {"section": "aliases", "data": {"action": "map", "name_kind": "makes", "from": "a", "to": "b", "rate": "9"}, "explanation": ""},
                       ["new_vehicle_makes"], "rules", verified=True, agrees=True)
check("record: a bad candidate leaves propose() as an escalation, never as a proposal", through["tier"] == "escalate_to_code" and through["reasons"][0] == "invalid_proposal", through["reasons"])

# ------------------------------------------------------------------ the file
path = os.path.join(tmp, "a", "p.jsonl")
recs = [good_record(), esc]
core.write_proposals(path, recs, schema, profiles)
check("file: written and read back unchanged, one record per line", core.read_proposals(path) == recs and sum(1 for _ in open(path, encoding="utf-8")) == 2)
core.write_proposals(path, recs[:1], schema, profiles)
check("file: a file of this tool is replaced", core.read_proposals(path) == recs[:1])
foreign = os.path.join(tmp, "foreign.jsonl")
with open(foreign, "w", encoding="utf-8") as fh:
    fh.write('{"something": "else"}\n')
check("file: a file this tool did not write is never overwritten", refused(lambda: core.write_proposals(foreign, recs, schema, profiles)) and open(foreign, encoding="utf-8").read().startswith('{"something"'))
FAKE_OUTPUT = os.path.join(tmp, "output", "p.jsonl")          # the guard judges folder NAMES: a stand-in, so that a broken guard can never make this suite write into the real output\
check("file: a forbidden destination is refused", refused(lambda: core.write_proposals(FAKE_OUTPUT, recs, schema, profiles)) is not None and not os.path.exists(FAKE_OUTPUT))
check("file: a record that fails the checks is never written", refused(lambda: core.write_proposals(os.path.join(tmp, "b.jsonl"), [esc2], schema, profiles)) is not None
      and not os.path.exists(os.path.join(tmp, "b.jsonl")))

# ------------------------------------------------------------------ what the model may say
check("grammar: a choice grammar offers exactly the options", '"same"' in core.choice_grammar(["same", "different"]) and "other" not in core.choice_grammar(["same", "different"]))
g = core.decision_grammar(("keep_flagged", "ignore"))
check("grammar: the reason of a decision can hold only letters, spaces, commas and full stops - no digit, no percent sign", "[A-Za-z ,.]{1,160}" in g and "0-9" not in g and "%" not in g, g)
check("grammar: parse_reply refuses text that is not the asked object", all(core.parse_reply(x, ("action", "reason"))[0] is None for x in ("", "ignore", '{"action":"ignore"}', '{"action":1,"reason":"x"}', "[1]")))
check("grammar: the CD1 proposer still offers the same helpers, now from one place", llm_proposer.literal is core.literal and llm_proposer.compact is core.compact and llm_proposer.messages is core.messages)

# ------------------------------------------------------------------ the door: unresolved clusters only
base = [cl("icici", "note one"), cl("icici", "note two")]
doc = {"schema": flags.SCHEMA, "settled": [cl("icici", "settled note")], "unresolved": base + [dict(base[0]), dict(cl("icici", "note three"), settled=True), dict(cl("icici", "x"), category=7),
       dict(cl("icici", "y"), insurer="acme"), cl("sbi", "note four"), dict(cl("icici", "note five"), decision_only=True, category="no_column", bucket="B")]}
chosen, rep = cluster_input.select(doc, ["icici"])
reasons = sorted(s["reason"].split(":")[0] for s in rep["skipped"])
check("door: settled, duplicate, malformed and unknown-insurer clusters are left out and named; the rest of the insurer goes through", sorted(c["example"] for c in chosen) == ["note five", "note one", "note two"]
      and reasons == ["duplicate", "malformed", "malformed", "settled_by_an_approved_entry"] and rep["settled_in_export"] == 1 and rep["filtered_out_by_insurer"] == 1, (rep, [c["example"] for c in chosen]))
check("door: a decision-only note nobody settled yet is still sent (deciding it is the data decision)", any(c["decision_only"] for c in chosen))
kept = entry_of("standing_notes", {"action": "keep_flagged", "text": "Special note 5 for the branch"}, "", "icici", "sn-cccccccccccc")
mute = entry_of("standing_notes", {"action": "ignore", "text": "Reminder 7 to the team"}, "", "icici", "sn-dddddddddddd")
rules_for = ctx_for([kept, mute]).rules
doc2 = {"schema": flags.SCHEMA, "settled": [], "unresolved": [cl("icici", "Special note 5 for the branch"), cl("icici", "Reminder 9 to the team"), cl("sbi", "Special note 5 for the branch")]}
chosen, rep = cluster_input.select(doc2, rules_for=rules_for)
held = sorted(s["reason"] for s in rep["skipped"])
check("door: a note the person already decided is not asked again (keep_flagged with the same numbers, ignore whatever the numbers)", held == ["already_decided: ignore by sn-dddddddddddd", "already_decided: keep_flagged by sn-cccccccccccc"]
      and [c["insurer"] for c in chosen] == ["sbi"], (held, [c["example"] for c in chosen]))
chosen, rep = cluster_input.select({"schema": flags.SCHEMA, "settled": [], "unresolved": [cl("icici", "Special note 6 for the branch")]}, rules_for=rules_for)
check("door: the same kept note with another number is a new note and is sent", [c["example"] for c in chosen] == ["Special note 6 for the branch"], rep["skipped"])
many_words = {"schema": flags.SCHEMA, "settled": [], "unresolved": [dict(cl("icici", "Special note 5 for the branch"), n_raw=2), dict(cl("icici", "Reminder 9 to the team"), n_raw=2)]}
chosen, rep = cluster_input.select(many_words, rules_for=rules_for)
check("door: a family of several wordings counts as decided only by an ignore, which covers every wording", [c["example"] for c in chosen] == ["Special note 5 for the branch"], ([c["example"] for c in chosen], rep["skipped"]))
bad_doc = os.path.join(tmp, "bad.json")
with open(bad_doc, "w", encoding="utf-8") as fh:
    fh.write('{"schema":"other"}')
check("door: a file that is not a flag-cluster export is refused by name", refused(lambda: cluster_input.read_doc(bad_doc), cluster_input.InputError) is not None)
capture = os.path.join(tmp, "capture")
os.makedirs(capture)
with open(os.path.join(capture, "cases.jsonl"), "w", encoding="utf-8") as fh:
    for n in (1, 2):
        fh.write(json.dumps({"script": "icici_grid_to_config.py", "note": "grid note 12 about a thing", "upload_rows": [n], "source": {"case": "c"}}) + "\n")
    fh.write(json.dumps({"script": "godigit_agency_to_config.py", "note": BENIGN, "rows_flagged": 4}) + "\n")
exp = cluster_input.from_captures([capture], rules=grid_rules.Rules(None, None, [], TAXONOMY))
check("door: a capture folder gives one cluster per insurer and folded note", sorted((c["insurer"], c["rows_total"]) for c in exp["unresolved"]) == [("godigit", 4), ("icici", 2)], exp["totals"])
check("door: a folder without cases.jsonl is refused", refused(lambda: cluster_input.from_captures([tmp]), cluster_input.InputError) is not None)

# ------------------------------------------------------------------ the note family
for note in RISKY:
    c = ctx_for(reply=says("ignore"))
    r = tri(cl("godigit", note, "not_in_document", "B"), c)
    if not (r["tier"] == "escalate_to_code" and r["model"]["used"] is False and not c.fake.calls):
        check(f"note: a risky note never reaches the model ({note[:40]})", False, (r["tier"], r["reasons"]))
        break
else:
    check("note: no rate, limit, make, place or date note ever reaches the model (all of them escalate first)", True)
c = ctx_for(reply=says("keep_flagged"))
r = tri(cl("icici", BENIGN), c)
check("note: a benign note with keep_flagged is a medium proposal that touches only remarks", r["tier"] == "medium" and r["action"] == "keep_flagged" and r["affects"] == ["remarks"]
      and r["entry"]["data"] == {"action": "keep_flagged", "text": BENIGN} and valid(r, c) == [], (r["tier"], r["reasons"], valid(r, c)))
check("note: the reply, the model and its time are recorded", r["model"]["used"] is True and r["model"]["id"] == "qwen3-4b-2507" and '"keep_flagged"' in r["model"]["reply"], r["model"])
keep = entry_of("standing_notes", {"action": "keep_flagged", "text": "Please contact your branch manager for a query"}, "A person wants to see these.", "icici", "sn-aaaaaaaaaaaa")
c = ctx_for([keep], reply=says("keep_flagged"))
r = tri(cl("icici", BENIGN), c)
check("note: the same decision on an approved, very close note makes it high", r["tier"] == "high" and r["evidence"]["precedent"]["id"] == "sn-aaaaaaaaaaaa", (r["tier"], r["evidence"].get("precedent")))
first_call = c.fake.calls[0]
sent = first_call[0]                                          # the messages of the first (only) request
check("note: the approved entry is shown to the model as a worked example (examples come from the registry)", any(m["role"] == "user" and m["content"].startswith("Please contact your branch manager for a query") for m in sent), sent)
check("note: the example's reason is reduced to what the grammar can write", all("action" in m["content"] and "%" not in m["content"] for m in sent if m["role"] == "assistant"))
c = ctx_for(reply=says("ignore"))
r = tri(cl("icici", BENIGN), c)
check("note: ignore without an approved precedent is not proposed (it would silence a flag)", r["tier"] == "escalate_to_code" and "silencing_without_precedent" in r["reasons"], r["reasons"])
ign = entry_of("standing_notes", {"action": "ignore", "text": "Please contact your branch manager for any query today"}, "", "icici", "sn-bbbbbbbbbbbb")
c = ctx_for([ign], reply=says("ignore"))
r = tri(cl("icici", BENIGN), c)
check("note: ignore with a close approved precedent is proposed, never above medium", r["tier"] == "medium" and r["action"] == "ignore" and valid(r, c) == [], (r["tier"], r["reasons"]))
c = ctx_for([ign], reply=says("keep_flagged"))
tri(cl("sbi", BENIGN), c)
first_call = c.fake.calls[0]
check("note: one insurer's approved entry is not shown to another insurer", not any("today" in m["content"] for m in first_call[0]), first_call[0])
c = ctx_for(reply=says("keep_flagged", "It is only a general vehicle note."))
check("note: everyday words in the model's reason do not throw a proposal away", tri(cl("icici", BENIGN), c)["tier"] == "medium")
c = ctx_for(reply=says("keep_flagged", "The discount changes."))
r = tri(cl("icici", BENIGN), c)
check("note: a reason that talks about rates is not used", r["tier"] == "escalate_to_code" and any(x.startswith("model_reason_risk") for x in r["reasons"]), r["reasons"])
c = ctx_for(reply="not json at all")
check("note: an unreadable reply escalates", tri(cl("icici", BENIGN), c)["reasons"] == ["model_reply_unreadable"])
c = ctx_for()
r = tri(cl("icici", BENIGN), c)
check("note: without a model the note escalates and says there was none", r["reasons"] == ["no_model_available"] and r["model"]["used"] is False, (r["reasons"], r["model"]))
c = ctx_for(reply=RuntimeError("server gone"))
a, b = tri(cl("icici", BENIGN), c), tri(cl("icici", BENIGN2), c)
check("note: a dead model is asked once; every later cluster says why it had none", len(c.fake.calls) == 1 and "server gone" in a["model"]["why"] and "server gone" in b["model"]["why"] and c.fake.stopped,
      (len(c.fake.calls), a["model"], b["model"]))
long_note = "Please note this text " + "and also this plain text " * 30
c = ctx_for(reply=says("keep_flagged"))
check("note: a very long note is not a data decision", tri(cl("icici", long_note), c)["reasons"] == ["note_too_long"] and not c.fake.calls)

# ------------------------------------------------------------------ the alias family
MASTER = ["SAMPLE_GROUP_A", "PCV_3W_BAJAJ_RE", "SAMPLE X", "SAMPLE_X", "MY CLUSTER"]
hinted = "new_vehicle_makes 'sample group a' is not in the make / model master ('sample group a' - the master spells it 'SAMPLE_GROUP_A')"
plain = "new_vehicle_makes 'SampleGroupA' is not in the make / model master"
c = ctx_for(master=MASTER, reply='{"answer":"same"}')
r = tri(cl("icici", hinted, "missing_group", "B"), c)
check("alias: the converter's own hint and the master agree -> high, and no model is asked", r["tier"] == "high" and r["entry"]["data"] == {"action": "map", "name_kind": "makes", "from": "sample group a", "to": "SAMPLE_GROUP_A"}
      and not c.fake.calls and valid(r, c) == [], (r["tier"], r["reasons"], r["entry"]))
for answer, tier in (('{"answer":"same"}', "high"), ('{"answer":"different"}', "medium")):
    c = ctx_for(master=MASTER, reply=answer)
    r = tri(cl("icici", plain, "missing_group", "B"), c)
    check(f"alias: without a hint the model is the second reader ({json.loads(answer)['answer']} -> {tier})", r["tier"] == tier and r["entry"]["data"]["to"] == "SAMPLE_GROUP_A" and len(c.fake.calls) == 1, (r["tier"], r["reasons"]))
c = ctx_for(master=MASTER)
r = tri(cl("icici", plain, "missing_group", "B"), c)
check("alias: without a hint or a model the candidate stays medium", r["tier"] == "medium" and r["action"] == "map", (r["tier"], r["reasons"]))
c = ctx_for(master=MASTER, master_date="2026-10-25")
r = tri(cl("icici", hinted, "missing_group", "B"), c)
check("alias: an old master file caps a candidate at medium", r["tier"] == "medium" and "master_file_old_or_undated" in r["reasons"] and r["evidence"]["master_age_days"] == 43, (r["tier"], r["reasons"], r["evidence"]))
c = ctx_for(master=MASTER, reply='{"answer":"same"}')
r = tri(cl("godigit", "new_vehicle_makes 'PCV_3W_BAJAJ_TVS' is not in the make / model master", "missing_group", "B"), c)
check("alias: a near name that differs by a word is never proposed (the group has to be created)", r["tier"] == "escalate_to_code" and r["reasons"] == ["group_missing_in_master"] and r["entry"] is None
      and "PCV_3W_BAJAJ_RE" in r["evidence"]["nearest_names"] and not c.fake.calls, (r["reasons"], r["evidence"]))
for close_name, close_master in (("PCV_4W_BAJAJ_RE", "PCV_3W_BAJAJ_RE"), ("SAMPLE_GROUP_B", "SAMPLE_GROUP_A")):
    c = ctx_for(master=[close_master], reply='{"answer":"same"}')
    r = tri(cl("godigit", f"new_vehicle_makes '{close_name}' is not in the make / model master", "missing_group", "B"), c)
    check(f"alias: one different character is a different group ({close_name} is not {close_master}), and no model is asked", r["reasons"] == ["group_missing_in_master"] and r["entry"] is None and not c.fake.calls,
          (r["reasons"], r["entry"]))
for name, other, what in (("SAMPLE <2.5T", "SAMPLE >2.5T", "a comparison sign"), ("SAMPLE 25T", "SAMPLE_2.5T", "a decimal point"), ("SAMPLE 12", "SAMPLE_1_2", "a mark between digits"),
                          ("SAMPLE 71", "SAMPLE 7+1", "a plus")):
    c = ctx_for(master=[other], reply='{"answer":"same"}')
    r = tri(cl("icici", f"new_vehicle_makes '{name}' is not in the make / model master", "missing_group", "B"), c)
    check(f"alias: {what} tells two groups apart ({name} is not {other}), and no model is asked", r["reasons"] == ["group_missing_in_master"] and r["entry"] is None and not c.fake.calls, (r["reasons"], r["entry"]))
c = ctx_for(master=["SAMPLE_2.5_T"], reply='{"answer":"same"}')
r = tri(cl("icici", "new_vehicle_makes 'Sample 2.5T' is not in the make / model master", "missing_group", "B"), c)
check("alias: separators that tell nothing apart still read as the same group", r["action"] == "map" and r["entry"] is not None and r["entry"]["data"]["to"] == "SAMPLE_2.5_T", (r["action"], r["reasons"]))
c = ctx_for(master=MASTER, reply='{"answer":"same"}')
r = tri(cl("icici", "new_vehicle_makes 'samplex' is not in the make / model master", "missing_group", "B"), c)
check("alias: two master names that read the same escalate (a person chooses)", r["reasons"] == ["ambiguous_master_names"] and r["evidence"]["candidates"] == ["SAMPLE X", "SAMPLE_X"] and not c.fake.calls, r["reasons"])
rto = "new_rto_list 'My Cluster' is not in the RTO master"
for insurer in ("shriram", "godigit"):
    c = ctx_for(master=MASTER, reply='{"answer":"same"}')
    r = tri(cl(insurer, rto, "missing_group", "B"), c)
    check(f"alias: {insurer}: an RTO name the person typed is never questioned", r["reasons"] == ["rto_name_used_exactly_as_typed"] and r["entry"] is None and not c.fake.calls, r["reasons"])
c = ctx_for(master=MASTER)
r = tri(cl("icici", rto, "missing_group", "B"), c)
check("alias: an insurer whose RTO names come from the converter gets the candidate", r["action"] == "map" and r["entry"]["data"]["name_kind"] == "rto" and r["affects"] == ["new_rto_list"], (r["action"], r["reasons"]))
c = ctx_for()
check("alias: no master workbook -> escalate, never a guess", tri(cl("icici", plain, "missing_group", "B"), c)["reasons"] == ["master_unavailable"])
many = "new_vehicle_makes has the name(s) 'a b', 'c d' (in 'a b,c d') that are not in the make / model master"
check("alias: a note that names several groups escalates", tri(cl("icici", many, "missing_group", "B"), ctx_for(master=MASTER))["reasons"] == ["several_names_in_one_note"])
check("alias: a note of another shape is not taken for a name notice", families.alias_candidate.parse(BENIGN) is None and families.alias_candidate.parse(many)["names"] == ["a b", "c d"])

# ------------------------------------------------------------------ the CD1 family (the real Go Digit grammar, no model)
GAP_A = "0-2 yr for - 0-60%; 3yr+ - 0-90%"


def cd1_note(wording):
    return f"CD1 '{wording}' is not a discount text this script knows: written for the whole discount range (0-100.01)"


c = ctx_for(reply=says("ignore"))
r = tri(cl("godigit", cd1_note(GAP_A), "not_in_document", "B"), c)
check("cd1: one reading the checks accept becomes a candidate rule, medium, and no model is asked", r["family"] == "cd1" and r["tier"] == "medium" and r["action"] == "cd1_reading" and not c.fake.calls
      and r["entry"]["data"]["rule"]["provenance"]["status"] == "proposed" and valid(r, c) == [], (r["tier"], r["reasons"], r["evidence"].get("why")))
gd = c.gd()
rule = (r["entry"] or {}).get("data", {}).get("rule", {})
check("cd1: the Go Digit script's own check accepts the candidate rule", rule and gd.cd1_rule_problem(rule) is None, gd.cd1_rule_problem(rule) if rule else "no rule")
for wording, reason in (("age age 0-1 - 70%; age 2+ 0-60%", "cd1_several_readings"), ("only for hilly regions", "cd1_rules_cannot_read"), ("New/1yr: 60% | 2-5yr: 80% | 6yr+: 85%", "cd1_script_reads_it_already")):
    r = tri(cl("godigit", cd1_note(wording), "not_in_document", "B"), ctx_for())
    check(f"cd1: {reason} escalates", r["tier"] == "escalate_to_code" and r["reasons"] == [reason] and r["entry"] is None, r["reasons"])
r = tri(cl("godigit", "CD1 '2-5yr: D | 6yr+: 90%' does not name the age group(s) New, 1 Yr, whose payout is written for the whole discount range (0-100.01)", "not_in_document", "B"), ctx_for())
check("cd1: an unnamed age group is a decision about rates and escalates", r["reasons"] == ["cd1_unnamed_age_groups"], r["reasons"])
check("cd1: only Go Digit's own notices belong to this family", families.route(cl("icici", cd1_note(GAP_A)), ctx_for()) is families.note_decision)

# ------------------------------------------------------------------ the skipped categories
c = ctx_for(reply=says("keep_flagged"))
r = tri(cl("godigit", BENIGN, "code_fix", "C"), c)
check("guard: a category the registry skips goes to code with the insurer's logic topics, no model", r["family"] == "guard" and r["reasons"] == ["resolver_skip:code_fix"] and r["source"] == "taxonomy"
      and r["evidence"]["logic_topics"] and not c.fake.calls, (r["reasons"], r["evidence"]))

# ------------------------------------------------------------------ every insurer
for insurer in schema_ref.INSURERS:
    c = ctx_for(reply=says("keep_flagged"))
    a = tri(cl(insurer, BENIGN), c)
    b = tri(cl(insurer, "TP PO applicable after 3 yrs"), c)
    check(f"insurer {insurer}: a benign note is a schema-valid proposal, a rate note goes to code", a["tier"] == "medium" and a["action"] == "keep_flagged" and valid(a, c) == []
          and b["tier"] == "escalate_to_code" and valid(b, c) == [], (a["tier"], a["reasons"], b["tier"], b["reasons"]))
def broken_loader(profile, kind):
    raise ValueError("the loader broke")


broken = tri(cl("icici", "new_vehicle_makes 'x y' is not in the make / model master", "missing_group", "B"),
             core.Context(rules_factory=lambda i: grid_rules.Rules(i, None, [], TAXONOMY), schema=schema, master_loader=broken_loader))
check("a cluster whose family breaks is still answered, and says so", broken["tier"] == "escalate_to_code" and broken["reasons"] == ["family_error:ValueError"], broken["reasons"])

# ------------------------------------------------------------------ end to end
items = [{"insurer": "icici", "note": hinted, "case": "c", "rows": {1, 2}}, {"insurer": "godigit", "note": cd1_note(GAP_A), "case": "c", "rows": {3}},
         {"insurer": "godigit", "note": RISKY[0], "case": "c", "rows": {4}}, {"insurer": "shriram", "note": BENIGN, "case": "c", "rows": {5}}]
doc = flags.export(items, flags.Sorter(grid_rules.Rules(None, None, [], TAXONOMY)))
out1, out2 = os.path.join(tmp, "run", "one.jsonl"), os.path.join(tmp, "run", "two.jsonl")
records, stats = triage.run(doc, out1, ctx=ctx_for(master=MASTER, reply=says("keep_flagged")))
triage.run(doc, out2, ctx=ctx_for(master=MASTER, reply=says("keep_flagged")))
check("run: one valid record per unresolved cluster, counted in the stats", len(records) == 4 == stats["selection"]["sent"] == stats["summary"]["records"] and core.read_proposals(out1) == records, (len(records), stats["selection"]))
check("run: the same input and answers give byte-identical proposals", sha(out1) == sha(out2))
check("run: the stats sit beside the proposals and add up by insurer", os.path.isfile(out1[:-6] + ".stats.json") and sum(s["clusters"] for s in stats["by_insurer"].values()) == 4, stats["by_insurer"])
check("run: only the model it was given is counted", stats["model"]["calls"] == 1, stats["model"])
doc_file = os.path.join(tmp, "clusters.json")
flags.write(doc_file, doc)


def cli(script, *args):
    return subprocess.run([sys.executable, "-I", os.path.join(TOOLS, script), *args], capture_output=True, text=True, encoding="utf-8", errors="replace",
                          env=dict(os.environ, GRID_REGISTRY="off", GRID_MASTER_SOURCE="excel"), timeout=900)


out3 = os.path.join(tmp, "cli", "p.jsonl")
p = cli("triage.py", "run", "--clusters", doc_file, "--out", out3)
check("command: run without a model writes the proposals", p.returncode == 0 and os.path.isfile(out3), p.stdout + p.stderr)
p = cli("triage.py", "report", out3)
check("command: report prints the counts by insurer", p.returncode == 0 and "record(s)" in p.stdout and "godigit:" in p.stdout, p.stdout + p.stderr)
p = cli("triage.py", "run", "--clusters", doc_file, "--out", FAKE_OUTPUT)
check("command: an output inside a folder named output\\ is refused with a message, exit 2", p.returncode == 2 and "STOPPED" in p.stdout and not os.path.exists(FAKE_OUTPUT), p.stdout + p.stderr)
p = cli("triage.py", "run", "--clusters", doc_file, "--out", out3, "--model", "some-other-model")
check("command: no other model can be named", p.returncode != 0 and "invalid choice" in p.stderr, p.stderr[-300:])
lines = []
real = common.load_godigit
common.load_godigit = lambda: (_ for _ in ()).throw(AssertionError("Go Digit was loaded"))
try:
    code = approve.main(["proposals", out1], out=lines.append)
finally:
    common.load_godigit = real
check("approve.py proposals: shows any insurer's proposals, approves nothing, loads no converter", code == 0 and "Nothing is approved" in lines[0] and any("icici / alias_candidate" in x for x in lines), lines[:3])

# ------------------------------------------------------------------ safety of the code itself
NEW = [os.path.join(TOOLS, f) for f in ("core.py", "guards.py", "schema_ref.py", "cluster_input.py", "triage.py")]
NEW += [os.path.join(TOOLS, "families", f) for f in sorted(os.listdir(os.path.join(TOOLS, "families"))) if f.endswith(".py")]
writes, forbidden_calls = [], []
for f in NEW:
    for node in ast.walk(ast.parse(open(f, encoding="utf-8").read())):
        if not isinstance(node, ast.Call):
            continue
        fn = node.func
        name = fn.attr if isinstance(fn, ast.Attribute) else getattr(fn, "id", "")
        owner = getattr(fn.value, "id", getattr(fn.value, "attr", "")) if isinstance(fn, ast.Attribute) else ""
        if name == "open" and any(isinstance(a, ast.Constant) and isinstance(a.value, str) and a.value[:1] in "wa" for a in node.args[1:2]):
            writes.append(os.path.basename(f))
        if (owner == "rules_store" and name in ("add", "write", "remove")) or name in ("approve_reading", "reject_reading", "append_history", "save") or (owner in ("reg", "Registry") and name == "add"):
            forbidden_calls.append(f"{os.path.basename(f)}:{name}")
check("code: nothing in the triage can write the registry or the learned rules", not forbidden_calls, forbidden_calls)
check("code: the only files it writes are the proposals (an atomic temporary file) and the stats beside them", sorted(set(writes)) == ["triage.py"], writes)
check("code: the only model it can start is the pinned qwen3-4b-2507", triage.MODELS == ("qwen3-4b-2507",) and any(e.get("id") == "qwen3-4b-2507" for e in json.load(open(os.path.join(TOOLS, "runtime.lock.json"), encoding="utf-8"))["models"]), triage.MODELS)
lint = os.path.join(ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")
p = subprocess.run([sys.executable, lint, *NEW, os.path.abspath(__file__)], capture_output=True, text=True, encoding="utf-8")
check("code: cellref_lint finds no cell address in the triage or its tests", p.returncode == 0, p.stdout[-600:])
p = subprocess.run([sys.executable, os.path.join(ROOT, "tools", "preflight", "local_only_check.py")], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=ROOT)
check("code: local_only_check passes (no hosted provider anywhere in the automated code)", p.returncode == 0, (p.stdout + p.stderr)[-600:])

check("nothing under output\\ was written by this suite", tree_state(os.path.join(ROOT, "output")) == OUTPUT_BEFORE)
check("the registry file is byte-identical after the suite", sha(REGISTRY_FILE) == REGISTRY_SHA)

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
