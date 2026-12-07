"""registry/search.py - suggestions only: rank fusion, the number and polarity guard, the word-only fallback, a stand-in embedder, and that nothing searched is ever applied.

No model is started and every store is a temporary one; the end of the suite checks that the project's registry is as it was."""
import datetime
import difflib
import glob
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for path in (os.path.join(ROOT, "tools"), ROOT):
    sys.path.insert(0, path)

TMP = tempfile.mkdtemp(prefix="search_tests_")
os.environ.update(GRID_RUNS_DIR=os.path.join(TMP, "runs"), GRID_REGISTRY_FILE=os.path.join(TMP, "registry.json"), GRID_FEEDBACK_STORE=os.path.join(TMP, "feedback"),
                  GRID_WEB_DB=os.path.join(TMP, "no-app.db"), GRID_EMBED_MODEL="off", GRID_REGISTRY="off")

from registry import registry, search  # noqa
from approval import board  # noqa

results = []
REAL = os.path.join(ROOT, "registry", "rules_registry.json")


def check(name, cond, detail=""):
    results.append(bool(cond))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {str(detail)[:400]}"))


def fingerprint(path):
    if not os.path.isfile(path):
        return "absent"
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


REAL_BEFORE = fingerprint(REAL)

# ---------------------------------------------------------------- rank fusion
merged = search.rrf([["a", "b", "c"], ["c", "a", "d"]])
check("rrf: an entry near the top of both lists beats one that tops only one", [i for i, _ in merged] == ["a", "c", "b", "d"], merged)
check("rrf: the score is the sum of 1 / (60 + place)", abs(dict(merged)["a"] - (1 / 61 + 1 / 62)) < 1e-12 and abs(dict(merged)["d"] - 1 / 63) < 1e-12, merged)
check("rrf: equal scores keep a fixed order, and one list keeps its own", [i for i, _ in search.rrf([["y"], ["x"]])] == ["x", "y"] and [i for i, _ in search.rrf([["q", "p"]])] == ["q", "p"]
      and search.rrf([[], []]) == [])

# ---------------------------------------------------------------- the number and polarity guard
for here, there, only_here, only_there in (
        ("GCV <7.5T", "GCV >7.5T", ["<"], [">"]),
        ("Payout after 3 yrs", "Payout up to 3 yrs", ["after"], ["up to"]),
        ("Hazardous PO 5% less", "Hazardous PO 5% extra", ["less"], ["extra"]),
        ("STP allowed", "STP not allowed", ["allowed"], ["not allowed"]),
        ("DL +2% note", "DL -2% note", ["+"], ["-"]),
        ("Petrol only", "Diesel only", ["petrol"], ["diesel"]),
        ("All RTOs except MH", "All RTOs only MH", ["except"], ["only"]),
        ("10+ age declined", "10 age declined", ["10+"], ["10"]),
        ("Declined above 3 yrs", "Declined above 10 yrs", ["3 yrs"], ["10 yrs"])):
    d = search.differences(here, there)
    check(f"guard: '{here}' and '{there}' are marked as different", d and d["here"] == only_here and d["there"] == only_there, d)
d = search.differences("5% after 3 yrs", "3% after 5 yrs")
check("guard: the same digits in other places still differ", d and d["here"] == ["5%", "3 yrs"], d)
check("guard: the same two items the other way round are called a different order", (search.differences("less 5%", "5% less") or {}).get("order") is True, search.differences("less 5%", "5% less"))
for a, b in (("less than 1500 CC", "<1500cc"), ("upto3 years", "Up to 3 Yrs"), ("9 - 25 years", "9-25 years"), ("7.5 ton", "7.50T"), ("Not allowed for taxi", "Declined for taxi"),
             ("1,500 CC and above", "1500 cc and above")):
    check(f"guard: '{a}' and '{b}' say the same", search.differences(a, b) is None, (search.signature(a), search.signature(b)))

# ---------------------------------------------------------------- what the converters' own match cannot tell apart
check("the converters' match still ignores < > and numbers (when this changes, revisit the two warnings)",
      registry.fold_key("<10 age is declined") == registry.fold_key(">10 age is declined") and registry.fold_key("after 3 yrs") == registry.fold_key("after 5 yrs"))
check("a card says what a rule would not tell apart, and nothing for a percentage or a <placeholder>",
      search.folded_away("<10 age declined") == ["numbers", "signs (< > + -)"] and search.folded_away("TP PO after 3 yrs") == ["numbers"] and search.folded_away("PO will be 5% less") == []
      and search.folded_away("a new mapping needs to be created: <sheet> - <items>") == [] and search.folded_away("EXL RTO codes 03, 06, 18") == [])
loose = search.loose_silences(["1000-1500CC and >10 age is declined", "PO will be 7% less", "Payout after 3 yrs"],
                              ["1000-1500CC and <10 age is declined", "PO will be 5% less", "Payout after 3 yrs"])
check("a silenced note whose rule states the opposite is reported; a changed percentage and an exact rule are not",
      [(n, x["here"], x["there"]) for n, _, x in loose] == [("1000-1500CC and >10 age is declined", [">"], ["<"])], loose)
import run_month  # noqa
said = run_month.silence_warnings({"report": {"notes_silenced": ["Payout -2% on DL RTOs"]}, "channels": {"standing": ["Payout +2% on DL RTOs"]}})
check("run_month warns about it in plain words", len(said) == 1 and "another condition" in said[0] and "check those rows" in said[0], said)

# ---------------------------------------------------------------- a registry of our own
reg = registry.Registry.load(os.environ["GRID_REGISTRY_FILE"], missing_ok=True)
YES = {"by": "user", "on": "2026-12-07"}


def add(ns, section, data, ref, script="shriram_broker", **kw):
    kw.setdefault("approved", YES)
    reg.add(ns, section, data, source={"store": "manual", "ref": ref, "legacy_kind": ""}, script=script, created="2026-12-07", **kw)


add("shriram", "standing_notes", {"action": "ignore", "text": "Payout after 3 yrs of age"}, "t#after")
add("shriram", "standing_notes", {"action": "explain", "text": "Hazardous goods payout is less"}, "t#haz", explanation="the MIS has no hazardous field")
add("sbi", "standing_notes", {"action": "keep_flagged", "text": "GCV >7.5T is declined"}, "t#gvw", script="sbi")
add("sbi", "aliases", {"action": "map", "name_kind": "rto", "from": "OLD NAME", "to": "NEW GROUP"}, "t#alias", script=None)
add("sbi", "standing_notes", {"action": "standing_reason", "text": "Rates exclude GST on every card", "reason": "not yet reviewed (imported)"}, "t#gst", script="sbi",
    approved=None, status="unreviewed")
reg.save(os.environ["GRID_REGISTRY_FILE"])
docs = search.documents()
by_text = {d["text"]: d for d in docs}
check("every registry entry is a document, with what was decided in words", len(docs) == 5 and by_text["Hazardous goods payout is less"]["ruling"] == "explained"
      and by_text["OLD NAME"]["ruling"] == "rto name mapped to NEW GROUP" and "not yet reviewed" in by_text["Rates exclude GST on every card"]["ruling"], [d["ruling"] for d in docs])
check("suggestions show only approved decisions", sorted(d["text"] for d in search.rulings(docs)) == ["GCV >7.5T is declined", "Hazardous goods payout is less", "OLD NAME", "Payout after 3 yrs of age"])

got = search.search("Payout up to 3 yrs of age", docs, mode="word")
check("word search finds the near wording and marks the opposite condition", got["results"][0]["text"] == "Payout after 3 yrs of age" and got["results"][0]["differs"]["there"] == ["after"], got["results"][:1])
got = search.search("new group", docs, mode="word")
check("a mapping is found by its target name, and a search without a condition carries no warning", got["results"][0]["text"] == "OLD NAME" and got["results"][0]["differs"] is None, got["results"][:1])
check("a display label is not searched", search.search("sorting explained flagged", docs, mode="word")["results"] == [])
index = search.Bm25({"x": "tanker only", "y": "payout less", "z": "payout less after", "w": "payout tanker"})
check("suggestions need two shared words, or one that few entries have", index.rank("payout", strict=True) == [] and index.rank("payout less", strict=True)[:2] == ["y", "z"]
      and index.rank("after", strict=True) == ["z"], index.rank("payout less", strict=True))

# ---------------------------------------------------------------- the word-only fallback
sys.path.append(os.path.join(ROOT, "tools", "wording_proposer"))
import embedder  # noqa

check("switched off: no embedder, and why", embedder.local_embedder({"GRID_EMBED_MODEL": "off"}) == (None, "meaning search is switched off"))
none, why = embedder.local_embedder({"GRID_EMBED_MODEL": "no-such-model"})
check("a model that is not pinned: no embedder, and why", none is None and "no-such-model" in why, why)


class _Fetch:
    @staticmethod
    def load_lock():
        return {"models": [{"id": "tiny", "role": "embedding", "file": "tiny.gguf", "sha256": "0" * 64}]}

    @staticmethod
    def folder(kind, entry):
        return os.path.join(TMP, "nowhere")


real_fetch = embedder.fetch
embedder.fetch = _Fetch
none, why = embedder.local_embedder({})
embedder.fetch = real_fetch
check("a pinned model that is not on this machine: no embedder, and why", none is None and "not on this machine" in why, why)
check("a word search asks for no model", embedder.for_mode("word") == (None, ""))

word = [r["id"] for r in search.search("hazardous payout", docs, mode="word")["results"]]
for mode in ("hybrid", "meaning"):
    model, reason = embedder.for_mode(mode)                          # switched off for this whole suite
    got = search.search("hazardous payout", docs, mode=mode, embedder=model, reason=reason)
    check(f"{mode} with no local model answers with word search and says why", got["mode"] == "word" and "switched off" in got["note"] and [r["id"] for r in got["results"]] == word, got["note"])
got = search.search("hazardous payout", docs, mode="hybrid")
check("a caller that passes no model gets word search, with a note", got["mode"] == "word" and got["note"] == "no local embedding model is installed", got["note"])


class Broken:
    id, query_prefix, doc_prefix, floor = "broken", "", "", 0.0

    def __enter__(self):
        raise search.EmbedderError("the llama.cpp server is not there")

    def __exit__(self, *exc):
        pass


got = search.search("hazardous payout", docs, mode="hybrid", embedder=Broken())
check("a model that cannot start: word search, with the reason", got["mode"] == "word" and "llama.cpp" in got["note"] and [r["id"] for r in got["results"]] == word, got)


# ---------------------------------------------------------------- meaning search with a stand-in model
class Stub:
    """vectors by a few concepts, so 'dangerous cargo commission' means what 'hazardous goods payout' means"""
    id, query_prefix, doc_prefix, floor = "stub-1", "", "", 0.0
    CONCEPTS = {"hazardous": 0, "dangerous": 0, "goods": 1, "cargo": 1, "payout": 2, "commission": 2, "after": 3, "upto": 3, "up": 3, "age": 4, "yrs": 4}

    def __init__(self):
        self.embedded = []

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        pass

    def embed(self, texts):
        self.embedded += texts
        out = []
        for t in texts:
            v = [0.0] * 6
            for w in re.findall(r"[a-z]+", t.lower()):
                if w in self.CONCEPTS:
                    v[self.CONCEPTS[w]] = 1.0
            v[5] = 0.01
            out.append(v)
        return out


stub = Stub()
check("word search cannot find another wording of the same thing", search.search("dangerous cargo commission", docs, mode="word")["results"] == [])
got = search.search("dangerous cargo commission", docs, mode="meaning", embedder=stub)
check("meaning search can, with its similarity", got["mode"] == "meaning" and got["results"][0]["text"] == "Hazardous goods payout is less" and got["results"][0]["similarity"] > 0.9
      and got["results"][0]["word_rank"] is None, got["results"][:1])
cache = glob.glob(os.path.join(os.environ["GRID_RUNS_DIR"], "search_cache", "*.json"))
before = len(stub.embedded)
got = search.search("hazardous payout", docs, mode="hybrid", embedder=stub)
check("hybrid merges both rankings", got["mode"] == "hybrid" and got["results"][0]["text"] == "Hazardous goods payout is less" and got["results"][0]["word_rank"] == 1
      and got["results"][0]["meaning_rank"] == 1, got["results"][:1])
check("the entries' vectors are kept under the runs folder: the next search embeds only its question", len(cache) == 1 and len(stub.embedded) == before + 1, (cache, stub.embedded[before:]))

# ---------------------------------------------------------------- the request to the local server, against a stand-in on this computer
import http.server  # noqa
import threading  # noqa

import llm_server  # noqa

ANSWER = {"data": [{"index": 1, "embedding": [0.0, 1.0]}, {"index": 0, "embedding": [1.0, 0.0]}]}


class Handler(http.server.BaseHTTPRequestHandler):
    def do_POST(self):
        self.rfile.read(int(self.headers["Content-Length"]))
        body = json.dumps(ANSWER).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        pass


local = http.server.HTTPServer(("127.0.0.1", 0), Handler)
threading.Thread(target=local.serve_forever, daemon=True).start()
client = embedder.LlamaEmbedder({"id": "tiny", "sha256": "0" * 64, "role": "embedding"})
client.server = object.__new__(llm_server.Server)
client.server.port = local.server_address[1]
check("the vectors come back in the order of the texts", client.embed(["first", "second"]) == [[1.0, 0.0], [0.0, 1.0]])
ANSWER = {"error": "no embeddings here"}
try:
    client.embed(["first"])
    said = ""
except search.EmbedderError as e:
    said = str(e)
check("an answer without vectors is the search's own error, so it falls back to words", said.startswith("the local embedding request failed"), said)
local.shutdown()

# ---------------------------------------------------------------- nothing searched is ever applied
APPLIES = [os.path.join(ROOT, "grid_core", f) for f in os.listdir(os.path.join(ROOT, "grid_core")) if f.endswith(".py")]
APPLIES += glob.glob(os.path.join(ROOT, "*_to_config.py")) + [os.path.join(ROOT, "tools", "approval", f) for f in ("decide.py", "ledger.py", "items.py", "runstore.py")]
IMPORTS = re.compile(r"from\s+registry\s+import[^\n]*\bsearch\b|import\s+registry\.search|from\s+registry\.search|registry_search")
found = [os.path.relpath(p, ROOT) for p in APPLIES if IMPORTS.search(open(p, encoding="utf-8").read())]
check("no converter, grid_core module or decision step imports the search", len(APPLIES) > 15 and not found, found)
used = set(re.findall(r"registry_search\.(\w+)", open(os.path.join(ROOT, "run_month.py"), encoding="utf-8").read()))
check("run_month uses only the difference warning from it, never a search result", used == {"loose_silences", "describe"}, used)

NOTE, TWIN = "Payout after 3 yrs of age", "Payout up to 3 yrs of age"
run = os.path.join(os.environ["GRID_RUNS_DIR"], "2026-12", "shriram_broker")
os.makedirs(run, exist_ok=True)
with open(os.path.join(run, "run.json"), "w", encoding="utf-8") as fh:
    json.dump({"schema": "run_month.v1", "insurer": "shriram", "script": "shriram_broker", "month": "2026-12", "status": "waiting_approval", "attempts": 1, "updated": "2026-12-07T10:00:00",
               "draft": {"rows": 20, "flagged": 12}}, fh)
with open(os.path.join(run, "items.json"), "w", encoding="utf-8") as fh:
    json.dump({"schema": "approval_items.v1", "items": [{"id": "it-twin", "kind": "note", "insurer": "shriram", "script": "shriram_broker", "month": "2026-12", "title": TWIN,
                                                        "wordings": [TWIN], "grid_notes": {}, "rows": 12, "settled": False, "risk": []}]}, fh)
registry_before = fingerprint(os.environ["GRID_REGISTRY_FILE"])


def api(request):
    done = subprocess.run([sys.executable, "-I", "-X", "utf8", os.path.join(ROOT, "tools", "approval", "api.py")], input=json.dumps(request), capture_output=True, text=True,
                          encoding="utf-8", env=dict(os.environ), cwd=ROOT)
    return json.loads(done.stdout)


answer = api({"op": "similar"})
nearest = (answer.get("similar", {}).get("it-twin") or [{}])[0]
check("the queue gives the cluster its nearest past ruling, with the opposite condition marked", answer.get("ok") and nearest.get("text") == NOTE and nearest["differs"]["there"] == ["after"], answer)
check("standing reasons waiting for review are not clusters: no suggestions for them", list(answer.get("similar", {})) == ["it-twin"], list(answer.get("similar", {})))
view = board.view()
twin = next(i for i in view["items"] if i["id"] == "it-twin")
check("the near twin stays pending: a similar ruling decides nothing", twin["status"] == "pending", twin["status"])
check("its card says what a rule would not tell apart", twin["folds"] == ["numbers"], twin.get("folds"))
answer = api({"op": "search", "q": TWIN, "mode": "hybrid"})
check("the search request answers with word search when there is no model", answer.get("ok") and answer["mode"] == "word" and answer["total"] == 5 and answer["results"][0]["text"] == NOTE, answer)
check("an empty search is refused in words", api({"op": "search", "q": "  "}) == {"ok": False, "error": "type what to search for"})
check("searching writes nothing to the registry", fingerprint(os.environ["GRID_REGISTRY_FILE"]) == registry_before)

# the engine itself, loaded as a converter loads it: only the rule's own (folded) wording is silenced, whatever a search would rank
import numpy  # noqa
import pandas  # noqa
import grid_core  # noqa

# probe.py is never written: install() only wants the converter to sit in this checkout
space = {"__name__": "probe", "__file__": os.path.join(ROOT, "probe.py"), "os": os, "re": re, "sys": sys, "np": numpy, "pd": pandas, "difflib": difflib, "dt": datetime, "math": math,
         "time": time, "traceback": traceback, "EXCEL_EXTS": (".xlsx",), "IN_COLAB": False, "KEY_COLUMNS": [], "OUTPUT_FOLDER": TMP, "colab_files": None}
grid_core.install(space, insurer="shriram", script="shriram_broker")
channel = os.path.join(TMP, "standing.json")
with open(channel, "w", encoding="utf-8") as fh:
    json.dump([NOTE], fh)
os.environ["GRID_STANDING_NOTES_FILE"] = channel
review = space["ManualReview"]()
review.flag(TWIN)
review.flag(NOTE)
os.environ.pop("GRID_STANDING_NOTES_FILE")
top = search.search(TWIN, docs, mode="meaning", embedder=Stub())["results"][0]
check("the engine still flags the near twin that meaning search ranks first at similarity 1.0", top["text"] == NOTE and top["similarity"] == 1.0 and [t for t, _ in review.items] == [TWIN],
      (top["text"], top["similarity"], review.items))

# ---------------------------------------------------------------- the command line
done = subprocess.run([sys.executable, "-X", "utf8", os.path.join(ROOT, "tools", "approval", "search_rules.py"), TWIN, "--top", "3"], capture_output=True, text=True, encoding="utf-8",
                      env=dict(os.environ), cwd=ROOT)
check("the command line shows the matches and the warning badge", done.returncode == 0 and "!! DIFFERS" in done.stdout and "meaning search is off" in done.stdout, done.stdout + done.stderr)

check("the project's registry is as it was", fingerprint(REAL) == REAL_BEFORE)
shutil.rmtree(TMP, ignore_errors=True)
failed = results.count(False)
print(f"\n{results.count(True)} passed, {failed} failed")
sys.exit(1 if failed else 0)
