"""Checks of the local-model tools (tools/wording_proposer: fetch.py, llm_server.py, llm_proposer.py, bake_off.py) WITHOUT a model: a local test server stands in for the download host and for llama.cpp.

  * fetch.py downloads only what the lock names and only by name, checks size and SHA-256, resumes a broken download, never overwrites, never keeps a wrong file, refuses a URL outside the two hosts and
    an unsafe zip;
  * the model's reply is forced to be pieces of the text (the grammar), turned into token spans by Python, and judged by the script's four checks: a fake model that answers like the baseline reads
    every new wording correctly, a fake model that lies or rambles is refused, "not sure" is an answer;
  * the server is started only on 127.0.0.1, offline, without a web UI, deterministic; a conversion run never starts it;
  * the sealed test split is looked at once per model.
Run:  .venv\\Scripts\\python.exe tests\\llm_proposer_tests.py"""
import contextlib
import hashlib
import http.server
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "tools", "wording_proposer"))
import baseline_cd1  # noqa: E402
import bake_off  # noqa: E402
import build_benchmark  # noqa: E402
import common  # noqa: E402
import fetch  # noqa: E402
import llm_proposer as lp  # noqa: E402
import llm_server  # noqa: E402
import score_cd1  # noqa: E402

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


tmp = tempfile.mkdtemp()


# ================================================================ 1. fetch.py against a local server (Range requests included)
class Handler(http.server.BaseHTTPRequestHandler):
    blobs, ranges, ignore_range, fail_first, hits = {}, [], False, 0, 0

    def do_GET(self):
        Handler.hits += 1
        if Handler.fail_first > 0:                                         # a server (or a network) that is not there for the first requests
            Handler.fail_first -= 1
            self.send_response(503)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        data = Handler.blobs.get(self.path)
        if data is None:
            self.send_response(404)
            self.end_headers()
            return
        rng = self.headers.get("Range")
        Handler.ranges.append(rng)
        if rng and not Handler.ignore_range:
            start = int(rng.split("=")[1].split("-")[0])
            self.send_response(206)
            self.send_header("Content-Range", f"bytes {start}-{len(data) - 1}/{len(data)}")
            body = data[start:]
        else:
            self.send_response(200)
            body = data
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *a):
        pass


srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
threading.Thread(target=srv.serve_forever, daemon=True).start()
host_url = f"http://127.0.0.1:{srv.server_address[1]}"                          # the local stand-in for the download host
base = host_url
blob = bytes(range(256)) * 4000                                           # about 1 MB, not periodic in a way that hides a wrong resume offset
model_blob = os.urandom(300_000)
zbuf = io.BytesIO()
with zipfile.ZipFile(zbuf, "w") as z:
    z.writestr("llama-server.exe", b"MZ fake")
    z.writestr("lib/a.dll", b"dll")
zip_blob = zbuf.getvalue()
Handler.blobs = {"/model.gguf": model_blob, "/blob.bin": blob, "/rt.zip": zip_blob}
sha = lambda b: hashlib.sha256(b).hexdigest()


def lock_of(**over):
    lock = {"format": "wording_proposer.lock.v1",
            "runtime": {"id": "rt-1", "what": "x", "file": "rt.zip", "url": host_url + "/rt.zip", "bytes": len(zip_blob), "sha256": sha(zip_blob), "license": "MIT", "unpack_to": "bin"},
            "models": [{"id": "m-1", "what": "x", "file": "m.gguf", "url": host_url + "/model.gguf", "bytes": len(model_blob), "sha256": sha(model_blob), "license": "apache-2.0"},
                       {"id": "m-2", "what": "x", "file": "b.bin", "url": host_url + "/blob.bin", "bytes": len(blob), "sha256": sha(blob), "license": "apache-2.0"}]}
    for k, v in over.items():
        lock["models"][0][k] = v
    return lock


def quiet(fn, *a, **k):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = fn(*a, **k)
    return rc, buf.getvalue()


root = os.path.join(tmp, "r1")
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-1"], root=root, allow_local=True)
dest = os.path.join(root, "models", "m-1", "m.gguf")
check("fetch: a named file is downloaded, size and SHA-256 equal the lock's, no .part is left", rc == 0 and open(dest, "rb").read() == model_blob and not os.path.exists(dest + ".part"), out)
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-1"], root=root, allow_local=True)
check("fetch: the same name again does nothing ('already there'), the file is never fetched twice", rc == 0 and "already there" in out)
open(dest, "ab").write(b"x")
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-1"], root=root, allow_local=True)
check("fetch: a file that exists but is not the pinned one is NOT overwritten and is reported WRONG", rc == 1 and "WRONG" in out and open(dest, "rb").read() == model_blob + b"x", out)
rc, out = quiet(fetch.cmd_status, lock_of(), root)
check("fetch: status says WRONG for it and 'missing' for what is not there", "WRONG" in out and "missing" in out, out)
root = os.path.join(tmp, "r2")
rc, out = quiet(fetch.cmd_get, lock_of(sha256="0" * 64), ["m-1"], root=root, allow_local=True)
d2 = os.path.join(root, "models", "m-1")
check("fetch: a download whose SHA-256 is not the lock's is DELETED, never kept (exit 1)", rc == 1 and "not the pinned file" in out and not (os.path.exists(d2) and os.listdir(d2)), (out, os.listdir(d2) if os.path.exists(d2) else None))
rc, out = quiet(fetch.cmd_get, lock_of(bytes=len(model_blob) - 5), ["m-1"], root=root, allow_local=True)
check("fetch: a download of the wrong size is deleted as well", rc == 1 and "not the pinned file" in out and not (os.path.exists(d2) and os.listdir(d2)), out)
root = os.path.join(tmp, "r3")
part = os.path.join(root, "models", "m-2", "b.bin.part")
os.makedirs(os.path.dirname(part))
open(part, "wb").write(blob[:400_000])
Handler.ranges.clear()
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-2"], root=root, allow_local=True)
check("fetch: a broken download is RESUMED with a Range request from where it stopped, and the finished file is the pinned one", rc == 0 and Handler.ranges == ["bytes=400000-"] and open(os.path.join(root, "models", "m-2", "b.bin"), "rb").read() == blob, (Handler.ranges, out))
fetch.WAIT = (0,)                                                          # no waiting between attempts in the tests
root = os.path.join(tmp, "r3b")
Handler.fail_first, Handler.hits = 2, 0
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-1"], root=root, allow_local=True)
check("fetch: a network that is away for the first two attempts does not end the download - it is tried again and the finished file is the pinned one", rc == 0 and Handler.hits == 3 and open(os.path.join(root, "models", "m-1", "m.gguf"), "rb").read() == model_blob, (Handler.hits, out))
root = os.path.join(tmp, "r3c")
Handler.fail_first, Handler.hits = 99, 0
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-1"], root=root, allow_local=True)
Handler.fail_first = 0
check("fetch: a network that stays away is given up after six attempts, said so, and nothing wrong is kept", rc == 1 and Handler.hits == 6 and "could not finish" in out and not os.path.exists(os.path.join(root, "models", "m-1", "m.gguf")), (Handler.hits, out))
root = os.path.join(tmp, "r4")
part = os.path.join(root, "models", "m-2", "b.bin.part")
os.makedirs(os.path.dirname(part))
open(part, "wb").write(b"garbage that is not a prefix of the file"[:30])
Handler.ignore_range = True
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-2"], root=root, allow_local=True)
Handler.ignore_range = False
check("fetch: a server that ignores the Range request cannot make a file of 'garbage + whole file': the part is started again", rc == 0 and open(os.path.join(root, "models", "m-2", "b.bin"), "rb").read() == blob, out)
root = os.path.join(tmp, "r5")
os.makedirs(os.path.join(root, "models", "m-2"))
open(os.path.join(root, "models", "m-2", "b.bin.part"), "wb").write(b"z" * len(blob))
rc, out = quiet(fetch.cmd_get, lock_of(), ["m-2"], root=root, allow_local=True)
check("fetch: a part that is already as long as the file but wrong is judged and replaced, not extended past the end", rc == 0 and open(os.path.join(root, "models", "m-2", "b.bin"), "rb").read() == blob, out)
check("fetch: only https URLs of github.com / huggingface.co are accepted (a http URL, another host, a look-alike host are refused); a local test URL only with allow_local",
      fetch.url_problem("https://huggingface.co/a/b") is None and fetch.url_problem("https://github.com/x/y.zip") is None and fetch.url_problem("http://huggingface.co/a") is not None
      and fetch.url_problem("https://evil.example.com/a") is not None and fetch.url_problem("https://huggingface.co.evil.com/a") is not None and fetch.url_problem("https://github.com@evil.com/a") is not None
      and fetch.url_problem(base + "/x") is not None and fetch.url_problem(base + "/x", allow_local=True) is None)
root = os.path.join(tmp, "r6")
rc, out = quiet(fetch.cmd_get, lock_of(url="https://evil.example.com/model.gguf"), ["m-1"], root=root, allow_local=True)
check("fetch: a lock that points at another host downloads nothing", rc == 1 and "not an https URL" in out and not os.path.exists(os.path.join(root, "models", "m-1", "m.gguf")), out)
rc, out = quiet(fetch.cmd_get, lock_of(), [], root=os.path.join(tmp, "r7"), allow_local=True)
check("fetch: 'get' without a name downloads NOTHING (exit 2, it lists the names)", rc == 2 and "name what to download" in out and not os.path.exists(os.path.join(tmp, "r7")), out)
rc, out = quiet(fetch.cmd_get, lock_of(), ["everything"], root=os.path.join(tmp, "r7"), allow_local=True)
check("fetch: an unknown name downloads nothing", rc == 2 and "unknown" in out and not os.path.exists(os.path.join(tmp, "r7")))
root = os.path.join(tmp, "r8")
rc, out = quiet(fetch.cmd_get, lock_of(), ["rt-1"], root=root, allow_local=True)
check("fetch: the runtime zip is checked, then unpacked into its own NEW folder", rc == 0 and os.path.isfile(os.path.join(root, "runtime", "rt-1", "bin", "llama-server.exe")), out)
rc, out = quiet(fetch.cmd_get, lock_of(), ["rt-1"], root=root, allow_local=True)
check("fetch: ... and a second call finds it unpacked and does nothing", rc == 0 and "already unpacked" in out)
evil = os.path.join(tmp, "evil.zip")
with zipfile.ZipFile(evil, "w") as z:
    z.writestr("../escape.txt", "x")
dest_evil = os.path.join(tmp, "evil_out")
check("fetch: a zip with a parent-relative name is refused before anything is written", "unsafe" in (fetch.unpack(evil, dest_evil) or "") and not os.path.exists(dest_evil) and not os.path.exists(os.path.join(tmp, "escape.txt")))
for bad_name in ("/abs.txt", "C:/abs.txt", "a/../../b.txt"):
    with zipfile.ZipFile(evil, "w") as z:
        z.writestr(bad_name, "x")
    check(f"fetch: the zip name {bad_name!r} is refused", "unsafe" in (fetch.unpack(evil, dest_evil + "2") or ""))

# the unpacked folder is compared with the zip BYTE FOR BYTE: the zip's own hash says nothing about what sits unpacked beside it (a swapped program or an extra DLL would be run)
root = os.path.join(tmp, "r8")                                             # the runtime downloaded and unpacked above
zip_path = os.path.join(root, "runtime", "rt-1", "rt.zip")
unp = os.path.join(root, "runtime", "rt-1", "bin")
good, why = fetch.verify_unpacked(zip_path, unp)
check("fetch.verify_unpacked: a freshly unpacked folder equals the zip, file by file (nested names included)", good, why)
exe_file = os.path.join(unp, "llama-server.exe")
original = open(exe_file, "rb").read()
open(exe_file, "wb").write(b"XX fake")                                    # the same length as the real one (7 bytes), other bytes
good, why = fetch.verify_unpacked(zip_path, unp)
check("fetch.verify_unpacked: a program with the same size and other bytes is caught", not good and "llama-server.exe" in why, why)
rc, out = quiet(fetch.cmd_get, lock_of(), ["rt-1"], root=root, allow_local=True)
check("fetch get: an unpacked folder that is not the zip's is reported WRONG, exit 1, and NOT touched (never overwritten)", rc == 1 and "WRONG" in out and open(exe_file, "rb").read() == b"XX fake", out)
rc, out = quiet(fetch.cmd_status, lock_of(), root)
check("fetch status: ... and says so", "UNPACKED FOLDER IS WRONG" in out, out)
open(exe_file, "wb").write(original)
extra_file = os.path.join(unp, "evil.dll")
open(extra_file, "wb").write(b"x")
good, why = fetch.verify_unpacked(zip_path, unp)
check("fetch.verify_unpacked: an extra program or DLL beside the zip's files is caught", not good and "evil.dll" in why, why)
os.remove(extra_file)
os.remove(os.path.join(unp, "lib", "a.dll"))
good, why = fetch.verify_unpacked(zip_path, unp)
check("fetch.verify_unpacked: a missing file is caught", not good and "a.dll" in why, why)
good, why = fetch.verify_unpacked(zip_path, os.path.join(tmp, "nowhere"))
check("fetch.verify_unpacked: a folder that is not there is 'not unpacked'", not good and "not unpacked" in why, why)
halfway = os.path.join(tmp, "halfway.zip")
with zipfile.ZipFile(halfway, "w") as z:
    z.writestr("link", "a plain file")
    z.writestr("link/evil.txt", "a file below a file: the unpack fails here, after 'link' was written")
dest_half = os.path.join(tmp, "half_out")
msg = fetch.unpack(halfway, dest_half)
check("fetch.unpack: an archive that fails half way leaves NOTHING at the destination (a half-unpacked folder must never count as 'unpacked'), nor a .part folder",
      msg and "could not unpack" in msg and not os.path.exists(dest_half) and not os.path.exists(dest_half + ".part"), msg)
if os.name == "nt":
    collide = os.path.join(tmp, "collide.zip")
    with zipfile.ZipFile(collide, "w") as z:
        z.writestr("prog.dll", b"one")
        z.writestr("PROG.DLL", b"two")                                      # on Windows these two names are ONE file: the second would silently replace the first
    dest_col = os.path.join(tmp, "collide_out")
    msg = fetch.unpack(collide, dest_col)
    check("fetch.unpack: two names that differ only by case (one file on Windows) fail the byte-for-byte check and nothing is left behind", msg and "not the zip's" in msg and not os.path.exists(dest_col), msg)
lock = fetch.load_lock()
ents = fetch.entries(lock)
check("the real lock: the runtime and three models, every URL passes the host policy, sizes and SHA-256 are well formed, the revision is pinned in the model URLs",
      len(ents) == 4 and all(fetch.url_problem(e["url"]) is None and isinstance(e["bytes"], int) and e["bytes"] > 0 and re.fullmatch(r"[0-9a-f]{64}", e["sha256"]) for _, e in ents.values())
      and all(re.search(r"/resolve/[0-9a-f]{40}/", e["url"]) for k, e in ents.values() if k == "model") and "/releases/download/b12360/" in lock["runtime"]["url"], list(ents))
check("the real lock: models are permissively licensed (apache-2.0 or MIT) - nothing with use restrictions", all(e["license"] in ("apache-2.0", "MIT") for _, e in ents.values()), [(i, e["license"]) for i, (_, e) in ents.items()])
git = shutil.which("git")
if git:
    p = subprocess.run([git, "check-ignore", "tools/wording_proposer/models/x/y.gguf", "tools/wording_proposer/runtime/x/y.zip"], capture_output=True, text=True, cwd=ROOT)
    check("the downloaded files cannot be committed: the runtime and models folders are in .gitignore", p.returncode == 0 and len(p.stdout.split()) == 2, p.stdout + p.stderr)

# ================================================================ 2. the pieces of a text, the grammar, the reply
gd = common.load_godigit()
doc = build_benchmark.load()
T = "New/1yr:0%|2-5yr: 85% | 6yr+: 90%"
t, toks = gd.cd1_tokens(T)
cands = lp.candidates(t, toks, gd)
check("candidates: every piece is a token-aligned part of the text, none starts or ends on a separator mark, and each place maps back to its piece",
      cands and all(not (p[0] in gd.CD1_FILLER_MARKS or p[-1] in gd.CD1_FILLER_MARKS) and all(t[toks[a][0]:toks[b - 1][1]] == p for a, b in spans) for p, spans in cands.items()))
check("candidates: the phrases of the text are among them ('New', '1yr', '2-5yr', '85%', '6yr+'), a piece that is not in the text is not",
      all(x in cands for x in ("New", "1yr", "2-5yr", "85%", "6yr+")) and "95%" not in cands and "New/1yr:0%|2-5yr: 85% | 6yr+: 90% and more" not in cands)
check("candidates: a piece never has more than the window of tokens", all(b - a <= lp.WINDOW for spans in cands.values() for a, b in spans))
odd = 'cap "80" \\ x%'
for s in ('a"b', "c\\d", 'e"f\\g"h', "plain 80%"):
    lit = lp.literal(s)
    body = lit[1:-1].replace('\\"', '"').replace("\\\\", "\\")
    check(f"literal: the grammar literal of {s!r} produces exactly its JSON text (a quote or a backslash is escaped for JSON and for the grammar)", lit.startswith('"') and lit.endswith('"') and json.loads('"' + body + '"') == s, (lit, body))
g = lp.grammar(cands)
check("grammar: three rules and the pieces, the reply is compact JSON {\"groups\":[...]}, an empty list of groups is allowed ('not sure'), every piece appears as a literal",
      g.count("\n") == 4 and g.startswith("root ::=") and '(group ("," group)*)?' in g and "body ::=" in g and all(lp.literal(p) in g for p in cands))
digits = set(re.findall(r"\d+(?:\.\d+)?", t))
check("grammar: no number can be written that is not in the text (every digit run of the grammar is a digit run of the text)", set(re.findall(r"\d+(?:\.\d+)?", g.split("body ::=")[1])) <= digits, set(re.findall(r"\d+(?:\.\d+)?", g.split("body ::=")[1])) - digits)
good = '{"groups":[{"ages":["New","1yr"],"cap":"0%"},{"ages":["2-5yr"],"cap":"85%"},{"ages":["6yr+"],"cap":"90%"}]}'
gs, why = lp.parse(good)
check("parse: a well-formed reply gives the groups", gs and len(gs) == 3 and gs[0] == {"ages": ["New", "1yr"], "cap": "0%"}, why)
for raw, expect in (("not json", "not JSON"), ("[1,2]", "no list"), ('{"groups":"x"}', "no list"), ('{"groups":[]}', "not sure"), ('{"groups":[{"ages":[],"cap":"1%"}]}', "wrong shape"),
                    ('{"groups":[{"ages":["a"],"cap":5}]}', "wrong shape"), ('{"groups":[{"ages":["a",2],"cap":"1%"}]}', "wrong shape"), ('{"groups":[1]}', "wrong shape")):
    gs, why = lp.parse(raw)
    check(f"parse: {raw!r} is no proposal ({expect})", gs is None and expect in why, why)
prop, why = lp.to_proposal(gd, gs or lp.parse(good)[0], cands)
slots, w = gd.cd1_prove(T, prop)
check("to_proposal: the pieces become token spans left to right and the script's four checks accept them", prop and slots is not None and common.show(gd, slots) == next(x["gold"] for x in doc["gold"] if x["text"] == T), (prop, w))
two = "0-5yr: 80% | 6yr+: 80%"
t2, toks2 = gd.cd1_tokens(two)
c2 = lp.candidates(t2, toks2, gd)
pr2, _ = lp.to_proposal(gd, [{"ages": ["0-5yr"], "cap": "80%"}, {"ages": ["6yr+"], "cap": "80%"}], c2)
check("to_proposal: the same piece in two groups ('80%') is placed at its first and then at its second place", pr2 and pr2["groups"][0]["cap"] != pr2["groups"][1]["cap"] and pr2["groups"][0]["cap"][0] < pr2["groups"][1]["cap"][0], pr2)
check("to_proposal: groups out of the text's order cannot be placed (None, never a guess)", lp.to_proposal(gd, [{"ages": ["6yr+"], "cap": "80%"}, {"ages": ["0-5yr"], "cap": "80%"}], c2)[0] is None)
check("to_proposal: a piece that is not in the text cannot be placed", lp.to_proposal(gd, [{"ages": ["0-5yr"], "cap": "81%"}], c2)[0] is None)
check("to_proposal: two pieces of one group never share a place (the same age twice needs it twice in the text)", lp.to_proposal(gd, [{"ages": ["0-5yr", "0-5yr"], "cap": "80%"}], c2)[0] is None)
pr3, _ = lp.to_proposal(gd, [{"ages": ["6yr+", "0-5yr"], "cap": "80%"}], c2)
check("to_proposal: the ages of a group come out in the order of the text whatever the order of the reply", pr3 and pr3["groups"][0]["ages"] == sorted(pr3["groups"][0]["ages"]), pr3)
examples = lp.load_examples()
check("examples: the file is exactly what build_examples.py gives from the frozen benchmark", subprocess.run([sys.executable, "-I", os.path.join(ROOT, "tools", "wording_proposer", "build_examples.py"), "--check"], capture_output=True, text=True).returncode == 0)
ok_all = True
for ex in examples:
    tt, tk = gd.cd1_tokens(ex["text"])
    pr, _ = lp.to_proposal(gd, ex["groups"], lp.candidates(tt, tk, gd))
    sl, _ = gd.cd1_prove(ex["text"], pr) if pr else (None, "")
    ok_all &= sl is not None and lp.spans_to_groups(tt, tk, pr) == ex["groups"]
check("examples: every worked example is placed by to_proposal and accepted by the four checks - an example can never teach a reading the checks refuse", ok_all and len(examples) == 6)
leak = {x["text"] for x in doc["gold"] if not x["legacy_reads"]} | {n["text"] for n in doc["must_refuse"] if not n["ablate"]}
check("examples: none is a wording the proposer is scored on (never a new wording, never a sealed-test one, never a must-refuse text) - the one exception is the source of an ablation text, which tests the four checks, not the model", not ({e["text"] for e in examples} & leak))
check("examples: all are dev wordings that the grammar already reads", all(any(g_["id"] == e["id"] and g_["split"] == "dev" and g_["legacy_reads"] for g_ in doc["gold"]) for e in examples))
msgs = lp.messages(lp.SYSTEM, examples, "the text")
check("messages: the instruction first, each example as a question and the compact answer the grammar allows, the unseen text last - and no payout cell anywhere",
      msgs[0]["role"] == "system" and msgs[-1] == {"role": "user", "content": "the text"} and len(msgs) == 2 + 2 * len(examples)
      and all(msgs[2 + 2 * i]["content"] == lp.compact(e["groups"]) for i, e in enumerate(examples)) and "payout" not in " ".join(m["content"] for m in msgs[1:]).lower())


# ================================================================ 3. the proposer with a FAKE model: the pipeline, the refusals, the scorer
class FakeServer:
    """answers like a model: scripted replies by text (the replies are what a model could say, the grammar is not enforced here - the checks must hold anyway)"""

    def __init__(self, replies):
        self.replies, self.calls = replies, []

    def chat(self, messages, grammar=None, max_tokens=400, timeout=300):
        self.calls.append((messages, grammar))
        text = messages[-1]["content"]
        r = self.replies(text) if callable(self.replies) else self.replies.get(text, '{"groups":[]}')
        return dict(text=r, seconds=0.01, prompt_tokens=10, completion_tokens=5, finish="stop")


def baseline_reply(text):
    r = baseline_cd1.solve(gd, text)
    if r["status"] != "read":
        return '{"groups":[]}'
    t_, tk_ = gd.cd1_tokens(text)
    return lp.compact(lp.spans_to_groups(t_, tk_, r["proposal"]))


fs = FakeServer(baseline_reply)
sub = bake_off.subset(doc)
prop_fake = lp.LlmProposer(fs, gd, examples)
out = score_cd1.score(gd, sub, prop_fake, "dev")
base = score_cd1.score(gd, sub, baseline_cd1.proposer(gd), "dev")
check("a fake model that answers like the baseline reads exactly what the baseline reads (the ceiling) and has no false accept", out["T"]["correct"] == base["T"]["correct"] and out["false_accepts"] == 0 and out["T"]["wrong"] == 0, (out["T"], base["T"], out["bad"][:2]))
check("every question goes to the server WITH the grammar of that text's pieces and the worked examples; the unseen text is the last message", all(g_ and m[-1]["role"] == "user" and m[0]["role"] == "system" for m, g_ in fs.calls) and len(fs.calls) == len(prop_fake.records))
check("the records keep every reply, the seconds and why a text was not proposed", all("raw" in r and "why" in r for r in prop_fake.records if "seconds" in r) and any(r["why"] for r in prop_fake.records))
wrong_text = next(x["text"] for x in sub["gold"] if x["split"] == "dev" and x["in_scope"])
for label, reply in (("an invented piece", '{"groups":[{"ages":["New"],"cap":"99%"}]}'), ("not JSON", "I think the answer is 80%"), ("not sure", '{"groups":[]}'), ("a group without ages", '{"groups":[{"ages":[],"cap":"80%"}]}')):
    pr = lp.LlmProposer(FakeServer({wrong_text: reply}), gd, examples)(wrong_text)
    check(f"fake model, {label}: no proposal, the text stays flagged", pr is None)
swap = '{"groups":[{"ages":["0-5yr"],"cap":"60%"}]}'
t_one = "0-5yr: 60% | 6yr+: 85%"
sl, why = gd.cd1_prove(t_one, lp.LlmProposer(FakeServer({t_one: swap}), gd, examples)(t_one) or {"schema": gd.CD1_RULES_SCHEMA, "groups": []})
check("fake model that skips a phrase of the text (a group is missing): the four checks refuse it, nothing is read", sl is None, why)
liar = FakeServer(lambda text: '{"groups":[{"ages":["New"],"cap":"1%"}]}')
check("a model that always lies is refused everywhere: no false accept on the whole dev benchmark (note: a lie made of pieces the text lacks never even reaches the checks - the next check is the real one)",
      score_cd1.score(gd, sub, lp.LlmProposer(liar, gd, examples), "dev")["false_accepts"] == 0)


# A model that uses REAL pieces of the text the WRONG way.  The correct reply of a text is the baseline's reading written as pieces; each mutation keeps every piece in the text but arranges them wrongly.
def correct_groups(text):
    r = baseline_cd1.solve(gd, text)
    if r["status"] != "read":
        return None
    t_, tk_ = gd.cd1_tokens(text)
    return lp.spans_to_groups(t_, tk_, r["proposal"])


def copy_groups(groups):
    return [dict(x, ages=list(x["ages"])) for x in groups]


def mutations(groups):
    out = []
    if len(groups) >= 2:
        g_ = copy_groups(groups)
        g_[0]["cap"], g_[1]["cap"] = g_[1]["cap"], g_[0]["cap"]
        out.append(("swapped caps", g_))
        g_ = copy_groups(groups)
        g_[0]["ages"], g_[1]["ages"] = g_[1]["ages"], g_[0]["ages"]
        out.append(("swapped age lists", g_))
        out.append(("last group dropped", copy_groups(groups[:-1])))
        out.append(("groups reversed", copy_groups(list(reversed(groups)))))
        g_ = copy_groups(groups)
        g_[-1]["ages"] = g_[-1]["ages"] + [g_[0]["ages"][0]]
        out.append(("first age phrase repeated in the last group", g_))
    g_ = copy_groups(groups)
    g_[0]["ages"], g_[0]["cap"] = [g_[0]["cap"]], g_[0]["ages"][0]
    out.append(("a cap used as an age and an age as the cap", g_))
    return out


reached = refused_by_checks = same_reading = wrong_accepted = 0
for g_ in [x for x in doc["gold"] if x["split"] == "dev" and x["in_scope"]]:
    groups_ = correct_groups(g_["text"])
    if not groups_:
        continue
    for label, mut in mutations(groups_):
        prop = lp.LlmProposer(FakeServer(lambda _t, r_=lp.compact(mut): r_), gd, examples)(g_["text"])
        if prop is None:                                           # the pieces cannot even be placed left to right
            continue
        reached += 1
        sl_, _ = gd.cd1_prove(g_["text"], prop)
        if sl_ is None:
            refused_by_checks += 1
        elif common.show(gd, sl_) == g_["gold"]:
            same_reading += 1                                      # e.g. two caps with the same text swapped: the same reading, harmless
        else:
            wrong_accepted += 1
check("a model that uses real pieces of the text the WRONG way (swapped caps or age lists, a dropped or reversed group, a repeated phrase, cap and age exchanged) is never read as another reading: "
      "hundreds of such replies reach the four checks and the checks refuse them", wrong_accepted == 0 and reached >= 200 and refused_by_checks >= 200, (reached, refused_by_checks, same_reading, wrong_accepted))
big = " ".join(f"w{i}" for i in range(400))
fb = FakeServer({})
check("a text with too many pieces is not sent to the model", lp.LlmProposer(fb, gd, examples)(big) is None and not fb.calls)

# ================================================================ 4. the server: local only, offline, deterministic; the request it makes
srv0 = object.__new__(llm_server.Server)
srv0.exe, srv0.model, srv0.threads, srv0.ctx = "llama-server.exe", "m.gguf", 8, 4096
cmd = srv0.command(12345)
check("the server command: loopback only, offline, no web UI, one slot, temperature 0, a fixed seed, a small prompt cache",
      cmd[cmd.index("--host") + 1] == "127.0.0.1" and "--offline" in cmd and "--no-webui" in cmd and cmd[cmd.index("-np") + 1] == "1" and cmd[cmd.index("--temp") + 1] == "0"
      and cmd[cmd.index("--seed") + 1] == "1" and cmd[cmd.index("-cram") + 1] == "256" and "0.0.0.0" not in cmd and "--api-key" not in cmd, cmd)
for model_id in ("no-such-model", "qwen2.5-1.5b"):
    try:
        llm_server.paths(model_id, root=os.path.join(tmp, "empty_root"))
        raised = None
    except llm_server.ServerError as e:
        raised = str(e)
    check(f"llm_server.paths({model_id!r}) on an empty folder raises ServerError that says what to do", raised and ("unknown model" in raised or "fetch.py status" in raised), raised)


# paths() on a small root of its own (the fake lock above: a runtime zip with two files, a model file): what is accepted, and each way a file can be wrong
def mini_root(name):
    r_ = os.path.join(tmp, name)
    rt_dir = os.path.join(r_, "runtime", "rt-1")
    os.makedirs(rt_dir)
    open(os.path.join(rt_dir, "rt.zip"), "wb").write(zip_blob)
    assert fetch.unpack(os.path.join(rt_dir, "rt.zip"), os.path.join(rt_dir, "bin")) is None
    os.makedirs(os.path.join(r_, "models", "m-1"))
    open(os.path.join(r_, "models", "m-1", "m.gguf"), "wb").write(model_blob)
    return r_


def paths_error(r_):
    try:
        llm_server.paths("m-1", lock=lock_of(), root=r_)
        return None
    except llm_server.ServerError as e:
        return str(e)


mr = mini_root("paths_ok")
exe_, model_, entry_ = llm_server.paths("m-1", lock=lock_of(), root=mr)
check("llm_server.paths: the pinned runtime and the pinned model are accepted", exe_.endswith("llama-server.exe") and model_.endswith("m.gguf") and entry_["id"] == "m-1")
mr = mini_root("paths_model")
mf = os.path.join(mr, "models", "m-1", "m.gguf")
data_ = bytearray(open(mf, "rb").read())
data_[1000] ^= 1                                                           # one bit of the model flipped: the size is the same, only the SHA-256 can tell
open(mf, "wb").write(bytes(data_))
err = paths_error(mr)
check("llm_server.paths: a model file with one bit changed is refused (SHA-256), never run", err and "sha256" in err, err)
mr = mini_root("paths_exe")
open(os.path.join(mr, "runtime", "rt-1", "bin", "llama-server.exe"), "wb").write(b"XX fake")      # the zip is untouched and still hashes right
err = paths_error(mr)
check("llm_server.paths: a swapped llama-server.exe is refused even though the pinned zip beside it is intact", err and "not what the pinned zip holds" in err, err)
mr = mini_root("paths_extra")
open(os.path.join(mr, "runtime", "rt-1", "bin", "extra.dll"), "wb").write(b"x")
err = paths_error(mr)
check("llm_server.paths: an extra DLL beside the unpacked files is refused", err and "extra.dll" in err, err)
mr = mini_root("paths_zip")
zf_ = os.path.join(mr, "runtime", "rt-1", "rt.zip")
open(zf_, "ab").write(b"x")
err = paths_error(mr)
check("llm_server.paths: a runtime zip that is not the pinned one is refused", err and "not the pinned build" in err, err)

# an interrupt (Ctrl-C) while the model loads must not leave the server process running ('with' does not call __exit__ when __enter__ raises)
import time as time_mod  # noqa: E402
spawned = []
real_popen, real_sleep = subprocess.Popen, time_mod.sleep


def spy_popen(*a, **k):
    p_ = real_popen(*a, **k)
    spawned.append(p_)
    return p_


def interrupt(_seconds):
    raise KeyboardInterrupt


srv2 = object.__new__(llm_server.Server)
srv2.proc = srv2.port = srv2.job = srv2.log = None
srv2.log_path, srv2.start_timeout = os.path.join(tmp, "srv2.log"), 30
srv2.command = lambda port: [sys.executable, "-c", "import time; time.sleep(60)"]               # a stand-in for the model server that never becomes ready
subprocess.Popen, time_mod.sleep = spy_popen, interrupt
try:
    try:
        srv2.start()
        outcome = "returned"
    except KeyboardInterrupt:
        outcome = "interrupted"
finally:
    subprocess.Popen, time_mod.sleep = real_popen, real_sleep
still_running = bool(spawned) and spawned[0].poll() is None
if still_running:
    spawned[0].kill()
check("llm_server: an interrupt while the server loads stops the server process - nothing is left running", outcome == "interrupted" and spawned and not still_running and srv2.proc is None, (outcome, still_running))

if os.name == "nt":
    def pid_alive(pid):
        return str(pid) in subprocess.run(["tasklist", "/NH", "/FI", f"PID eq {pid}"], capture_output=True, text=True).stdout

    sleeper = [sys.executable, "-c", "import time; time.sleep(120)"]
    child = real_popen(sleeper, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    job = llm_server.kill_with_parent(child)
    llm_server.close_job(job)
    for _ in range(20):
        if child.poll() is not None:
            break
        real_sleep(0.25)
    ended = child.poll() is not None
    if not ended:
        child.kill()
    check("llm_server.close_job: closing the job object ends the process in it", job is not None and ended, (job, ended))
    parent_py = os.path.join(tmp, "job_parent.py")
    with open(parent_py, "w", encoding="utf-8") as fh:
        fh.write("import subprocess, sys, time\n"
                 f"sys.path.insert(0, {os.path.join(ROOT, 'tools', 'wording_proposer')!r})\n"
                 "import llm_server\n"
                 "child = subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(120)'], creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))\n"
                 "job = llm_server.kill_with_parent(child)\n"
                 "print(child.pid, 'job' if job else 'nojob', flush=True)\n"
                 "time.sleep(120)\n")
    parent = real_popen([sys.executable, "-I", parent_py], stdout=subprocess.PIPE, text=True)
    child_pid = 0
    try:
        first = parent.stdout.readline().split()
        child_pid, had_job = int(first[0]), first[1] == "job"
        was_alive = pid_alive(child_pid)
        subprocess.run(["taskkill", "/F", "/PID", str(parent.pid)], capture_output=True)                  # the parent is killed hard: no clean-up code of it can run
        for _ in range(40):
            if not pid_alive(child_pid):
                break
            real_sleep(0.25)
        gone = not pid_alive(child_pid)
    finally:
        parent.kill()
        if child_pid and pid_alive(child_pid):
            subprocess.run(["taskkill", "/F", "/PID", str(child_pid)], capture_output=True)
    check("llm_server.kill_with_parent: a child process ends when its parent is killed hard (an interrupted bake-off cannot leave a model server holding gigabytes of RAM)", had_job and was_alive and gone, (had_job, was_alive, gone))


class Fake(http.server.BaseHTTPRequestHandler):
    seen = []
    message = {"content": '{"groups":[]}'}                    # what the fake server answers with; a test may swap it

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        Fake.seen.append((self.path, body))
        reply = json.dumps({"choices": [{"message": Fake.message, "finish_reason": "stop"}], "usage": {"prompt_tokens": 7, "completion_tokens": 3}}).encode()
        self.send_response(200)
        self.send_header("Content-Length", str(len(reply)))
        self.end_headers()
        self.wfile.write(reply)

    def log_message(self, *a):
        pass


fsrv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Fake)
threading.Thread(target=fsrv.serve_forever, daemon=True).start()
srv1 = object.__new__(llm_server.Server)
srv1.port = fsrv.server_address[1]
reply = srv1.chat([{"role": "user", "content": "hello"}], grammar='root ::= "x"')
path, body = Fake.seen[0]
check("the request: the chat endpoint of the loopback server, temperature 0, the fixed seed, the grammar, the prompt cache, no streaming, and nothing else", path == "/v1/chat/completions"
      and body == {"messages": [{"role": "user", "content": "hello"}], "temperature": 0, "seed": 1, "max_tokens": 400, "cache_prompt": True, "stream": False, "grammar": 'root ::= "x"'}, body)
check("the reply is read: text, tokens and why it stopped", reply["text"] == '{"groups":[]}' and reply["prompt_tokens"] == 7 and reply["completion_tokens"] == 3 and reply["finish"] == "stop"
      and reply["field"] == "content", reply)
ANSWER = '{"groups":[{"ages":["New"],"cap":"1%"}]}'
for label, message, want_text, want_field in (
        ("a server that files the whole reply under reasoning_content (a template that opens <think> in the prompt, Granite 4.x) is still read, and says where it came from",
         {"content": "", "reasoning_content": ANSWER}, ANSWER, "reasoning_content"),
        ("a reply in content is never replaced by the reasoning (the answer wins over a thought)", {"content": ANSWER, "reasoning_content": "let me think"}, ANSWER, "content"),
        ("a blank content with a blank reasoning stays an empty reply (the parser then refuses it)", {"content": "  ", "reasoning_content": " "}, "  ", "content"),
        ("a message with no content field at all is an empty reply", {}, "", "content")):
    Fake.message = message
    got = srv1.chat([{"role": "user", "content": "hello"}])
    check("llm_server.chat: " + label, got["text"] == want_text and got["field"] == want_field, got)
Fake.message = {"content": '{"groups":[]}'}

# a proxy setting of the machine must never carry a wording away: with HTTP_PROXY pointing at a proxy that is not there, a DEFAULT urllib opener goes to the proxy (the control proves the test can
# see it), while the server's own request still reaches the loopback server directly
import urllib.error  # noqa: E402
import urllib.request  # noqa: E402
proxy_vars = ("HTTP_PROXY", "http_proxy", "HTTPS_PROXY", "https_proxy", "ALL_PROXY", "all_proxy", "NO_PROXY", "no_proxy")
saved_env = {k: os.environ.get(k) for k in proxy_vars}
srv1.port = fsrv.server_address[1]
try:
    for k in proxy_vars:
        os.environ.pop(k, None)
    os.environ["HTTP_PROXY"] = os.environ["http_proxy"] = "http://127.0.0.1:9"              # a dead proxy (port 9 = discard, nothing listens there)
    urllib.request._opener = None                                                          # urlopen() caches its opener: build it again so it reads the variable
    try:
        urllib.request.build_opener().open(urllib.request.Request(f"http://127.0.0.1:{srv1.port}/", data=b"{}"), timeout=5)
        control = "reached the server directly"
    except urllib.error.URLError:
        control = "went to the proxy"
    try:
        via_module = srv1.chat([{"role": "user", "content": "hello"}])
    except llm_server.ServerError as e:                                                    # the request went to the proxy instead of the loopback server
        via_module = {"text": "ServerError: " + str(e)}
finally:
    for k, v in saved_env.items():
        os.environ.pop(k, None)
        if v is not None:
            os.environ[k] = v
    urllib.request._opener = None
check("llm_server: a proxy setting of the machine is not used - a default urllib opener goes to the dead proxy (control), the server's request reaches the loopback server",
      control == "went to the proxy" and via_module["text"] == '{"groups":[]}' and not any(isinstance(h, urllib.request.ProxyHandler) and h.proxies for h in llm_server.LOCAL.handlers), (control, via_module))
srv1.port = 1                                                                                  # nothing listens there
try:
    srv1.chat([{"role": "user", "content": "x"}], timeout=3)
    err = None
except llm_server.ServerError as e:
    err = str(e)
check("a server that cannot be reached is a ServerError, not a hang or a traceback", err and "request failed" in err, err)

# ================================================================ 5. the bake-off: what is scored, the sealed test
check("bake_off: the grammar-reads-it-already wordings are not scored (the proposer is only asked about texts the grammar refuses); all must-refuse texts stay",
      all(not g_["legacy_reads"] for g_ in sub["gold"]) and len(sub["gold"]) == sum(1 for g_ in doc["gold"] if not g_["legacy_reads"]) and sub["must_refuse"] == doc["must_refuse"])
os.makedirs(bake_off.RESULTS, exist_ok=True)
fake_result, fake_marker = bake_off.result_path("zz-test-model", "test"), bake_off.marker_path("zz-test-model")


def refusal(*args):
    try:
        bake_off.run(*args)
        return ""
    except SystemExit as e:
        return str(e)
    except llm_server.ServerError as e:
        return "ServerError: " + str(e)


try:
    # each guard is checked against ITS OWN message: the first message says --sealed and does not say 'not looked at twice', the second the other way round (a test that accepted either would pass with a guard deleted)
    msg = refusal("zz-test-model", "test", False, 0, 8)
    check("bake_off: the test split without --sealed is refused with the --sealed message, and nothing is written", "only with --sealed" in msg and "not looked at twice" not in msg and not os.path.exists(fake_result)
          and not os.path.exists(fake_marker), msg)
    msg = refusal("zz-test-model", "test", True, 5, 8)
    check("bake_off: a --limit run of the sealed split is refused (it would spend the one look on a few texts) and writes nothing", "whole or not at all" in msg and not os.path.exists(fake_marker) and not os.path.exists(fake_result), msg)
    open(fake_result, "w").write("{}")
    msg = refusal("zz-test-model", "test", True, 0, 8)
    check("bake_off: a model that has its sealed result is not looked at twice (its own message)", "not looked at twice" in msg and "only with --sealed" not in msg, msg)
    msg = refusal("zz-test-model", "test", False, 0, 8)
    check("bake_off: ... and without --sealed the --sealed guard answers first, whatever the result file says", "only with --sealed" in msg and "not looked at twice" not in msg, msg)
    os.remove(fake_result)
    msg = refusal("zz-test-model", "test", True, 0, 8)
    check("bake_off: a model the lock does not know stops BEFORE the look is taken - no marker, no result", msg.startswith("ServerError") and "unknown model" in msg and not os.path.exists(fake_marker), msg)
    bake_off.take_the_look("zz-test-model")
    check("bake_off.take_the_look: writes the marker of the look before any test wording could reach a model", os.path.exists(fake_marker))
    try:
        bake_off.take_the_look("zz-test-model")
        again = ""
    except SystemExit as e:
        again = str(e)
    check("bake_off.take_the_look: a second look - e.g. after a run that stopped half way - is refused, says why and leaves the marker", "was started before" in again and os.path.exists(fake_marker), again)
    if os.path.exists(fake_marker):
        os.remove(fake_marker)

    class SpyServer:                                                                           # stands in for the model server: it records whether the marker exists at the moment the server would start
        marker_when_started = None

        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            SpyServer.marker_when_started = os.path.exists(fake_marker)
            raise RuntimeError("stop here: the real server would start now")

        def __exit__(self, *a):
            return False

    real_server_class = llm_server.Server
    llm_server.Server = SpyServer
    try:
        try:
            bake_off.run("zz-test-model", "test", True, 0, 8)
        except RuntimeError:
            pass
    finally:
        llm_server.Server = real_server_class
    check("bake_off.run: the marker of the sealed look exists BEFORE the server starts (so before any test wording can reach a model) and stays after a run that failed",
          SpyServer.marker_when_started is True and os.path.exists(fake_marker), SpyServer.marker_when_started)
    if os.path.exists(fake_marker):
        os.remove(fake_marker)
    SpyServer.marker_when_started = None
    llm_server.Server = SpyServer
    try:
        try:
            bake_off.run("zz-test-model", "dev", False, 0, 8)
        except RuntimeError:
            pass
    finally:
        llm_server.Server = real_server_class
    check("bake_off.run: a DEV run takes no sealed look - no marker exists when its server would start and none is left", SpyServer.marker_when_started is False and not os.path.exists(fake_marker), SpyServer.marker_when_started)
finally:
    for p_ in (fake_result, fake_marker):
        if os.path.exists(p_):
            os.remove(p_)
check("bake_off: a --limit smoke run has a result file of its own that can never replace (or be read as) the full result",
      bake_off.result_path("m", "dev", 5).endswith("m_dev_limit5.json") and bake_off.result_path("m", "dev", 5) != bake_off.result_path("m", "dev") and bake_off.result_path("m", "dev").endswith("m_dev.json"))
limit_file = os.path.join(bake_off.RESULTS, "zz-limit_dev_limit3.json")
open(limit_file, "w").write("{}")
try:
    rc, text = quiet(bake_off.table)
finally:
    os.remove(limit_file)
real_has_test = any(f_.endswith("_test.json") for f_ in os.listdir(bake_off.RESULTS))
check("bake_off table: a --limit file is ignored (no crash, not listed); the rules' dev row is always there; the sealed row only when some model has its sealed result",
      rc == 0 and "zz-limit" not in text and "baseline (rules), dev" in text and (("baseline (rules), test" in text) == real_has_test), text)
real_results = bake_off.RESULTS
bake_off.RESULTS = os.path.join(tmp, "no_results")
os.makedirs(bake_off.RESULTS)
try:
    rc, text = quiet(bake_off.table)
finally:
    bake_off.RESULTS = real_results
check("bake_off table: before any model has taken its sealed look the rules are NOT scored on the sealed split again - only the dev row and a note", rc == 0 and "baseline (rules), dev" in text
      and "baseline (rules), test" not in text and "not shown until" in text, text)
# the stored evidence: every result was made with THIS benchmark, THIS prompt and the pinned model; the referee counts cover the same wordings as the headline column
ex_now = bake_off.prompt_hash(examples, lp.SYSTEM)
lock_models = {i: e for i, (k, e) in fetch.entries(fetch.load_lock()).items() if k == "model"}
files_ = sorted(f_ for f_ in os.listdir(bake_off.RESULTS) if re.fullmatch(r".+_(dev|test)\.json", f_))
stored = [json.load(open(os.path.join(bake_off.RESULTS, f_), encoding="utf-8")) for f_ in files_]
check("the stored bake-off results: every one was made with the current benchmark and the current prompt (a changed prompt or example makes the results stale), the pinned model file and a full run",
      stored and all(r_["benchmark_sha256"] == doc["content_sha256"] and r_["prompt_sha256"] == ex_now and r_["model_sha256"] == lock_models[r_["model"]]["sha256"] and not r_.get("limit") for r_ in stored),
      [(r_["model"], r_["split"]) for r_ in stored if r_["prompt_sha256"] != ex_now])
check("the stored bake-off results: no false accept anywhere, no wrong reading, and the referee column counts the same wordings as the headline column (in-scope new wordings only)",
      all(r_["summary"]["false_accepts"] == 0 and r_["summary"]["T"]["wrong"] == 0 and sum(bake_off.referee_counts(gd, doc, r_).values()) == r_["summary"]["T"]["n"] for r_ in stored),
      [(r_["model"], r_["split"], sum(bake_off.referee_counts(gd, doc, r_).values()), r_["summary"]["T"]["n"]) for r_ in stored])
check("the bake-off script and the proposer name no network host except the loopback (a model is never reached over the internet)",
      not re.findall(r"https?://(?!127\.0\.0\.1|\{LOOPBACK\})", open(os.path.join(ROOT, "tools", "wording_proposer", "llm_server.py"), encoding="utf-8").read())
      and not re.findall(r"https?://", open(os.path.join(ROOT, "tools", "wording_proposer", "llm_proposer.py"), encoding="utf-8").read()))
check("no conversion script knows the model tools: the Go Digit script does not import or name them", not any(w in open(os.path.join(ROOT, "godigit_agency_to_config.py"), encoding="utf-8").read() for w in ("llm_server", "llm_proposer", "llama-server", "llama.cpp")))

srv.shutdown()
fsrv.shutdown()
shutil.rmtree(tmp, ignore_errors=True)
passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
