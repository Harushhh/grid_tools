"""The make / model master over the portal's API (the user, 30 Nov 2026): a normal run reads it with the address and key in .env, stops with a clear message when it cannot, and never
uses the older exported workbook instead; the workbooks are read only when asked for on purpose (as every other suite does).  Everything here runs against a small server of its own on this
computer: no network, no real key.
Run:  .venv\\Scripts\\python.exe tests\\master_api_tests.py"""
import contextlib
import io
import json
import os
import shutil
import socket
import sys
import tempfile
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import helpers  # noqa: E402

for name in ("GRID_MASTER_SOURCE", "GRID_MASTER_DIR", "GRID_MASTER_API_KEY"):      # this suite tests the normal run: none of the switches the other suites use
    os.environ.pop(name, None)

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {str(detail)[:300]}"))


SCRIPTS = sorted(f for f in os.listdir(helpers.ROOT) if f.endswith("_to_config.py"))
KEY = "testpref.0123456789abcdefghij"                          # made up; only ever sent to the server below
ROWS = [{"make_model_name": " HERO GROUP ", "make_model_cluster": "HERO SPLENDOR, HERO PASSION,,"},
        {"make_model_name": "TVS GROUP", "make_model_cluster": ""}]
FROM_API = {"HERO GROUP": ["HERO SPLENDOR", "HERO PASSION"], "TVS GROUP": []}

answer = {"mode": "ok"}
seen, seen_elsewhere = [], []                                  # (path, Authorization header) of every request


class Elsewhere(BaseHTTPRequestHandler):
    def do_GET(self):
        seen_elsewhere.append((self.path, self.headers.get("Authorization")))
        self.send_response(200)
        self.end_headers()

    def log_message(self, *args):
        pass


class Portal(BaseHTTPRequestHandler):
    def do_GET(self):
        seen.append((self.path, self.headers.get("Authorization")))
        mode = answer["mode"]
        if mode == "slow":
            time.sleep(3)
        status, location = 200, ""
        body = json.dumps({"total": len(ROWS), "results": ROWS}).encode()
        if mode in ("401", "403", "404", "500"):
            status, body = int(mode), b'{"detail": "no"}'
        elif mode == "redirect":
            status, location, body = 301, ELSEWHERE, b""
        elif mode == "page":
            body = b"<html>sign in</html>"
        elif mode == "shape":
            body = b'{"detail": "something else"}'
        elif mode == "numbers":
            body = json.dumps({"total": 1, "results": [{"make_model_name": 5, "make_model_cluster": "A"}]}).encode()
        elif mode == "short":
            body = json.dumps({"total": 3, "results": ROWS}).encode()
        elif mode == "empty":
            body = b'{"total": 0, "results": []}'
        try:
            self.send_response(status)
            if location:
                self.send_header("Location", location)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        except OSError:                                        # the converter gave up (the time-out check)
            pass

    def log_message(self, *args):
        pass


def serve(handler):
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    server.daemon_threads = True
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server, f"http://127.0.0.1:{server.server_address[1]}"


tmp = tempfile.mkdtemp(prefix="master_api_")
FOLDER = os.path.join(tmp, "master")
os.makedirs(FOLDER)


def book(path, header, rows):
    wb = openpyxl.Workbook()
    wb.active.append(header)
    for row in rows:
        wb.active.append(row)
    wb.save(path)
    return path


book(os.path.join(FOLDER, "rto_master.xlsx"), ["ID", "RTO NAME", "RTO CLUSTER"], [[1, "MH_PUNE", "MH12,MH14"]])
book(os.path.join(FOLDER, "make_model_master.xlsx"), ["ID", "MAKE MODEL NAME", "MAKE MODEL CLUSTER"], [[1, "OLD WORKBOOK GROUP", "OLD CAR"]])

portal, base = serve(Portal)
other, ELSEWHERE = serve(Elsewhere)
URL = base + "/api/v1/make-model-clusters/"


def ready(module, url=URL, key=KEY, text=None, encoding="utf-8"):
    """Point `module` at the scratch master folder and a scratch .env."""
    module.MASTER_DIR, module.API_ENV = FOLDER, os.path.join(tmp, ".env")
    with open(module.API_ENV, "w", encoding=encoding) as fh:
        fh.write(f"GRID_MASTER_API_URL={url}\nGRID_MASTER_API_KEY={key}\n" if text is None else text)


def load(module):
    return module.load_masters(module.Asker(interactive=False))


def stops(module, *words):
    """(True, message) when load_masters stops with a message that holds every one of `words`, says the old workbook is not used, and never shows the key."""
    try:
        got = load(module)
    except module.GridError as e:
        text = str(e)
        return all(w in text for w in words) and "not used instead" in text and KEY not in text, text
    return False, f"it did not stop: it loaded {sorted(got.makes)[:3]}"


M = helpers.load_script("shriram_broker_grid_to_config.py")

# ---- a normal run
ready(M)
got = load(M)
check("the make / model groups come from the API, their lists split and trimmed", got.makes == FROM_API, got.makes)
check("the RTO groups still come from the RTO workbook", got.rto == {"MH_PUNE": ["MH12", "MH14"]}, got.rto)
check("the request goes to the exact address with 'Api-Key <key>' from .env", seen[-1] == ("/api/v1/make-model-clusters/", "Api-Key " + KEY), seen[-1])
same = book(os.path.join(tmp, "same.xlsx"), ["ID", "MAKE MODEL NAME", "MAKE MODEL CLUSTER"], [[i, r["make_model_name"], r["make_model_cluster"]] for i, r in enumerate(ROWS, 1)])
check("the API answer reads exactly as the same rows in a master workbook", M._read_master(same) == got.makes, M._read_master(same))
before = len(seen)
load(M)
check("every run asks the API again (nothing is kept from before)", len(seen) == before + 1)

# ---- the API cannot be used: stop, say why, never the old workbook
for mode, words, what in (("403", ("HTTP 403", "key was refused", "Make/Model API key"), "a refused key"),
                          ("401", ("HTTP 401", "key was refused"), "an unknown key"),
                          ("404", ("HTTP 404", "nothing at that address"), "a wrong address"),
                          ("500", ("HTTP 500", "try again"), "an error of the portal"),
                          ("redirect", ("HTTP 301", "redirects"), "a redirect"),
                          ("page", ("not the make / model list",), "a web page instead of the list"),
                          ("shape", ("not the make / model list",), "another shape of answer"),
                          ("numbers", ("not the make / model list",), "a name that is not text"),
                          ("short", ("says there are 3 groups but sent 2",), "an incomplete list"),
                          ("empty", ("no groups at all",), "an empty list")):
    answer["mode"] = mode
    ok, text = stops(M, *words)
    check(f"{what}: the run stops and says why", ok, text)
check("a redirect is not followed: the key never reaches the other address", not seen_elsewhere, seen_elsewhere)

answer["mode"], M.API_TIMEOUT = "slow", 1
ok, text = stops(M)
check("no answer in time: the run stops", ok and ("no complete answer" in text or "cannot be reached" in text), text)
answer["mode"], M.API_TIMEOUT = "ok", 60

with socket.socket() as probe:
    probe.bind(("127.0.0.1", 0))
    closed = probe.getsockname()[1]
ready(M, url=f"http://127.0.0.1:{closed}/api/")
ok, text = stops(M, "cannot be reached")
check("nothing listens at the address: the run stops and says it cannot be reached", ok, text)

# ---- the settings file
ready(M)
os.remove(M.API_ENV)
ok, text = stops(M, "no settings file", ".env.example", "GRID_MASTER_API_URL", "GRID_MASTER_API_KEY")
check("no .env: the run stops and says what to create", ok, text)
ready(M, key="")
ok, text = stops(M, "GRID_MASTER_API_KEY is not filled in")
check("an empty key is named", ok, text)
ready(M, text="# nothing yet\n")
ok, text = stops(M, "GRID_MASTER_API_URL and GRID_MASTER_API_KEY are not filled in")
check("both settings missing are named", ok, text)
before = len(seen)
for bad_key, what in (("Api-Key " + KEY, "with 'Api-Key' in front"), (KEY + " x", "with a space"), (KEY + "é", "with a character a key cannot hold")):
    ready(M, key=bad_key)
    ok, text = stops(M, "the key alone")
    check(f"a key {what} is refused without being shown", ok, text)
for bad_url, what in (("http://portal.invalid/api/", "plain http to another computer"), ("file:///c:/master.json", "a file"), ("portal.invalid/api/", "no https:// in front"),
                      ("http://[broken/api/", "a broken address")):
    ready(M, url=bad_url)
    ok, text = stops(M, "https://")
    check(f"an address with {what} is refused before the key is sent", ok, text)
check("none of the refused settings sent a request", len(seen) == before, seen[before:])
for encoding in ("utf-16", "utf-8-sig"):
    ready(M, text=f"# the portal\n  GRID_MASTER_API_URL = \"{URL}\"\nGRID_MASTER_API_KEY='{KEY}'\n", encoding=encoding)
    got = load(M)
    check(f"a .env saved as {encoding}, with comments, spaces and quotes, is read", got.makes == FROM_API and seen[-1][1] == "Api-Key " + KEY, seen[-1])
ready(M)
os.environ["GRID_MASTER_API_KEY"] = "environment.key"
with contextlib.redirect_stdout(io.StringIO()) as said:
    load(M)
del os.environ["GRID_MASTER_API_KEY"]
check("a key in the computer's environment is ignored, and the run says so", seen[-1][1] == "Api-Key " + KEY and "ignored" in said.getvalue(), said.getvalue())

# ---- the RTO workbook is still needed
ready(M)
M.MASTER_DIR = tempfile.mkdtemp(dir=tmp)
try:
    load(M)
    text = "it did not stop"
except M.GridError as e:
    text = str(e)
check("without the RTO workbook the run stops and asks for that one only", "RTO master" in text and "make / model master" not in text, text)

# ---- the workbooks, only on purpose
ready(M)
before = len(seen)
os.environ["GRID_MASTER_SOURCE"] = "excel"
got = load(M)
del os.environ["GRID_MASTER_SOURCE"]
check("GRID_MASTER_SOURCE=excel reads both workbooks", set(got.makes) == {"OLD WORKBOOK GROUP"} and set(got.rto) == {"MH_PUNE"}, got.makes)
M.MASTER_DIR = os.path.join(tmp, "nowhere")
os.environ["GRID_MASTER_DIR"] = FOLDER
got = load(M)
del os.environ["GRID_MASTER_DIR"]
check("GRID_MASTER_DIR reads the workbooks of that folder", set(got.makes) == {"OLD WORKBOOK GROUP"}, got.makes)
got = M.load_masters(M.Asker(interactive=False), folder=FOLDER)
check("a folder given by the caller reads its workbooks", set(got.makes) == {"OLD WORKBOOK GROUP"}, got.makes)
check("none of the three asks the API", len(seen) == before, seen[before:])

# ---- every converter
check("there are 11 converters", len(SCRIPTS) == 11, SCRIPTS)
for script in SCRIPTS:
    S = helpers.load_script(script)
    ready(S)
    answer["mode"] = "ok"
    got = load(S)
    answer["mode"] = "403"
    ok, text = stops(S, "HTTP 403")
    check(f"[{script}] takes the make / model groups from the API, and stops when it is refused", got.makes == FROM_API and ok, text)

portal.shutdown()
other.shutdown()
shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
