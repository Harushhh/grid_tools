"""Starts and stops the LOCAL llama.cpp server for the model work: one model, on 127.0.0.1 only, offline, no web UI, deterministic (temperature 0, a fixed seed, one slot).

    with Server("qwen2.5-1.5b") as s:
        reply = s.chat(messages, grammar=...)        # -> dict(text, seconds, prompt_tokens, completion_tokens)

Nothing here is used by a conversion run: only the offline proposer tools start a server, and only for the time they need it.  The files are the ones runtime.lock.json pins.  At EVERY start: the
llama.cpp zip (size and SHA-256), every file unpacked from it (compared with the zip byte for byte, and nothing extra beside them) and the model file (size and SHA-256) - a program or a model that is not
the pinned one is never run.  The only network this module touches is the loopback address of its own server, reached WITHOUT any proxy (a proxy setting of the machine must never carry a wording away).
The server cannot outlive the tool: it is stopped on an interrupt and at exit, and on Windows it sits in a job object that ends it even when this process is killed."""
import atexit
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fetch  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
SEED = 1
LOOPBACK = "127.0.0.1"


class ServerError(RuntimeError):
    pass


def free_port():
    with socket.socket() as s:
        s.bind((LOOPBACK, 0))
        return s.getsockname()[1]


# every request of this module goes to the loopback address through this opener, which has NO proxy handler: urllib's default opener would send a request through the proxy set in the environment or in
# the Windows settings (the wording being read included) - guardrail 1 says nothing leaves the machine
LOCAL = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def kill_with_parent(proc):
    """Windows: put the child in a job object that ENDS it when this process ends for ANY reason (a hard kill, a closed terminal, a stopped task) - an orphaned model server would hold gigabytes of RAM.
    -> the job handle (it must stay alive as long as the child may live; close_job ends the child) or None (not Windows, or the system refused: then only the normal clean-up works)"""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class IO_COUNTERS(ctypes.Structure):
            _fields_ = [(n, ctypes.c_ulonglong) for n in ("ReadOperationCount", "WriteOperationCount", "OtherOperationCount", "ReadTransferCount", "WriteTransferCount", "OtherTransferCount")]

        class BASIC(ctypes.Structure):
            _fields_ = [("PerProcessUserTimeLimit", ctypes.c_int64), ("PerJobUserTimeLimit", ctypes.c_int64), ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                        ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD), ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD),
                        ("SchedulingClass", wintypes.DWORD)]

        class EXTENDED(ctypes.Structure):
            _fields_ = [("BasicLimitInformation", BASIC), ("IoInfo", IO_COUNTERS), ("ProcessMemoryLimit", ctypes.c_size_t), ("JobMemoryLimit", ctypes.c_size_t),
                        ("PeakProcessMemoryUsed", ctypes.c_size_t), ("PeakJobMemoryUsed", ctypes.c_size_t)]

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateJobObjectW.restype, k32.CreateJobObjectW.argtypes = wintypes.HANDLE, [wintypes.LPVOID, wintypes.LPCWSTR]
        k32.SetInformationJobObject.restype, k32.SetInformationJobObject.argtypes = wintypes.BOOL, [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD]
        k32.AssignProcessToJobObject.restype, k32.AssignProcessToJobObject.argtypes = wintypes.BOOL, [wintypes.HANDLE, wintypes.HANDLE]
        k32.CloseHandle.restype, k32.CloseHandle.argtypes = wintypes.BOOL, [wintypes.HANDLE]
        job = k32.CreateJobObjectW(None, None)
        if not job:
            return None
        info = EXTENDED()
        info.BasicLimitInformation.LimitFlags = 0x2000                 # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not k32.SetInformationJobObject(job, 9, ctypes.byref(info), ctypes.sizeof(info)) or not k32.AssignProcessToJobObject(job, int(proc._handle)):
            k32.CloseHandle(job)
            return None
        return job
    except Exception:
        return None


def close_job(job):
    """close a job handle from kill_with_parent: every process still in the job ends with it"""
    if job and os.name == "nt":
        import ctypes
        from ctypes import wintypes
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CloseHandle.restype, k32.CloseHandle.argtypes = wintypes.BOOL, [wintypes.HANDLE]
        k32.CloseHandle(job)


def paths(model_id, lock=None, root=HERE):
    """-> (the server's exe, the model file, the model's lock entry); a file that is missing or is not the pinned one is a ServerError"""
    lock = lock or fetch.load_lock()
    known = fetch.entries(lock)
    rt_id = lock["runtime"]["id"]
    if model_id not in known or known[model_id][0] != "model":
        raise ServerError(f"unknown model {model_id!r}; the lock names: {[i for i, (k, _) in known.items() if k == 'model']}")
    rt = lock["runtime"]
    unpacked = os.path.join(fetch.folder("runtime", rt, root), rt["unpack_to"])
    exe = os.path.join(unpacked, "llama-server.exe")
    zip_path = os.path.join(fetch.folder("runtime", rt, root), rt["file"])
    ok, why = fetch.check_file(zip_path, rt)
    if not ok or not os.path.isfile(exe):
        raise ServerError(f"the llama.cpp server {rt_id} is not there / not the pinned build ({why or 'llama-server.exe missing'}): python tools/wording_proposer/fetch.py status")
    ok, why = fetch.verify_unpacked(zip_path, unpacked)               # the zip's hash says nothing about what sits unpacked beside it: every file is compared with the zip's
    if not ok:
        raise ServerError(f"the unpacked llama.cpp folder is not what the pinned zip holds ({why}); it is not run - move {unpacked} away and run: python tools/wording_proposer/fetch.py get {rt_id}")
    entry = known[model_id][1]
    model = os.path.join(fetch.folder("model", entry, root), entry["file"])
    ok, why = fetch.check_file(model, entry)
    if not ok:
        raise ServerError(f"model {model_id}: {why} (python tools/wording_proposer/fetch.py status)")
    return exe, model, entry


class Server:
    def __init__(self, model_id, threads=8, ctx=4096, lock=None, root=HERE, log_dir=None, start_timeout=600):
        self.model_id, self.threads, self.ctx, self.start_timeout = model_id, threads, ctx, start_timeout
        self.exe, self.model, self.entry = paths(model_id, lock, root)
        self.log_path = os.path.join(log_dir or tempfile.gettempdir(), f"llama-server-{model_id}.log")
        self.proc = None
        self.port = None
        self.build = None
        self.job = None                      # the Windows job object that ends the server with this process (kill_with_parent)
        self.log = None

    # the command line: local, offline, deterministic, small
    def command(self, port):
        return [self.exe, "-m", self.model, "--host", LOOPBACK, "--port", str(port), "-c", str(self.ctx), "-t", str(self.threads), "-np", "1",
                "--no-webui", "--offline", "--temp", "0", "--seed", str(SEED), "-cram", "256", "--no-slots"]

    def start(self):
        self.port = free_port()
        env = dict(os.environ, HF_HUB_OFFLINE="1")
        for k in [k for k in env if k.upper() in ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY")]:
            env.pop(k)                                                          # the server has nothing to fetch; a proxy setting must not tempt it
        self.log = open(self.log_path, "w", encoding="utf-8", errors="replace")
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        self.proc = subprocess.Popen(self.command(self.port), stdout=self.log, stderr=subprocess.STDOUT, cwd=tempfile.gettempdir(), env=env, creationflags=flags)
        self.job = kill_with_parent(self.proc)
        atexit.register(self.stop)
        try:                                                                    # an interrupt (Ctrl-C) while the model loads must not leave the server running: `with` does not call __exit__ when __enter__ raises
            deadline = time.time() + self.start_timeout
            while time.time() < deadline:
                if self.proc.poll() is not None:
                    raise ServerError(f"the server stopped at start (exit {self.proc.returncode}); log {self.log_path}:\n{self.tail()}")
                try:
                    with LOCAL.open(f"http://{LOOPBACK}:{self.port}/health", timeout=3) as r:
                        if r.status == 200:
                            return self
                except (urllib.error.URLError, OSError):
                    pass
                time.sleep(1.0)
            raise ServerError(f"the server was not ready within {self.start_timeout} s; log {self.log_path}:\n{self.tail()}")
        except BaseException:
            self.stop()
            raise

    def tail(self, n=12):
        try:
            with open(self.log_path, encoding="utf-8", errors="replace") as fh:
                return "".join(fh.readlines()[-n:])
        except OSError:
            return ""

    def stop(self):
        """end the server (idempotent: also called at exit and after an interrupt)"""
        if self.proc and self.proc.poll() is None:
            self.proc.terminate()
            try:
                self.proc.wait(30)
            except subprocess.TimeoutExpired:
                self.proc.kill()
                self.proc.wait(10)
        self.proc = None
        if self.job:
            close_job(self.job)
            self.job = None
        if self.log:
            self.log.close()
            self.log = None
        atexit.unregister(self.stop)

    def __enter__(self):
        return self.start()

    def __exit__(self, *exc):
        self.stop()

    def embeddings(self, texts, timeout=300):
        """one vector per text, in the texts' order; only a server started with --embeddings answers this (embedder.py)"""
        req = urllib.request.Request(f"http://{LOOPBACK}:{self.port}/v1/embeddings", data=json.dumps({"input": texts}).encode("utf-8"), headers={"Content-Type": "application/json"})
        try:
            with LOCAL.open(req, timeout=timeout) as r:
                data = json.load(r)["data"]
            return [d["embedding"] for d in sorted(data, key=lambda d: d["index"])]
        except (urllib.error.URLError, OSError, ValueError, KeyError, TypeError) as e:
            raise ServerError(f"the request failed: {e}")

    def chat(self, messages, grammar=None, max_tokens=400, timeout=300):
        """one chat completion at temperature 0 -> dict(text, field, seconds, prompt_tokens, completion_tokens, finish); `field` = where the server put the reply ('content', or 'reasoning_content')"""
        body = {"messages": messages, "temperature": 0, "seed": SEED, "max_tokens": max_tokens, "cache_prompt": True, "stream": False}
        if grammar:
            body["grammar"] = grammar
        req = urllib.request.Request(f"http://{LOOPBACK}:{self.port}/v1/chat/completions", data=json.dumps(body).encode("utf-8"), headers={"Content-Type": "application/json"})
        t0 = time.time()
        try:
            with LOCAL.open(req, timeout=timeout) as r:
                d = json.load(r)
        except (urllib.error.URLError, OSError, ValueError) as e:
            raise ServerError(f"the request failed: {e}")
        ch = (d.get("choices") or [{}])[0]
        u = d.get("usage") or {}
        msg = ch.get("message") or {}
        text, field = msg.get("content") or "", "content"
        if not text.strip() and (msg.get("reasoning_content") or "").strip():
            # a chat template that opens a <think> block inside the prompt (Granite 4.x) makes the server file the WHOLE reply under reasoning_content and leave content empty: the grammar still forced
            # the reply, so it is read from there - and the record says so.  (The first Granite bake-off read 0 of 44 only because this was missing.)
            text, field = msg["reasoning_content"], "reasoning_content"
        return dict(text=text, field=field, seconds=round(time.time() - t0, 3), prompt_tokens=u.get("prompt_tokens"), completion_tokens=u.get("completion_tokens"), finish=ch.get("finish_reason"))
