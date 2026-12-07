"""One monthly run lives in one folder, runs\\<yyyy-mm>\\<script>\\ by default - never inside output\\.

    run.json          what was run (inputs, dates, options) and where it stands
    attempt-<n>\\      one conversion: the channel files it was given, its questions and report, its upload and review workbook
    items.json        what waits for a decision, built from the latest conversion (and from a testers' review)
    overrides.json    choices for this month only (never a rule)
    decisions.jsonl   every choice made on this run, one line each (the audit trail)
    final\\            the finished upload, its review workbook and the audit log
"""
import json
import os
import re
import tempfile

from . import config

SCHEMA = "run_month.v1"
ITEMS_SCHEMA = "approval_items.v1"
ATTEMPT = re.compile(r"^attempt-(\d+)$")
EMPTY_OVERRIDES = {"aliases": {"rto": {}, "makes": {}}, "notes": [], "answers": [], "renames": []}


def write_json(path, data):
    """atomically, so a reader (the web page) never sees half a file"""
    config.refuse_output(path, "a run file")
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".w-", suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
            fh.write("\n")
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def read_json(path, default=None):
    if not os.path.isfile(path):
        return default
    with open(path, encoding="utf-8-sig") as fh:
        return json.load(fh)


class Run:
    def __init__(self, path):
        self.path = os.path.abspath(path)
        config.refuse_output(self.path, "the run folder")

    # ------------------------------------------------------------ state
    def file(self, *parts):
        return os.path.join(self.path, *parts)

    def exists(self):
        return os.path.isfile(self.file("run.json"))

    def state(self):
        data = read_json(self.file("run.json"))
        if not isinstance(data, dict) or data.get("schema") != SCHEMA:
            raise config.ApprovalError(f"{self.path} is not a run folder (no run.json of this tool)")
        return data

    def save(self, state):
        state["schema"], state["updated"] = SCHEMA, config.now()
        write_json(self.file("run.json"), state)
        return state

    def update(self, **fields):
        state = self.state()
        state.update(fields)
        return self.save(state)

    def ref(self, root=None):
        """how an item names its run: the path under the runs folder, else the full path"""
        root = root or config.runs_root()
        if config.inside(self.path, root):
            return os.path.relpath(self.path, root).replace(os.sep, "/")
        return self.path.replace(os.sep, "/")

    # ------------------------------------------------------------ conversions
    def attempts(self):
        found = []
        for name in os.listdir(self.path) if os.path.isdir(self.path) else []:
            m = ATTEMPT.match(name)
            if m and os.path.isdir(self.file(name)):
                found.append(int(m.group(1)))
        return sorted(found)

    def new_attempt(self):
        n = (self.attempts() or [0])[-1] + 1
        folder = self.file(f"attempt-{n}")
        os.makedirs(os.path.join(folder, "out"))
        return n, folder

    # ------------------------------------------------------------ items and choices
    def items(self):
        data = read_json(self.file("items.json"), {"schema": ITEMS_SCHEMA, "items": []})
        return data.get("items", [])

    def write_items(self, items):
        write_json(self.file("items.json"), {"schema": ITEMS_SCHEMA, "items": items})

    def overrides(self):
        data = read_json(self.file("overrides.json"), None) or {}
        out = json.loads(json.dumps(EMPTY_OVERRIDES))
        for key, value in out.items():
            if key == "aliases":
                for kind in value:
                    value[kind].update((data.get("aliases") or {}).get(kind) or {})
            else:
                value.extend(data.get(key) or [])
        return out

    def save_overrides(self, overrides):
        write_json(self.file("overrides.json"), overrides)

    def decisions(self):
        path = self.file("decisions.jsonl")
        if not os.path.isfile(path):
            return []
        with open(path, encoding="utf-8") as fh:
            return [json.loads(line) for line in fh if line.strip()]

    def log_decision(self, record):
        os.makedirs(self.path, exist_ok=True)
        with open(self.file("decisions.jsonl"), "a", encoding="utf-8", newline="\n") as fh:
            fh.write(json.dumps(record, ensure_ascii=False) + "\n")


def list_runs(root=None):
    """every run under the runs folder, the newest first"""
    root = root or config.runs_root()
    found = []
    for folder, dirs, files in os.walk(root):
        if "run.json" in files:
            run = Run(folder)
            try:
                state = run.state()
            except (config.ApprovalError, ValueError):
                continue
            found.append((state.get("updated", ""), run.path, run))
            dirs[:] = []
        elif os.path.relpath(folder, root).count(os.sep) >= 2:
            dirs[:] = []
    return [run for _, _, run in sorted(found, key=lambda t: (t[0], t[1]), reverse=True)]


def by_ref(ref, root=None):
    """the run an item names; a name that leaves the runs folder is refused"""
    root = root or config.runs_root()
    if not ref:
        raise config.ApprovalError("no run was named")
    path = ref if os.path.isabs(ref) else os.path.join(root, *ref.split("/"))
    if not os.path.isabs(ref) and not config.inside(path, root):
        raise config.ApprovalError(f"{ref!r} is outside the runs folder")
    run = Run(path)
    run.state()
    return run
