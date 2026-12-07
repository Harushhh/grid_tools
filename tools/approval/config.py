"""Where things live for the monthly run and the approval queue, and which converters there are.  Nothing here writes.

A test or a dry run moves every store into a folder of its own with these variables: GRID_RUNS_DIR (the run folders), GRID_REGISTRY_FILE (the rule registry),
GRID_FEEDBACK_STORE (the testers' correction store) and GRID_WEB_DB (the web app's database, only ever read)."""
import datetime
import json
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
OUTPUT = os.path.join(ROOT, "output")
PROFILES = os.path.join(ROOT, "tools", "insurer_review", "profiles")
APP_SCRIPTS = os.path.join(ROOT, "webapp", "src", "registry.js")


class ApprovalError(Exception):
    """why something cannot be done, in plain words; nothing was changed"""


def _from_env(name, default, env=None):
    value = str((os.environ if env is None else env).get(name, "")).strip()
    return os.path.abspath(value) if value else default


def runs_root(env=None):
    return _from_env("GRID_RUNS_DIR", os.path.join(ROOT, "runs"), env)


def registry_file(env=None):
    return _from_env("GRID_REGISTRY_FILE", os.path.join(ROOT, "registry", "rules_registry.json"), env)


def feedback_store(env=None):
    return _from_env("GRID_FEEDBACK_STORE", os.path.join(ROOT, "tools", "feedback", "store"), env)


def web_db(env=None):
    return _from_env("GRID_WEB_DB", os.path.join(ROOT, "webapp", "data", "app.db"), env)


def inside(path, folder):
    path, folder = os.path.normcase(os.path.realpath(path)), os.path.normcase(os.path.realpath(folder))
    return path == folder or path.startswith(folder + os.sep)


def refuse_output(path, what):
    if inside(path, OUTPUT):
        raise ApprovalError(f"{what} is inside output\\: that folder holds your uploads")


def today():
    return datetime.date.today().isoformat()


def now():
    return datetime.datetime.now().replace(microsecond=0).isoformat()


def month_of(from_date):
    """'2026-11' from '01/11/2026' (the date format every converter takes)"""
    m = re.match(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$", str(from_date or ""))
    if not m:
        raise ApprovalError(f"the from-date {from_date!r} is not a date written DD/MM/YYYY")
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        datetime.date(year, month, day)
    except ValueError:
        raise ApprovalError(f"the from-date {from_date!r} is not a calendar date")
    return f"{year:04d}-{month:02d}"


def _upload_prefixes():
    """{script id: the prefix of its upload's file name}, from the web app's list of converters"""
    try:
        with open(APP_SCRIPTS, encoding="utf-8") as fh:
            text = fh.read()
    except OSError:
        return {}
    return {m.group(1): m.group(2) for m in re.finditer(r"id:\s*'([a-z\d_]+)',.*?outPrefix:\s*'([A-Z\d_]+)'", text, re.S)}


_CONVERTERS = None


def converters():
    """{script id: facts} of every converter: its insurer, file, inputs and date options (the review profiles) and the name of its upload (the web app's list)"""
    global _CONVERTERS
    if _CONVERTERS is None:
        prefixes, out = _upload_prefixes(), {}
        for name in sorted(os.listdir(PROFILES)):
            if not name.endswith(".json"):
                continue
            with open(os.path.join(PROFILES, name), encoding="utf-8") as fh:
                profile = json.load(fh)
            insurer = name[:-5]
            for s in profile.get("scripts", []):
                sid = s.get("web_app_id") or os.path.splitext(s["file"])[0]
                out[sid] = {"id": sid, "insurer": insurer, "file": s["file"], "inputs": s.get("inputs", []), "ref_option": s.get("ref_option"),
                            "cases": list(s.get("regression_cases") or []), "output_folder": s.get("default_output_folder") or f"output\\{insurer}",
                            "prefix": prefixes.get(sid) or sid.upper()}
        _CONVERTERS = out
    return _CONVERTERS


def converter(insurer, script=None):
    """the one converter meant: --script, or the insurer's only one; never a guess"""
    mine = {k: v for k, v in converters().items() if v["insurer"] == insurer}
    if not mine:
        raise ApprovalError(f"no converter for the insurer {insurer!r}: one of {', '.join(sorted({v['insurer'] for v in converters().values()}))}")
    if script:
        if script not in mine:
            raise ApprovalError(f"{insurer} has no converter {script!r}: one of {', '.join(sorted(mine))}")
        return mine[script]
    if len(mine) > 1:
        raise ApprovalError(f"{insurer} has more than one converter: say which with --script ({', '.join(sorted(mine))})")
    return next(iter(mine.values()))


def upload_name(conv, from_date):
    """the converter's own naming of its upload: <PREFIX>_UPLOAD_<yyyy-mm>.csv"""
    return f"{conv['prefix']}_UPLOAD_{month_of(from_date)}.csv"
