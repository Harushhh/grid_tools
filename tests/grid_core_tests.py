"""grid_core\\: the shared engine, the registry hook and the flag-cluster export (Phase 2 of PLAN_90_AUTOMATION.md, section 11).
The engine is the old shared block moved verbatim and executed inside each converter's own namespace; these checks hold the properties that make that safe (one namespace, a
state of its own per converter module, real file names in tracebacks), the eleven converters that install it, the guards that read converter text (check_regressions.py, the retired sync_shared.py,
local_only_check.py), the registry hook (neutral off / missing / empty / unapproved; the web app's file always wins) and the flag-cluster export (settled B* apart from unresolved).
Registries are built in a temporary folder; nothing under output\\ is written (the suite checks that too).
Run:  .venv\\Scripts\\python.exe tests\\grid_core_tests.py"""
import ast
import contextlib
import datetime
import difflib
import hashlib
import importlib.util
import inspect
import io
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

import numpy
import pandas

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ["GRID_REGISTRY"] = "off"                  # the converters imported below see no registry unless a check builds one
import grid_core
import registry as R
from grid_core import flags, rules

results = []
tmp = tempfile.mkdtemp(prefix="grid_core_tests_")
CONVERTERS = {"godigit_agency_to_config.py": ("godigit", "godigit"), "icici_grid_to_config.py": ("icici", "icici"), "indusind_grid_to_config.py": ("indusind", "indusind"),
              "liberty_grid_to_config.py": ("liberty", "liberty"), "magma_grid_to_config.py": ("magma", "magma"), "rsa_gcv4w_comp_to_config.py": ("rsa", "rsa_gcv4w"),
              "rsa_pvtcar_to_config.py": ("rsa", "rsa_pvtcar"), "sbi_grid_to_config.py": ("sbi", "sbi"), "shriram_2w_to_config.py": ("shriram", "shriram_2w"),
              "shriram_broker_grid_to_config.py": ("shriram", "shriram_broker"), "united_commission_to_config.py": ("united", "united")}   # converter -> (its registry insurer, its web app script id)


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


def refused(call, exc=Exception):
    try:
        call()
    except exc as e:
        return str(e)
    return None


def tree_state(folder):
    out = []
    for d, _, files in os.walk(folder):
        for f in files:
            p = os.path.join(d, f)
            st = os.stat(p)
            out.append((os.path.relpath(p, folder), st.st_size, st.st_mtime_ns))
    return sorted(out)


@contextlib.contextmanager
def env(**kw):
    old = {k: os.environ.get(k) for k in kw}
    try:
        for k, v in kw.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        yield
    finally:
        for k, v in old.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v


def probe_host(name="probe_host"):
    """the namespace of a minimal converter: what grid_core.install() demands, nothing else"""
    return {"__name__": name, "__file__": os.path.join(ROOT, name + ".py"), "__doc__": "HOST DOC", "EXCEL_EXTS": (".xlsx",), "IN_COLAB": False, "KEY_COLUMNS": ["a", "b"],
            "OUTPUT_FOLDER": "probe", "colab_files": lambda: None, "difflib": difflib, "dt": datetime, "math": math, "np": numpy, "os": os, "pd": pandas, "re": re, "sys": sys,
            "time": time, "traceback": traceback}


def load_module(script, alias=None):
    spec = importlib.util.spec_from_file_location(alias or script[:-3], os.path.join(ROOT, script))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def load_tool(path, alias):
    spec = importlib.util.spec_from_file_location(alias, os.path.join(ROOT, path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


OUTPUT_BEFORE = tree_state(os.path.join(ROOT, "output"))

# ------------------------------------------------------------------ the engine file
text = grid_core.engine_text()
block = grid_core.engine_block()
first = ast.parse(text).body[0]
names = grid_core.engine_names()
check("engine.py holds the block: a comment header, then the QUESTIONS heading and more than a thousand lines", block and block.startswith("# %% ") and block.count("\n") > 1000)
check("engine.py has no docstring: the first string of an executed file would replace the converter's own __doc__",
      not (isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant) and isinstance(first.value.value, str)))
want = ("Asker", "ManualReview", "GridError", "Masters", "find_tables", "pick_table", "write_csv", "check_names", "reset_run_lists", "apply_aliases", "resolved_keys", "resolve_duplicates")
check("engine.py defines the names the converters use (the question layer, ManualReview, the masters, the table finder, the CSV writer ...)", all(n in names for n in want), [n for n in want if n not in names])
check("engine.py is compiled with its real file name: a traceback shows grid_core/engine.py", grid_core._code().co_filename == grid_core.ENGINE_PATH)

# ------------------------------------------------------------------ install: one namespace, a state of its own
a, b = probe_host("probe_a"), probe_host("probe_b")
grid_core.install(a)
grid_core.install(b)
defs = sorted(n.name for n in ast.parse(text).body if isinstance(n, ast.FunctionDef))           # every top-level def of the engine file, found from its own text
funcs = [a[n] for n in defs if n in a]
check(f"install: all {len(defs)} functions the engine defines are in the converter's namespace and have it as their globals (so a patched or overridden name reaches them)",
      len(defs) > 50 and len(funcs) == len(defs) and all(inspect.isfunction(f) and f.__globals__ is a for f in funcs), [n for n in defs if n not in a or a[n].__globals__ is not a])
check("install: every function carries the real engine file name (the debugger and the traceback show real lines)", all(f.__code__.co_filename == grid_core.ENGINE_PATH for f in funcs))
check("install: inspect finds the source lines of an engine function in engine.py", inspect.getsource(a["service_on"]).startswith("def service_on"))
check("install: the converter's own __doc__ is not replaced", a["__doc__"] == "HOST DOC")
check("install: classes defined by the engine belong to the converter's module name", a["Asker"].__module__ == "probe_a")
a["RUN_WARNINGS"].append("only in a")
check("each converter namespace has its own run state (RUN_WARNINGS, GRID_NOTES ...): nothing leaks between two", b["RUN_WARNINGS"] == [] and a["RUN_WARNINGS"] is not b["RUN_WARNINGS"]
      and a["GRID_NOTES"] is not b["GRID_NOTES"])
a["reset_run_lists"]()
check("reset_run_lists rebinds the state of ITS namespace only", a["RUN_WARNINGS"] == [] and a["RUN_WARNINGS"] is not b["RUN_WARNINGS"])
missing = probe_host()
del missing["KEY_COLUMNS"]
msg = refused(lambda: grid_core.install(missing), RuntimeError)
check("install refuses a converter that lacks what the engine needs, names it, and executes nothing", msg and "KEY_COLUMNS" in msg and "Asker" not in missing, msg)
far = probe_host()
far["__file__"] = os.path.join(tempfile.gettempdir(), "elsewhere_to_config.py")
msg = refused(lambda: grid_core.install(far), RuntimeError)
check("install refuses a converter and a grid_core from different folders (a mixed checkout must never run silently)", msg and "different folders" in msg and "Asker" not in far, msg)

# a script override and the 'global' statement of a script function act on the namespace the engine reads
aliases_file = os.path.join(tmp, "aliases.json")
with open(aliases_file, "w", encoding="utf-8") as fh:
    json.dump({"rto": {"Old Name": "New Group"}}, fh)
frame = lambda: pandas.DataFrame({"new_rto_list": ["Old Name", "Other"]})
a["RTO_NAMES"], b["RTO_NAMES"] = "master", "cluster"
with env(GRID_ALIASES_FILE=aliases_file):
    fa, fb = frame(), frame()
    na, nb = a["apply_aliases"](fa), b["apply_aliases"](fb)
check("a script override of RTO_NAMES (the converter's own line) is what the engine reads: master mode maps the name, cluster mode does not", na == 1 and fa["new_rto_list"].tolist() == ["New Group", "Other"] and nb == 0, (na, nb))
exec("def script_function():\n    global LAST_LOWEST\n    LAST_LOWEST = ['kept the lowest']\n", a)
a["script_function"]()
check("'global LAST_LOWEST' in a script function rebinds the name the engine's writers read", a["resolve_duplicates"].__globals__["LAST_LOWEST"] == ["kept the lowest"])

# ------------------------------------------------------------------ the eleven converters that install grid_core
on_disk = sorted(f for f in os.listdir(ROOT) if f.endswith("_to_config.py"))
check(f"this suite lists every converter in the folder ({len(on_disk)}): a new converter gets its row in CONVERTERS, with its registry insurer and its web app script id", on_disk == sorted(CONVERTERS),
      sorted(set(on_disk) ^ set(CONVERTERS)))
web_registry = open(os.path.join(ROOT, "webapp", "src", "registry.js"), encoding="utf-8").read()
STANZA = re.compile(r"^# %% -+ SHARED CORE \(grid_core\)\n.*?^grid_core\.install\(globals\(\), insurer=\"[^\"]*\", script=\"[^\"]*\"\)\n\n\n", re.S | re.M)
mods, stanzas = {}, {}
for script, (insurer, script_id) in CONVERTERS.items():
    src = open(os.path.join(ROOT, script), encoding="utf-8").read()
    check(f"{script}: carries no private copy of the block", not re.search(r"^# %% -+ QUESTIONS$", src, re.M))
    check(f"{script}: installs grid_core exactly once, with its insurer and its script", src.count("grid_core.install(globals()") == 1 and f'insurer="{insurer}", script="{script_id}"' in src)
    check(f"{script}: its insurer is a registry insurer (the file-name prefix) and its script id is the web app's id for this very file",
          script.startswith(insurer) and insurer in R.INSURERS and re.search(r"\bid:\s*'" + re.escape(script_id) + r"',(?:(?!\bid:)[\s\S])*?\bfile:\s*'" + re.escape(script) + "'", web_registry))
    m = STANZA.search(src)
    stanzas[script] = m and m.group(0).replace(f'insurer="{insurer}", script="{script_id}"', 'insurer="<INSURER>", script="<SCRIPT>"')
    check(f"{script}: puts its own folder first on sys.path before the import ('python -I' leaves it off)", 0 <= src.find("sys.path.insert(0, _core_dir)") < src.find("import grid_core"))
    reading = re.search(r"^# %% -+ READING THE ", src, re.M)
    check(f"{script}: the READING heading still follows the install", reading and 0 <= src.find("grid_core.install(globals()") < reading.start())
    cp = subprocess.run([sys.executable, "-I", os.path.join(ROOT, script), "--help"], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=tempfile.gettempdir(), timeout=300,
                        env=dict(os.environ, GRID_REGISTRY="off"))
    check(f"{script}: 'python -I' starts it from another folder (the path bootstrap works)", cp.returncode == 0 and "usage:" in cp.stdout, (cp.stdout + cp.stderr)[-300:])
    mod = mods[script] = load_module(script, "converter_" + script[:-3])
    check(f"{script}: every name of the engine is in the module", set(grid_core.engine_names()) <= set(dir(mod)))
    check(f"{script}: its functions run in the module's own namespace", mod.say.__globals__ is vars(mod) and mod.ManualReview.report.__globals__ is vars(mod))
    if not os.environ.get("GRID_MASTER_DIR"):
        check(f"{script}: MASTER_DIR is still the master folder beside the script", os.path.normcase(mod.MASTER_DIR) == os.path.normcase(os.path.join(ROOT, "master")), mod.MASTER_DIR)
first_stanza = next(iter(stanzas.values()))
check(f"the {len(CONVERTERS)} install stanzas are the same text apart from their two names (the heading a cell marker like the others, the folder bootstrap, the install call)",
      all(stanzas.values()) and len(set(stanzas.values())) == 1 and first_stanza.startswith("# %% ---"), sorted(s for s, v in stanzas.items() if v != first_stanza))
# A converter pasted into a notebook cell has no __file__ (the engine guards every use of it and install() reads ns.get("__file__")): the stanza must not need one. `python -I -c` is such a
# cell: no __file__, and -I leaves the working folder off sys.path, so grid_core is found only through the stanza's own fallback (the working folder).
cell = ("import difflib, math, os, re, sys, time, traceback\nimport datetime as dt\nimport numpy as np\nimport pandas as pd\n"
        "EXCEL_EXTS = ('.xlsx',)\nIN_COLAB = False\nKEY_COLUMNS = ['a']\nOUTPUT_FOLDER = 'probe'\ncolab_files = lambda: None\n"
        + first_stanza.replace('insurer="<INSURER>", script="<SCRIPT>"', 'insurer="united", script="united"')
        + "print('CELL', '__file__' in globals(), callable(globals().get('say')), 'grid_core' in sys.modules)\n")
cp = subprocess.run([sys.executable, "-I", "-c", cell], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=ROOT, timeout=300, env=dict(os.environ, GRID_REGISTRY="off"))
check("the stanza needs no __file__: a converter run without one (a script pasted into a notebook cell) finds grid_core in the working folder and installs it",
      cp.returncode == 0 and "CELL False True True" in cp.stdout, (cp.stdout + cp.stderr)[-300:])
check("Go Digit's own MAKE_DEFINITIONS override replaced the engine's empty default", "TAXI_ALL_EX_HINDUSTAN" in mods["godigit_agency_to_config.py"].MAKE_DEFINITIONS)
check("ICICI and Shriram keep the engine's empty MAKE_DEFINITIONS", mods["icici_grid_to_config.py"].MAKE_DEFINITIONS == {} and mods["shriram_broker_grid_to_config.py"].MAKE_DEFINITIONS == {})
check("Shriram's own RTO_NAMES line (default 'master') is what its module holds", mods["shriram_broker_grid_to_config.py"].RTO_NAMES == os.environ.get("GRID_RTO_NAMES", "master"))
state = [m.RUN_WARNINGS for m in mods.values()]
check(f"the {len(CONVERTERS)} converter modules, loaded in one process, keep separate run state", len({id(s) for s in state}) == len(CONVERTERS))

# ------------------------------------------------------------------ the guards that read converter text
cr = load_tool("check_regressions.py", "check_regressions_probe")
check("check_regressions: every converter installs grid_core and carries no block", all(cr.installs_core(s) and cr.shared_block(s) is None for s in CONVERTERS))
bad, lines = cr.check_structure(sorted(CONVERTERS))
check("check_regressions.check_structure passes on the real folder: one 'ok' line per converter, no failure", bad == 0 and len(lines) == len(CONVERTERS) and all(ln.startswith("ok    ") for ln in lines), lines)
check(f"no converter has a 'from __future__' import: install() compiles the engine with dont_inherit, so a converter's future flags would not reach the engine ({len(CONVERTERS)} converters)",
      not [s for s in CONVERTERS if re.search(r"^from __future__ import", open(os.path.join(ROOT, s), encoding="utf-8").read(), re.M)])

mini = os.path.join(tmp, "mini")
os.makedirs(os.path.join(mini, "grid_core"))
heading = "# %% ---------------------------------------------------------------- QUESTIONS\n"
reading = "# %% ---------------------------------------------------------------- READING THE X\n"
install = "grid_core.install(globals(), insurer='x', script='x')\n"
fakes = {"ok_to_config.py": "top = 1\n" + install + reading + "rest = 3\n",                                                     # installs, carries nothing: what every converter must be
         "copy_to_config.py": "top = 1\n" + heading + "OLD = 1\n\n\n" + reading + "rest = 2\n",                                    # carries a private copy and does not install
         "both_to_config.py": "top = 1\n" + install + heading + "OLD = 1\n\n\n" + reading + "rest = 2\n",                          # installs AND still carries a copy
         "neither_to_config.py": "top = 1\n"}                                                                                  # does neither
engine_file = os.path.join(mini, "grid_core", "engine.py")
with open(engine_file, "w", encoding="utf-8", newline="\n") as fh:
    fh.write("# header\n" + heading + "NEW = 1\n\n\n")
for name, body in fakes.items():
    with open(os.path.join(mini, name), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(body)
real_here, real_core = cr.HERE, cr.CORE
cr.HERE, cr.CORE = mini, engine_file
try:
    bad, lines = cr.check_structure(sorted(fakes))
    os.remove(engine_file)
    bad_no_engine, lines_no_engine = cr.check_structure(["ok_to_config.py"])
finally:
    cr.HERE, cr.CORE = real_here, real_core
line_of = {ln.split()[1]: ln for ln in lines}
check("check_structure: a converter that installs grid_core and carries no block passes", line_of["ok_to_config.py"].startswith("ok    "), lines)
check("... one that carries a private copy and does not install grid_core fails, and the line says how to replace the copy", line_of["copy_to_config.py"].startswith("FAIL  ") and "grid_core.install" in line_of["copy_to_config.py"], lines)
check("... one that installs grid_core AND still carries a copy fails (the copy would be dead text that drifts)", line_of["both_to_config.py"].startswith("FAIL  ") and "private copy" in line_of["both_to_config.py"], lines)
check("... one that does neither fails", line_of["neither_to_config.py"].startswith("FAIL  "), lines)
check("... the failures are counted (three of the four)", bad == 3, bad)
check("... a converter that installs grid_core fails when grid_core/engine.py is missing", bad_no_engine == 1 and "engine.py is missing" in lines_no_engine[0], lines_no_engine)

stub = os.path.join(mini, "sync_shared.py")
shutil.copy(os.path.join(ROOT, "sync_shared.py"), stub)
before = tree_state(mini)
cp = subprocess.run([sys.executable, stub, "grid_core/engine.py"], capture_output=True, text=True, encoding="utf-8", cwd=mini)
check("sync_shared.py is a retired stub: it says so, exits 0 and changes no file (an old habit gets an answer, never a rewrite)", cp.returncode == 0 and "RETIRED" in cp.stdout and tree_state(mini) == before, cp.stdout + cp.stderr)

lo = load_tool("tools/preflight/local_only_check.py", "local_only_probe")
check("local_only_check searches grid_core\\ too", "grid_core/**/*.py" in lo.RUNTIME)
fake = os.path.join(tmp, "fake_root")
os.makedirs(os.path.join(fake, "grid_core"))
with open(os.path.join(fake, "grid_core", "engine.py"), "w", encoding="utf-8") as fh:
    fh.write("import openai\n")
check("... and flags a hosted SDK planted in grid_core\\", lo.check_code(fake)[0], lo.check_code(fake))
problems, notes, searched = lo.check_code(ROOT)
check("the local-only rule holds for the project including grid_core\\", not problems, problems)

# ------------------------------------------------------------------ the registry hook
APPROVED = {"by": "user", "on": "2026-12-05"}
SOURCE = {"store": "manual", "ref": "grid_core_tests", "legacy_kind": ""}


def build_registry(path):
    reg = R.Registry()
    reg.set_blocker_categories({c: {"label": c, "next": "n", "resolver": "the programmer" if c == "code_fix" else "the person"}
                                for c in ("code_fix", "confirm", "missing_group", "needs_rule", "no_column", "not_in_document", "unsorted")})

    def add(insurer, section, data, status="approved", script=None):
        reg.add(insurer, section, data, approved=APPROVED if status == "approved" else None, source=SOURCE, status=status, script=script)
    add("godigit", "aliases", {"action": "map", "name_kind": "rto", "from": "ZZ Old Name", "to": "ZZ New Group"}, script="godigit")
    add("godigit", "aliases", {"action": "map", "name_kind": "makes", "from": "Foo Make", "to": "Foo Group"})
    add("*", "aliases", {"action": "map", "name_kind": "rto", "from": "ZZ Old Name", "to": "ZZ Global Group"})
    add("godigit", "aliases", {"action": "map", "name_kind": "rto", "from": "Draft Name", "to": "Draft Group"}, status="unreviewed")
    add("godigit", "aliases", {"action": "keep", "name_kind": "rto", "from": "Keep Me"})
    add("godigit", "aliases", {"action": "map", "name_kind": "rto", "from": "Scoped Name", "to": "Scoped Group", "column": "new_rto_list"})
    add("icici", "aliases", {"action": "map", "name_kind": "rto", "from": "ICICI Only", "to": "ICICI Group"})
    add("godigit", "aliases", {"action": "map", "name_kind": "rto", "from": "Other Script", "to": "Other Group"}, script="other_script")
    add("godigit", "standing_notes", {"action": "ignore", "text": "Some resolved note with 5% extra"})
    add("godigit", "standing_notes", {"action": "explain", "text": "Another explained note"})
    add("godigit", "standing_notes", {"action": "keep_flagged", "text": "Keep this very note flagged"})
    add("godigit", "standing_notes", {"action": "standing_reason", "text": "A standing note awaiting its reason", "reason": "r"}, status="unreviewed")
    add("godigit", "standing_notes", {"action": "ruling", "pattern": "family of confirmations", "ruling": "decided: keep the note", "resolver": "skip: decided", "date": "2026-12-05"})
    add("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "no upload column can hold", "category": "no_column", "order": 1})
    add("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "please confirm", "category": "confirm", "order": 2})
    add("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "reader for a new wording", "category": "code_fix", "order": 3})
    add("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "never applied draft", "category": "no_column", "order": 4}, status="unreviewed")
    reg.save(path)
    return reg


reg_path = os.path.join(tmp, "registry.json")
build_registry(reg_path)
ON = {"GRID_REGISTRY_FILE": reg_path}
r = rules.Rules.load("godigit", "godigit", ON)
check("rules: the alias channel holds the approved plain mappings of this insurer, this script and the global namespace, nothing else",
      r.aliases() == {"rto": {"ZZ Old Name": "ZZ New Group"}, "makes": {"Foo Make": "Foo Group"}}, r.aliases())
check("rules: a mapping the file cannot express (a column scope) is counted, not applied wider than approved", r.left_out == 1, r.left_out)
check("rules: the most specific entry wins (this script beats the global mapping of the same name)", r.aliases()["rto"]["ZZ Old Name"] == "ZZ New Group")
check("rules: the resolved notes are the approved 'ignore' and 'explain' texts; keep-flagged, an unreviewed reason and a ruling are not",
      sorted(r.resolved_notes()) == sorted(["Some resolved note with 5% extra", "Another explained note"]), r.resolved_notes())
check("rules: an unreviewed entry is never read (not an alias, not a blocker)", "Draft Name" not in r.aliases()["rto"] and all(rx.pattern != "never applied draft" for _, _, _, rx, _ in r.blocker_rules()))
other = rules.Rules.load("icici", "icici", ON)
check("rules: another insurer sees the global entries and its own, not godigit's", other.aliases() == {"rto": {"ZZ Old Name": "ZZ Global Group", "ICICI Only": "ICICI Group"}, "makes": {}}, other.aliases())
check("rules: lookup returns the most specific approved entry by key and None for an unreviewed one", r.lookup("aliases", "map|rto|zz old name")["data"]["to"] == "ZZ New Group" and r.lookup("aliases", "map|rto|draft name") is None)

empty_path = os.path.join(tmp, "empty.json")
R.Registry().save(empty_path)
neutral = {"GRID_REGISTRY=off": {"GRID_REGISTRY": "off", **ON}, "no registry file": {"GRID_REGISTRY_FILE": os.path.join(tmp, "absent.json")}, "an empty registry": {"GRID_REGISTRY_FILE": empty_path}}
for label, e in neutral.items():
    ns = probe_host("probe_neutral")
    grid_core.install(ns)
    before = ns["_env_json"]
    rl = rules.attach(ns, "godigit", "godigit", e)
    check(f"rules: {label} - nothing to apply, and the converter's _env_json is left exactly as it was (not wrapped)",
          not rl.feeds() and not rl.problem and ns["_env_json"] is before and not hasattr(ns["_env_json"], "__wrapped__"))

with env(GRID_REGISTRY=None, GRID_REGISTRY_FILE=reg_path):
    ns = probe_host("probe_on")
    grid_core.install(ns, insurer="godigit", script="godigit")
    wrapped = ns["_env_json"]
    unset = [wrapped("GRID_ALIASES_FILE", {}), wrapped("GRID_STANDING_NOTES_FILE", []), wrapped("GRID_ANSWERS_FILE", {"default": 1})]
    check("rules: an unset channel of a command-line run gets the registry's content, as the web app would have passed it", unset[0]["rto"] == {"ZZ Old Name": "ZZ New Group"} and "Another explained note" in unset[1], unset)
    check("rules: every other channel passes through untouched", unset[2] == {"default": 1})
    with env(GRID_ALIASES_FILE=aliases_file):
        check("rules: a channel the caller set (the web app's file) always wins over the registry", wrapped("GRID_ALIASES_FILE", {}) == {"rto": {"Old Name": "New Group"}})
    ns["RTO_NAMES"] = "master"
    frame2 = pandas.DataFrame({"new_rto_list": ["ZZ Old Name", "Fine"]})
    changed = ns["apply_aliases"](frame2)
    check("end to end: the engine's apply_aliases swaps the name from the registry's alias", changed == 1 and frame2["new_rto_list"].tolist() == ["ZZ New Group", "Fine"], frame2["new_rto_list"].tolist())
    keys = ns["resolved_keys"]()
    check("end to end: resolved_keys holds the registry's resolved note with its numbers folded (7% matches the 5% wording)", ns["fold_key"]("Some resolved note with 7% extra") in keys, keys)

    ns2 = load_module("godigit_agency_to_config.py", "godigit_with_registry")
    check("a converter attaches the hook at import when a registry applies to it", hasattr(ns2._env_json, "__wrapped__") and ns2._env_json("GRID_ALIASES_FILE", {})["rto"] == {"ZZ Old Name": "ZZ New Group"})
    icici_mod = load_module("icici_grid_to_config.py", "icici_with_registry")
    check("... and ICICI sees the global entries and its own, not Go Digit's", icici_mod._env_json("GRID_ALIASES_FILE", {})["rto"] == {"ZZ Old Name": "ZZ Global Group", "ICICI Only": "ICICI Group"})

bad_path = os.path.join(tmp, "broken.json")
with open(bad_path, "w", encoding="utf-8") as fh:
    fh.write("{ this is not json")
with env(GRID_REGISTRY=None, GRID_REGISTRY_FILE=bad_path):
    ns = probe_host("probe_broken")
    grid_core.install(ns, insurer="godigit", script="godigit")
    got = ns["_env_json"]("GRID_ALIASES_FILE", {"fallback": True})
    check("a registry file that cannot be read never stops a run: the default is used and the run's warnings say so", got == {"fallback": True} and any("registry was not applied" in w for w in ns["RUN_WARNINGS"]), ns["RUN_WARNINGS"])

# ------------------------------------------------------------------ the flag-cluster export
check("flags.fold folds every number, spaces and case", flags.fold("PO will be 5.5%  less on 12 RTOs") == "po will be #% less on # rtos", flags.fold("PO will be 5.5%  less on 12 RTOs"))
check("flags.pattern_of collapses a list, a quoted wording and an id, never a word", flags.pattern_of("negative (a, b, c) of 'x y' in id_#_z") == "negative (...) of '...' in <id>", flags.pattern_of("negative (a, b, c) of 'x y' in id_#_z"))
items = [dict(insurer="icici", note="Garbage van under 3 ton: commission 10%", case="m1", rows={1, 2, 3}),
         dict(insurer="icici", note="Garbage van under 5 ton: commission 12%", case="m1", rows={3, 4}),
         dict(insurer="icici", note="Garbage van under 5 ton: commission 12%", case="m2", rows={1}),
         dict(insurer="godigit", note="Garbage van under 3 ton: commission 10%", case="m1", rows={9})]
cl = flags.cluster(items)
big = next(c for c in cl if c["insurer"] == "icici")
check("flags.cluster: wordings that differ only in numbers are ONE decision point per insurer", len(cl) == 2 and big["n_raw"] == 2 and {c["insurer"] for c in cl} == {"icici", "godigit"})
check("flags.cluster: row ids are united inside a case and summed over cases (exact)", big["rows_total"] == 4 + 1 and big["rows_exact"] is True and big["cases"] == ["m1", "m2"], big)
check("flags.cluster: a bare count is an upper bound and says so", flags.cluster([dict(insurer="icici", note="x note", case="c", rows=7)])[0]["rows_exact"] is False)
sorter = flags.Sorter(rules.Rules.load(None, None, ON))
notes = [dict(insurer="godigit", note="The cell holds text that no upload column can hold at all", case="c", rows={1, 2}),
         dict(insurer="godigit", note="Please confirm the make list with the insurer", case="c", rows={3}),
         dict(insurer="godigit", note="Needs a reader for a new wording of the discount", case="c", rows={4}),
         dict(insurer="godigit", note="Something nobody has seen before", case="c", rows={5, 6, 7}),
         dict(insurer="godigit", note="A family of confirmations: please confirm each one", case="c", rows={8}),
         dict(insurer="godigit", note="This never applied draft stays unsorted", case="c", rows={9})]
doc = flags.export(notes, sorter)
by = {c["example"]: c for c in doc["settled"] + doc["unresolved"]}
check("export: an approved no_column pattern settles a B* decision-only note", by[notes[0]["note"]]["settled"] and by[notes[0]["note"]]["decision_only"] and by[notes[0]["note"]]["bucket"] == "B")
check("export: a bucket B note that needs the person (confirm) stays unresolved", not by[notes[1]["note"]]["settled"] and by[notes[1]["note"]]["bucket"] == "B")
check("export: a code-fix note is bucket C and unresolved", not by[notes[2]["note"]]["settled"] and by[notes[2]["note"]]["bucket"] == "C")
check("export: a note nothing matches is unsorted and unresolved (an agent's judgement never settles)", not by[notes[3]["note"]]["settled"] and by[notes[3]["note"]]["category"] == "unsorted")
check("export: an approved ruling that covers a bucket B family settles it", by[notes[4]["note"]]["settled"] and by[notes[4]["note"]]["settled_by"], by[notes[4]["note"]])
check("export: an unreviewed blocker pattern classifies nothing", by[notes[5]["note"]]["category"] == "unsorted" and not by[notes[5]["note"]]["settled"])
t = doc["totals"]
check("export: settled + unresolved = all clusters, and the row totals add up", t["settled"] + t["unresolved"] == t["clusters"] == len(notes) and t["rows_settled"] + t["rows_unresolved"] == sum(c["rows_total"] for c in doc["settled"] + doc["unresolved"]), t)
check("export: the file is byte-identical on a second export (nothing depends on the clock or the order of discovery)", flags.dumps(flags.export(list(reversed(notes)), sorter)) == flags.dumps(doc))
out = os.path.join(tmp, "flags.json")
flags.write(out, doc)
check("export: write() saves valid JSON of the schema", json.load(open(out, encoding="utf-8"))["schema"] == flags.SCHEMA)
msg = refused(lambda: flags.write(os.path.join(ROOT, "output", "flags.json"), doc), ValueError)
check("export: write() refuses to write inside output\\", msg and "output" in msg and not os.path.exists(os.path.join(ROOT, "output", "flags.json")), msg)
check("export: from_last_notes takes the (note, rows) pairs a run keeps in LAST_NOTES", flags.from_last_notes([("a note", 3), {"note": "b note", "rows_flagged": 4}], "icici")[1]["rows"] == 4)
cap = os.path.join(tmp, "cap")
os.makedirs(cap)
with open(os.path.join(cap, "cases.jsonl"), "w", encoding="utf-8") as fh:
    fh.write(json.dumps({"script": "godigit_agency_to_config.py", "note": "Please confirm 5 things", "source": {"case": "godigit_x"}, "upload_rows": [1, 2], "rows_flagged": 2}) + "\n")
cli_out = os.path.join(tmp, "cli.json")
with env(GRID_REGISTRY=None, GRID_REGISTRY_FILE=reg_path), contextlib.redirect_stdout(io.StringIO()) as printed:
    code = flags.main(["--capture", cap, "--out", cli_out])
cli = json.load(open(cli_out, encoding="utf-8"))
check("the command line exports a capture folder through the registry", code == 0 and cli["totals"]["clusters"] == 1 and cli["unresolved"][0]["category"] == "confirm" and "1 decision points" in printed.getvalue(), printed.getvalue())

audit = os.path.join(ROOT, ".tmp_automation90", "audit")
if os.path.isfile(os.path.join(audit, "pareto_clusters.json")) and os.path.isdir(os.path.join(audit, "capture")):
    old = {(c["insurer"], c["cluster"]): (c["rows_total"], c["n_raw"]) for c in json.load(open(os.path.join(audit, "pareto_clusters.json"), encoding="utf-8"))["clusters"]}
    allitems = []
    for d in sorted(os.listdir(os.path.join(audit, "capture"))):
        if os.path.isfile(os.path.join(audit, "capture", d, "cases.jsonl")):
            allitems += flags.from_capture(os.path.join(audit, "capture", d))
    new = {(c["insurer"], c["cluster"]): (c["rows_total"], c["n_raw"]) for c in flags.cluster(allitems)}
    check(f"parity with the Phase 0 audit: the {len(old)} decision points, their rows and their wording counts are reproduced exactly", new == old, (len(new), len(old)))
else:
    print("SKIP parity with the Phase 0 audit: its scratch folder is not here")

# ------------------------------------------------------------------ hygiene
lint = os.path.join(ROOT, ".claude", "skills", "grid-converter", "scripts", "cellref_lint.py")
spec = importlib.util.spec_from_file_location("cellref_lint_for_core", lint)
lint_module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(lint_module)
files = [os.path.join(ROOT, "grid_core", f) for f in sorted(os.listdir(os.path.join(ROOT, "grid_core"))) if f.endswith(".py") and f != "engine.py"] + [os.path.abspath(__file__)]
cp = subprocess.run([sys.executable, lint, *files], capture_output=True, text=True, encoding="utf-8")
check(f"cellref_lint finds no cell address, row or column reference in the code written for grid_core ({len(files)} files: every module but the engine, and this suite)", cp.returncode == 0, cp.stdout[-400:])
# The engine is the converters' block moved verbatim, so it carries the findings the block always carried (pandas indexers, a freeze-panes address of the review workbook, scan depths): none of them reads a grid
# by position. The lint is a ratchet for it: a change to the engine may remove one of them and may never add one (the code lint, tools/insurer_review/code_lint.py, judges what a fix ADDS to a converter).
ENGINE_FINDINGS_ON_MOVE = 14
engine_findings = len(lint_module.find(text))
check(f"grid_core/engine.py adds no cell reference to the block it moved ({engine_findings} findings; the block carried {ENGINE_FINDINGS_ON_MOVE} when it was moved)", engine_findings <= ENGINE_FINDINGS_ON_MOVE)
sdk = re.compile(r"^\s*(?:from|import)\s+(openai|anthropic|groq|cohere|mistralai|google\.generativeai|google\.genai)\b", re.M)
every_module = [os.path.join(ROOT, "grid_core", f) for f in sorted(os.listdir(os.path.join(ROOT, "grid_core"))) if f.endswith(".py")]
check(f"grid_core imports no hosted-model SDK ({len(every_module)} modules, the engine included)", not any(sdk.search(open(f, encoding="utf-8").read()) for f in every_module))
check("nothing under output\\ was written by this suite", tree_state(os.path.join(ROOT, "output")) == OUTPUT_BEFORE)

shutil.rmtree(tmp, ignore_errors=True)
failed = sum(1 for _, ok, _ in results if not ok)
print(f"\n{len(results) - failed} passed, {failed} failed")
sys.exit(1 if failed else 0)
