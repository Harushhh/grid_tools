"""grid_core - what every converter shares, kept ONCE (PLAN_90_AUTOMATION.md, Phase 2, section 11).

    engine.py   the shared block, verbatim: the question layer, the cell readers, ManualReview, the CSV writer, the masters, the table finder ...
    rules.py    the registry hook: the approved rules of registry\\rules_registry.json, fed to the two channels a converter already reads
    flags.py    the flag-cluster export: the settled B* notes apart from the unresolved flags

A converter puts these two lines where the block used to be pasted (the folder is added by hand because `python -I` leaves the script's folder off sys.path):

    import grid_core
    grid_core.install(globals(), insurer="godigit", script="godigit")

`install` compiles engine.py with its REAL path, so a traceback shows the lines of grid_core/engine.py, and executes it inside the namespace of the converter that
called it. Every name behaves exactly as when the block was pasted into the script: the script's own code, its overrides (`RTO_NAMES = ...`, `MAKE_DEFINITIONS = ...`),
the tests that set `mod.NAME = ...` and `global LAST_LOWEST` in a script function all see the same names, and every converter module keeps its own run state.
Splitting engine.py into topic modules comes only after all eleven converters use it (PLAN_90_AUTOMATION.md, section 11).
"""
import ast
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENGINE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine.py")
BLOCK_START = re.compile(r"^# %% -+ QUESTIONS\n", re.M)         # the heading the block has always started with (sync_shared.py, check_regressions.py)

# what the converter must have above its install call: its own constants and the modules the engine uses without importing them
HOST_NAMES = ("EXCEL_EXTS", "IN_COLAB", "KEY_COLUMNS", "OUTPUT_FOLDER", "colab_files",
              "difflib", "dt", "math", "np", "os", "pd", "re", "sys", "time", "traceback")

_CODE = None


def engine_text():
    with open(ENGINE_PATH, encoding="utf-8") as fh:
        return fh.read()


def engine_block(text=None):
    """The block inside engine.py: from its QUESTIONS heading to the end of the file - the very text the converters that still carry a private copy hold between
    their QUESTIONS and READING THE ... headings (sync_shared.py copies it there, check_regressions.py demands that they are equal)."""
    text = engine_text() if text is None else text
    m = BLOCK_START.search(text)
    return text[m.start():] if m else None


def engine_names():
    """The names engine.py defines at its top level (functions, classes, assignments): what a converter gets from install()."""
    names = []
    for node in ast.parse(engine_text()).body:
        if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
            names.append(node.name)
        elif isinstance(node, (ast.Assign, ast.AnnAssign, ast.AugAssign)):
            for t in (node.targets if isinstance(node, ast.Assign) else [node.target]):
                names += [n.id for n in ast.walk(t) if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Store)]
    return sorted(set(names))


def _code():
    global _CODE
    if _CODE is None:
        _CODE = compile(engine_text(), ENGINE_PATH, "exec", dont_inherit=True)       # the real file name: tracebacks and debuggers show grid_core/engine.py
    return _CODE


def install(ns, insurer=None, script=None):
    """Execute the engine inside `ns`, the globals() of a converter, and (with `insurer` and `script`) attach the registry hook of grid_core.rules.
    Raises a plain RuntimeError when the converter lacks something the engine needs: nothing is executed then."""
    missing = [n for n in HOST_NAMES if n not in ns]
    if missing:
        raise RuntimeError("grid_core.install: the converter must define " + ", ".join(missing) + " above the install call")
    here = ns.get("__file__")
    if here and os.path.normcase(os.path.dirname(os.path.abspath(here))) != os.path.normcase(ROOT):
        raise RuntimeError(f"grid_core.install: this converter ({here}) and grid_core ({ROOT}) are from different folders; a converter and its grid_core must be one checkout")
    exec(_code(), ns)
    if insurer and script:
        from grid_core import rules
        rules.attach(ns, insurer, script)
