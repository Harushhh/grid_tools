"""Shared helpers of the offline wording-proposer tools.  No model, no network: these files only read the repository and the converter scripts.

The checks that decide whether a proposed reading is accepted live IN the Go Digit script (cd1_prove and the functions under it), so the converter can re-check a stored rule on its own
and the tools here never keep a second copy of them.  `load_converter` loads ANY insurer's converter as a module (the triage of Phase 3 reads the master names through it); `load_godigit` is
the Go Digit one, a fresh instance every time, as the CD1 tools and their tests have always used it."""
import importlib.util
import os

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))      # the grid_tools folder
HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.join(HERE, "benchmark", "cd1_benchmark.json")
RULES = os.path.join(ROOT, "rules", "learned_readings.json")

_CONVERTERS = {}


def load_converter(script, fresh=False):
    """a converter script of the grid_tools folder ('godigit_agency_to_config.py') as a module; the learned-readings layer stays OFF unless the caller turns it on.  Cached per script unless `fresh`"""
    os.environ.setdefault("GRID_LEARNED_READINGS", "off")
    if not fresh and script in _CONVERTERS:
        return _CONVERTERS[script]
    spec = importlib.util.spec_from_file_location(os.path.splitext(script)[0], os.path.join(ROOT, script))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    if not fresh:
        _CONVERTERS[script] = m
    return m


def load_godigit():
    """the Go Digit script as a module (a fresh instance each call); the learned-readings layer stays OFF unless the caller turns it on"""
    return load_converter("godigit_agency_to_config.py", fresh=True)


def show(gd, slots):
    """the eight slots as the hand-checked table writes them: 'D D 80 80 80 80 90 90'"""
    return " ".join(gd.cd1_show(s) for s in slots)
