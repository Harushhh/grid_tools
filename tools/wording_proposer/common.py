"""Shared helpers of the offline wording-proposer tools.  No model, no network: these files only read the repository and the Go Digit script.

The checks that decide whether a proposed reading is accepted live IN the Go Digit script (cd1_prove and the functions under it), so the converter can re-check a stored rule on its own
and the tools here never keep a second copy of them."""
import importlib.util
import os

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))      # the grid_tools folder
HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.join(HERE, "benchmark", "cd1_benchmark.json")
RULES = os.path.join(ROOT, "rules", "learned_readings.json")


def load_godigit():
    """the Go Digit script as a module; the learned-readings layer stays OFF unless the caller turns it on"""
    os.environ.setdefault("GRID_LEARNED_READINGS", "off")
    spec = importlib.util.spec_from_file_location("godigit_agency_to_config", os.path.join(ROOT, "godigit_agency_to_config.py"))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def show(gd, slots):
    """the eight slots as the hand-checked table writes them: 'D D 80 80 80 80 90 90'"""
    return " ".join(gd.cd1_show(s) for s in slots)
