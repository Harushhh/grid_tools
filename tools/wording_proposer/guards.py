"""guards - the code-side gates of the local-model triage (Phase 3 of PLAN_90_AUTOMATION.md, 6 Dec 2026).  Plain code: no model, no network, standard library only.

  risk_of(text)             does a note touch a rate, a limit, a band, a make, a place or a date?  Such a note is NEVER decided as data by this tool: it goes to `escalate_to_code` before
                            any model is asked.  The lexicon is wide on purpose: a wrong escalation costs a person one look, a wrong 'ignore' silences a flag that guards a rate (guardrails 1
                            and 2 of CLAUDE.md).  Any digit is a hit: a number in a note is a rate, an age, a limit or a date.
  reply_risk(text)          the same lexicon over what a MODEL wrote (its reason): a reply that starts to talk about rates is not used.
  forbidden_destination(p)  a proposals file is never written next to an upload, into the registry, the masters, the regression baselines or the web app's data - judged by the NAMES in
                            the path, so it also holds in a disposable copy and for a path typed by hand.
  registry_module()         registry\\registry.py, loaded by its file path: its checks (rate keys, the cell-reference lint, the shape of every entry) are the only validation of an entry.
"""
import importlib.util
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))      # the grid_tools folder

_B = r"(?<![a-z0-9])(?:{})(?![a-z0-9])"                                                      # whole words only


def _words(alternatives):
    return re.compile(_B.format(alternatives), re.I)


RISK = (
    ("rate", re.compile(r"%|" + _B.format(r"po|pi|payouts?|pay[- ]?(?:in|out)s?|rates?|commissions?|margins?|incentives?|discounts?|disc|dis|slabs?|loadings?|percent(?:age)?s?|brokerage"), re.I)),
    ("change", re.compile(r"(?<![a-z0-9])(?:increas|decreas|reduc|revis|enhanc|improv|chang|updat|amend|modif|extra|additional|special|higher|lower|less|more)\w*", re.I)),
    ("math", re.compile(r"[<>=#\d]|" + _B.format(r"upto|up to|above|below|between|beyond|within|at least|at most|maximum|minimum|max|min|per|than|ratio"), re.I)),
    ("layout", _words(r"except|excluding|excluded?|only|allowed?|applicable|declined?|negative|restrict\w*|zones?|rtos?|states?|clusters?|regions?|cit(?:y|ies)|ages?|years?|yrs?|cc|gvw|"
                      r"tons?|tonnage|kg|seat\w*|makes?|models?|fuel|petrol|diesel|cng|lpg|ev|electric|ncb|cpa|zd|dep\w*|stp|satp|saod|comp\w*|tp|od|segments?|categor\w+|vehicles?|"
                      r"polic\w+|renew\w*|new|old|pan|cases?|strictly|avoid\w*|hazardous|mapping|annexure")),
    ("date", _words(r"w\.?e\.?f|effective|valid\w*|till|until|expir\w*|dated?")),
)
RISK_KINDS = tuple(kind for kind, _ in RISK)


def risk_hits(text, per_kind=4):
    """{kind: [the first few words that matched]} in lexicon order - what a person is shown as the reason a note was not decided as data"""
    s = str(text or "")
    out = {}
    for kind, rx in RISK:
        words = []
        for m in rx.finditer(s):
            w = m.group(0).lower()
            if w not in words:
                words.append(w)
            if len(words) >= per_kind:
                break
        if words:
            out[kind] = words
    return out


def risk_of(text):
    """the kinds of risk a note carries, in lexicon order ([] = none of the words that touch a rate, a limit, a band, a make, a place or a date)"""
    return list(risk_hits(text, per_kind=1))


REPLY_KINDS = ("rate", "change")                # what a model's reason must not talk about; its everyday words ('only', 'vehicle') say nothing - the NOTE was already checked with the whole lexicon


def reply_risk(text):
    """the kinds of REPLY_KINDS in a model's reason; a reason with no words at all is a risk too (nothing to read)"""
    return [k for k in risk_of(text) if k in REPLY_KINDS] or ([] if str(text or "").strip() else ["empty"])


# ------------------------------------------------------------------ where a file may NOT be written
FORBIDDEN_DIRS = ("output", "master", "regression", "registry", "rules", "backups")


def forbidden_destination(path):
    """why a proposals file must not be written at this path, or '' when it may: the folder names the uploads, the registry, the masters, the baselines, the learned rules and the backups
    live under, the web app's data folder, and anything that is not a .jsonl file"""
    full = os.path.abspath(str(path))
    low = [p.lower() for p in os.path.normcase(full).replace("/", os.sep).split(os.sep) if p]
    folders = low[:-1]
    for name in FORBIDDEN_DIRS:
        if name in folders:
            return f"a proposals file is never written under a folder named {name}\\ (uploads, the registry, the masters, the baselines and the backups live there)"
    if any(a == "webapp" and b == "data" for a, b in zip(folders, folders[1:])):
        return "a proposals file is never written into the web app's data folder"
    if not low or not low[-1].endswith(".jsonl"):
        return "a proposals file ends in .jsonl (an upload is a .csv, a workbook an .xlsx: those are never written here)"
    return ""


# ------------------------------------------------------------------ the registry, by path
_REGISTRY = None


def registry_module():
    """registry\\registry.py loaded by its file path (the converters run with `python -I`, and a package of that name elsewhere must never shadow it)"""
    global _REGISTRY
    if _REGISTRY is None:
        spec = importlib.util.spec_from_file_location("triage_registry", os.path.join(ROOT, "registry", "registry.py"))
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _REGISTRY = mod
    return _REGISTRY
