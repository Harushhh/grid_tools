"""The learned-readings file (rules/learned_readings.json): one canonical JSON document, one rule per line, so a change shows up as a clean diff and the bytes never depend on the machine.

A rule = a sentence pattern a person approved:  id, family 'cd1', schema, shape (the text with its numbers blanked), example (the text it was approved on), expect (the eight slots as the hand-checked
tables write them), proposal (the token spans), provenance (who proposed it, with which tool, who approved, when).  The converter re-checks every rule against its own example on load
(cd1_rule_problem in the Go Digit script), so a hand-edited or outdated rule is never silently used.

Nothing in this file calls a model."""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402

FORMAT = "learned_readings.v1"


def load(path):
    """the document of the file; an empty one when the file does not exist yet.  A file that is not what this tool writes (not JSON - an empty file, a byte-order mark, a damaged one - not an object, no list of
    rules, an entry that is no rule) is a ValueError that says so: the Go Digit script would not use it either, and nothing here guesses what it was meant to be"""
    if not os.path.exists(path):
        return {"format": FORMAT, "rules": []}
    with open(path, encoding="utf-8") as fh:
        try:
            doc = json.load(fh)
        except ValueError as e:                                    # json.JSONDecodeError and UnicodeDecodeError are both ValueErrors
            raise ValueError(f"{path} is not a {FORMAT} file: it is not valid JSON ({e})")
    if not isinstance(doc, dict) or doc.get("format") != FORMAT:
        raise ValueError(f"{path} is not a {FORMAT} file")
    if not isinstance(doc.get("rules"), list):
        raise ValueError(f"{path} is not a {FORMAT} file: it has no list of rules")
    for n, r in enumerate(doc["rules"], 1):
        if not isinstance(r, dict) or not isinstance(r.get("id"), str):
            raise ValueError(f"entry {n} of {path} is not a rule (a rule is an object with an id)")          # a rule with fields missing is still listed (as a PROBLEM) and can be removed by its id
    return doc


def dumps(doc):
    """canonical bytes: sorted keys, no spaces, one rule per line, rules sorted by id"""
    rules = sorted(doc["rules"], key=lambda r: r["id"])
    line = lambda r: json.dumps(r, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return '{"format":"' + FORMAT + '","rules":[\n' + ",\n".join(line(r) for r in rules) + "\n]}\n"


def next_id(doc, retired=()):
    """the next free id; `retired` = ids that once existed (rules removed since, kept in the history file): an id is never given twice, so a rule id in an old review workbook always means the rule it meant"""
    ids = [r["id"] for r in doc["rules"]] + list(retired)
    nums = [int(i.split("-")[1]) for i in ids if re.fullmatch(r"cd1-\d+", str(i))]
    return f"cd1-{max(nums, default=0) + 1:04d}"


def make_rule(gd, example, proposal, provenance, rule_id):
    """a rule for `example` and its proposal - only if the proposal passes all four checks; ValueError says why not"""
    slots, why = gd.cd1_prove(example, proposal)
    if slots is None:
        raise ValueError(f"the proposal does not pass the checks: {why}")
    return dict(id=rule_id, family="cd1", schema=gd.CD1_RULES_SCHEMA, shape=gd.cd1_shape(example), example=example, expect=common.show(gd, slots), proposal=proposal, provenance=provenance)


def write(path, doc):
    """the document as canonical bytes, atomically (a temporary file, then a rename: a crash never leaves half a file)"""
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(dumps(doc))
        os.replace(tmp, path)
    except BaseException:                                         # a read-only target, a full disk, an interrupt: the old file is untouched and no half-written copy stays behind
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def add(path, rule):
    """append a rule; one shape has one rule, an id is never reused"""
    doc = load(path)
    if any(r.get("shape") == rule["shape"] for r in doc["rules"]):
        raise ValueError(f"there is already a rule for the shape {rule['shape']!r}")
    if any(r["id"] == rule["id"] for r in doc["rules"]):
        raise ValueError(f"the id {rule['id']} is taken")
    doc["rules"].append(rule)
    write(path, doc)
    return doc


def remove(path, rule_id):
    """take one rule out of the file -> the rule that was removed; ValueError when there is no such rule.  The ids of the other rules stay as they are"""
    doc = load(path)
    gone = [r for r in doc["rules"] if r["id"] == rule_id]
    if not gone:
        raise ValueError(f"there is no rule {rule_id} in {path}")
    doc["rules"] = [r for r in doc["rules"] if r["id"] != rule_id]
    write(path, doc)
    return gone[0]
