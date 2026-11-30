"""Every standing (no action) note that holds a number or a percentage must carry a reason: a converter treats such a
note as handled, and twice it was a rule the person applied by hand. The converters are read as text, never run.

    .venv\\Scripts\\python.exe tools\\preflight\\standing_notes.py              # list them with their reason
    .venv\\Scripts\\python.exe tools\\preflight\\standing_notes.py --record-new  # add new ones to the list as 'not yet reviewed'

A reason is the converter's own STANDING_WHY entry, or one in tools\\preflight\\standing_reviewed.json. An entry with
neither fails tests\\preflight_tests.py: read the note, then write why it needs no action (or build its rule)."""
import argparse
import ast
import datetime
import glob
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
REVIEWED = os.path.join(HERE, "standing_reviewed.json")
NOT_REVIEWED = "not yet reviewed"


def _text(node, lists):
    """A string written in the source: a literal, an implicit or '+' concatenation, or an item of a list above."""
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    if isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        a, b = _text(node.left, lists), _text(node.right, lists)
        return a + b if a is not None and b is not None else None
    if isinstance(node, ast.Subscript) and isinstance(node.value, ast.Name) and isinstance(node.slice, ast.Constant):
        held = lists.get(node.value.id, [])
        i = node.slice.value
        return held[i] if isinstance(i, int) and -len(held) <= i < len(held) else None
    return None


def standing_of(path):
    """(the STANDING_NOTES texts, the keys of STANDING_WHY) of one converter."""
    with open(path, encoding="utf-8") as fh:
        tree = ast.parse(fh.read())
    lists, reasons = {}, []
    for node in tree.body:
        if not (isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name)):
            continue
        name = node.targets[0].id
        if name == "STANDING_NOTES" and isinstance(node.value, (ast.List, ast.Tuple, ast.Set)):
            lists[name] = [t for t in (_text(e, lists) for e in node.value.elts) if t is not None]
        if name == "STANDING_WHY" and isinstance(node.value, ast.Dict):
            reasons = [t for t in (_text(k, lists) for k in node.value.keys if k is not None) if t is not None]
    return lists.get("STANDING_NOTES", []), reasons


def numeric(text):
    return bool(re.search(r"\d|%", text))


def fold(text):
    return re.sub(r"[^a-z0-9%]+", "", text.lower())


def survey(root=ROOT, reviewed=REVIEWED):
    """[(converter, note, reason or None)] for every standing note that holds a number or a percentage."""
    book = {}
    if os.path.exists(reviewed):
        with open(reviewed, encoding="utf-8") as fh:
            book = json.load(fh).get("notes", {})
    out = []
    for path in sorted(glob.glob(os.path.join(root, "*_to_config.py"))):
        script = os.path.basename(path)
        notes, why = standing_of(path)
        covered = {fold(k) for k in why}
        listed = {fold(k): v for k, v in book.get(script, {}).items()}
        for note in notes:
            if numeric(note):
                reason = "reason in the converter (STANDING_WHY)" if fold(note) in covered else listed.get(fold(note))
                out.append((script, note, reason))
    return out


def record_new(rows, reviewed=REVIEWED):
    data = {"about": "Standing notes that hold a number: why each needs no action. 'not yet reviewed' = listed, not judged.", "notes": {}}
    if os.path.exists(reviewed):
        with open(reviewed, encoding="utf-8") as fh:
            data = json.load(fh)
    added = 0
    for script, note, reason in rows:
        if reason is None:
            data["notes"].setdefault(script, {})[note] = f"{NOT_REVIEWED} (listed {datetime.date.today():%d %b %Y})"
            added += 1
    with open(reviewed, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return added


def main(argv=None):
    ap = argparse.ArgumentParser(description="Standing notes that hold a number, and their reasons.")
    ap.add_argument("--record-new", action="store_true", help="add the ones without a reason to the list as 'not yet reviewed'")
    a = ap.parse_args(argv)
    rows = survey()
    if a.record_new:
        print(f"{record_new(rows)} note(s) added to {os.path.relpath(REVIEWED, ROOT)}")
        rows = survey()
    for script, note, reason in rows:
        print(f"{script:34} {'NO REASON' if reason is None else reason[:48]:<48}  {note[:90]}")
    new = sum(1 for r in rows if r[2] is None)
    waiting = sum(1 for r in rows if r[2] and r[2].startswith(NOT_REVIEWED))
    print(f"{len(rows)} standing note(s) hold a number: {new} without a reason, {waiting} listed but not yet reviewed")
    return 1 if new else 0


if __name__ == "__main__":
    sys.exit(main())
