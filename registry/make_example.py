"""The committed template of the registry: registry\\rules_registry.example.json, all of it made-up placeholder text.

The real file, registry\\rules_registry.json, holds the person's own rulings and the wording of insurer grid notes, so it is git-ignored and
lives only on the person's machine (python registry\\migrate_legacy.py builds it from the legacy stores). This template is what the repository
keeps: one placeholder entry of every kind and status the schema knows, so a reader (and the tests) can see the shape with no real data in it.

  python registry\\make_example.py            write the template (nothing is written when its bytes are unchanged)
  python registry\\make_example.py --check    exit 1 when the committed template is not what this script writes now (the schema moved)

Nothing here reads a grid, a legacy store or output\\; the template is built from the loader's own add(), so it is valid by construction."""
import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
# run as a script this folder is first on sys.path, and `import registry` would find registry.py instead of the package
sys.path[:] = [ROOT] + [p for p in sys.path if os.path.normcase(os.path.abspath(p or os.curdir)) != os.path.normcase(HERE)]
from registry.registry import Registry

EXAMPLE_PATH = os.path.join(HERE, "rules_registry.example.json")
DAY = "2000-01-01"
APPROVED = {"by": "user", "on": DAY}
SOURCE = {"store": "manual", "ref": "example", "legacy_kind": ""}


def build():
    """the template as a Registry: every section, every kind of entry, every status; nothing real"""
    reg = Registry()
    reg.set_blocker_categories({
        "confirm": {"label": "EXAMPLE: the converter wrote something the person confirms", "next": "EXAMPLE: confirm or correct it once", "resolver": "data rule"},
        "no_column": {"label": "EXAMPLE: the upload cannot hold this note", "next": "EXAMPLE: record the decision once", "resolver": "data rule"},
    })

    def put(insurer, section, data, **kw):
        kw.setdefault("approved", APPROVED)
        kw.setdefault("created", DAY)
        kw.setdefault("explanation", "EXAMPLE: placeholder text, not a real rule")
        return reg.add(insurer, section, data, source=SOURCE, **kw)

    # aliases: a name read as another name (map), or a name kept as it is (keep)
    put("godigit", "aliases", {"action": "map", "name_kind": "rto", "from": "EXAMPLE RTO CLUSTER", "to": "EXAMPLE_PORTAL_GROUP"}, script="godigit")
    put("icici", "aliases", {"action": "keep", "name_kind": "makes", "from": "EXAMPLE MAKE NAME"}, script="icici")
    put("shriram", "aliases", {"action": "map", "name_kind": "text", "from": "EXAMPLE OLD SPELLING", "to": "EXAMPLE NEW SPELLING"},
        script="shriram_broker", status="disabled")

    # standing notes: what the person decided about a note the converter would flag
    put("*", "standing_notes", {"action": "ignore", "text": "EXAMPLE note the person has resolved and that is never flagged again"})
    put("*", "standing_notes", {"action": "explain", "text": "EXAMPLE note that is explained in the review sheet"})
    put("godigit", "standing_notes", {"action": "keep_flagged", "text": "EXAMPLE note that stays flagged on purpose"}, script="godigit")
    put("shriram", "standing_notes", {"action": "standing_reason", "text": "EXAMPLE standing note", "reason": "EXAMPLE: not yet reviewed"},
        script="shriram_broker", status="unreviewed", approved=None)
    put("*", "standing_notes", {"action": "ruling", "pattern": "example wording to recognise", "ruling": "EXAMPLE ruling: what the person decided",
                                "resolver": "data rule", "date": DAY})

    # wording rules: a reading of a wording (a whole learned rule) and a pattern that sorts a flagged note into a category
    put("godigit", "wording_rules", {"kind": "cd1_reading", "rule": {"id": "EXAMPLE-READING", "family": "cd1", "shape": "EXAMPLE shape"}}, script="godigit")
    put("*", "wording_rules", {"kind": "blocker_pattern", "pattern": "example wording to match", "category": "confirm", "order": 1})

    # qa overrides: an answer the person gave to a question, a failure already understood, a correction from a review
    put("icici", "qa_overrides", {"kind": "answer", "question": "EXAMPLE question the converter asked", "fp": None,
                                  "answer": {"kind": "choose", "labels": ["EXAMPLE label"]}}, script="icici")
    put("icici", "qa_overrides", {"kind": "failure_note", "error": "EXAMPLE error message", "match": "example error message"})
    put("shriram", "qa_overrides", {"kind": "qa_correction", "id": "EXAMPLE-REVIEW-ID", "decision": "approve", "what": "EXAMPLE what was checked",
                                    "column": "EXAMPLE label of a field", "rows": 0, "grid_check": "EXAMPLE check against the grid", "note": "EXAMPLE note"},
        script="shriram_broker")
    return reg


def main(argv=None):
    ap = argparse.ArgumentParser(description="Write (or check) the committed template registry/rules_registry.example.json.")
    ap.add_argument("--check", action="store_true", help="exit 1 when the committed template is not what this script writes now")
    ap.add_argument("--out", default=EXAMPLE_PATH, help="default: registry\\rules_registry.example.json")
    a = ap.parse_args(argv)
    reg = build()
    if a.check:
        try:
            with open(a.out, encoding="utf-8", newline="") as fh:
                same = fh.read() == reg.dumps()
        except OSError:
            same = False
        print("the registry template is current" if same else f"{a.out} is not what make_example.py writes now: run it without --check")
        return 0 if same else 1
    wrote = reg.save(a.out)
    print(("wrote " if wrote else "unchanged: ") + a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
