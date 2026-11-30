"""Sort every flagged note by what holds it back and by what you already decided. No model, nothing changed.

    .venv\\Scripts\\python.exe tools\\edge_cases\\triage.py --cases <capture folder or cases.jsonl> [more] --out <file>.xlsx
    .venv\\Scripts\\python.exe tools\\edge_cases\\triage.py --upload <upload.csv> [--upload sbi:<file>.csv] --out <file>.xlsx

The insurer comes from the converter's name (cases) or the file's name (uploads; `insurer:path` says it).
Blockers come from tools\\edge_cases\\blockers.json; earlier answers from the web app's memory (read only) and from
the decisions listed in that file. A note no rule sorts is listed as 'Not sorted yet', never guessed."""
import argparse
import collections
import csv
import json
import os
import re
import sqlite3
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, HERE)
from capture import inside, notes_of  # noqa: E402

INSURERS = ("liberty", "magma", "rsa", "united", "shriram", "godigit", "sbi", "icici", "indusind")
REOPENED_FROM = "2026-11-28"                # the web answers of 28 Nov 2026 'keep flagged' are open again for the resolver (the person, 30 Nov 2026)
COLUMNS = ["insurer", "source", "note", "rows_flagged", "blocker", "earlier_ruling", "reopened", "resolver", "next_action", "grid_rows", "flagged_in"]


def key(text):
    return re.sub(r"[^a-z0-9]+", "", str(text).lower())


def insurer_of(name):
    base = os.path.basename(name).lower()
    for ins in INSURERS:
        if ins in base:
            return ins
    sys.exit(f"cannot tell the insurer of {name!r}: write it as insurer:path (one of {', '.join(INSURERS)})")


def load_book(path=None):
    with open(path or os.path.join(HERE, "blockers.json"), encoding="utf-8") as fh:
        book = json.load(fh)
    for entry in book["rules"] + book["decisions"]:
        entry["rx"] = re.compile(entry["pattern"], re.I)
        assert entry["insurer"] == "*" or entry["insurer"] in INSURERS, entry
    assert all(r["category"] in book["categories"] for r in book["rules"]), "a rule names a category that does not exist"
    return book


def web_answers(db):
    """[(kind, folded text, date)] of the web memory's answers about notes and names; read only."""
    if not db or not os.path.exists(db):
        return []
    con = sqlite3.connect("file:" + db.replace("\\", "/") + "?mode=ro", uri=True)
    try:
        rows = con.execute("SELECT kind, match_text, data, substr(created_at, 1, 10) FROM rules "
                           "WHERE enabled = 1 AND kind IN ('kept_note', 'kept_name', 'note_explanation', 'standing_note')").fetchall()
    finally:
        con.close()
    out = []
    for kind, match, data, created in rows:
        d = json.loads(data) if data else {}
        folded = key(d.get("text") or d.get("name") or match)
        if folded:
            out.append((kind, folded, created or ""))
    return out


def sort_note(book, answers, insurer, note):
    """(category, ruling text, reopened, resolver) of one note."""
    category = next((r["category"] for r in book["rules"] if r["insurer"] in ("*", insurer) and r["rx"].search(note)), "unsorted")
    resolver = book["categories"][category]["resolver"]
    folded = key(note)
    hits = [(kind, created) for kind, t, created in answers if t == folded or (len(t) > 20 and (t in folded or folded in t))]
    kept = [c for kind, c in hits if kind.startswith("kept") and c >= REOPENED_FROM]
    rulings, reopened = [], False
    if kept:
        rulings.append(f"web app: keep flagged ({max(kept)}) - open again for the resolver (your decision of 30 Nov 2026)")
        reopened = True
    elif hits:
        rulings.append("web app: explained or no action needed (" + max(c for _, c in hits) + ")")
        resolver = "skip: you answered it in the web app"
    for d in book["decisions"]:
        if d["insurer"] == insurer and d["rx"].search(note):
            rulings.append(f"{d['date']}: {d['ruling']}")
            resolver = d["resolver"]
            reopened = reopened and not d["resolver"].startswith("skip")
    return category, "; ".join(rulings), reopened, resolver


def from_cases(path):
    path = os.path.join(path, "cases.jsonl") if os.path.isdir(path) else path
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            case = json.loads(line)
            script = case["script"]
            source = (case.get("source") or {}).get("case") or os.path.basename(os.path.dirname(os.path.abspath(path)))
            yield dict(insurer=insurer_of(script), source=source, note=case.get("note_full") or case["note"], rows=case["rows_flagged"],
                       grid_rows=", ".join(case.get("grid_rows") or []), flagged_in=", ".join(sorted({c["caller"] for c in case.get("calls", [])})))


def from_upload(spec):
    insurer, _, path = spec.partition(":")
    if insurer not in INSURERS:                           # a plain path (a Windows drive letter also has a colon)
        insurer, path = insurer_of(spec), spec
    counts = collections.Counter()
    with open(path, encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            counts.update(set(notes_of(row.get("remarks", ""))))
    for note, rows in counts.items():
        yield dict(insurer=insurer, source=os.path.basename(path), note=note, rows=rows, grid_rows="", flagged_in="")


def triage(items, book, answers):
    out = []
    for item in items:
        category, ruling, reopened, resolver = sort_note(book, answers, item["insurer"], item["note"])
        out.append({"insurer": item["insurer"], "source": item["source"], "note": item["note"], "rows_flagged": item["rows"],
                    "blocker": book["categories"][category]["label"], "category": category, "earlier_ruling": ruling,
                    "reopened": "yes" if reopened else "", "resolver": resolver, "next_action": book["categories"][category]["next"],
                    "grid_rows": item["grid_rows"], "flagged_in": item["flagged_in"]})
    return sorted(out, key=lambda r: (r["insurer"], r["category"], -r["rows_flagged"]))


def write(rows, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "Notes"
    ws.append(COLUMNS)
    for r in rows:
        ws.append([str(r[c])[:32000] if isinstance(r[c], str) else r[c] for c in COLUMNS])
    for i, width in enumerate((10, 22, 80, 12, 34, 44, 9, 34, 40, 22, 22), 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    summary = wb.create_sheet("Summary")
    summary.append(["insurer", "blocker", "notes", "rows_flagged"])
    tally = collections.defaultdict(lambda: [0, 0])
    for r in rows:
        t = tally[(r["insurer"], r["blocker"])]
        t[0] += 1
        t[1] += r["rows_flagged"]
    for (insurer, blocker), (n, flagged) in sorted(tally.items()):
        summary.append([insurer, blocker, n, flagged])
    for i, width in enumerate((12, 50, 8, 14), 1):
        summary.column_dimensions[summary.cell(1, i).column_letter].width = width
    for sheet in (ws, summary):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        sheet.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Sort flagged notes by blocker and by your earlier answers (no model).")
    ap.add_argument("--cases", action="append", default=[], help="a capture folder or its cases.jsonl (repeat)")
    ap.add_argument("--upload", action="append", default=[], help="an upload CSV, or insurer:path (repeat)")
    ap.add_argument("--out", required=True, help="the .xlsx to write (never inside output\\)")
    ap.add_argument("--web-db", default=os.path.join(ROOT, "webapp", "data", "app.db"), help="the web app memory ('none' to leave it out)")
    a = ap.parse_args(argv)
    if not a.cases and not a.upload:
        ap.error("give --cases and / or --upload")
    if inside(a.out, os.path.join(ROOT, "output")):
        ap.error("--out is inside output\\: that folder holds your uploads and is never written by this tool")
    book = load_book()
    db = None if a.web_db == "none" else a.web_db
    answers = web_answers(db)
    items = [x for p in a.cases for x in from_cases(p)] + [x for p in a.upload for x in from_upload(p)]
    rows = triage(items, book, answers)
    write(rows, a.out)
    total = sum(r["rows_flagged"] for r in rows)
    print(f"{len(rows)} note(s), {total:,} flagged row-note pairs -> {a.out}")
    by = collections.Counter()
    for r in rows:
        by[r["blocker"]] += 1
    for blocker, n in by.most_common():
        print(f"  {n:>4} note(s)  {blocker}")
    print(f"re-opened for the resolver: {sum(1 for r in rows if r['reopened'])} note(s)" + ("" if answers else " (web memory not read)"))
    unsorted = [r for r in rows if r["category"] == "unsorted"]
    if unsorted:
        print(f"WARNING: {len(unsorted)} note(s) are not sorted - add rules to blockers.json")
    return rows


if __name__ == "__main__":
    main()
