"""Lint for what a FIX adds to a converter script: no grid may be read by a cell address or a fixed position, and no rule may be keyed to one month.

The user's rule (23 Nov 2026 and again 25 Nov 2026): logic must be rule-based and dynamic - a place in a grid is found by its labels and by a rule that finds them, never by an address ("A1"), a fixed
row / column number or a fixed index, so the converter survives a changed layout.  cellref_lint.py guards the DOCUMENTS; this guards the CODE, on the lines a change ADDS only (the scripts hold older,
reviewed code that is not judged here).

    python tools/insurer_review/code_lint.py --file godigit_agency_to_config.py --git HEAD          lines added since the committed version
    python tools/insurer_review/code_lint.py --file godigit_agency_to_config.py --base backups/x.py lines added since a backup copy
    python tools/insurer_review/code_lint.py --file godigit_agency_to_config.py --all               every line (to calibrate a rule on the existing code)

FAIL = a way of reading a grid by address or fixed position: the flow must not finish with one.  WARN = a smell a reviewer must look at and either fix or justify in the report (a fixed index into a row
object that was already found by headers can be legitimate; a month in a rule is not).  Exit code 1 when there is a FAIL."""
import argparse
import difflib
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MONTHS = "JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC|JANUARY|FEBRUARY|MARCH|APRIL|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER"
ADDR = r"[A-Z]{1,3}\$?\d{1,7}"
SHEETISH = r"(?:ws|sheet|sh|worksheet|wsheet|sht|book\s*\[[^\]]+\]|wb\s*\[[^\]]+\]|\w*[Ss]heet\w*)"

RULES = [
    ("cell-address", "FAIL", re.compile(rf"\b{SHEETISH}\s*\[\s*[\"']\$?{ADDR}(?::\$?{ADDR})?[\"']\s*\]"), "a cell or range read by its address (sheet[\"B7\"])"),
    ("cell-by-coordinates", "FAIL", re.compile(r"\.cell\(\s*(?:row\s*=\s*)?\d+\s*,?\s*(?:column\s*=\s*)?\d*|\.cell_value\(\s*\d+\s*,\s*\d+|\.cell_value\(\s*rowx\s*=\s*\d+"), "a cell read by numeric row / column (cell(3, 2), cell_value(5, 1))"),
    ("fixed-row-or-column-window", "FAIL", re.compile(r"\b(?:min_row|min_col|start_row|start_col|first_row|first_col)\s*=\s*(?:[2-9]|\d{2,})\b|\b(?:max_row|max_col)\s*=\s*\d+"), "a fixed row / column window (iter_rows(min_row=4)); 'from the top' (1) is not one"),
    ("fixed-sheet-row", "FAIL", re.compile(r"\.row(?:_values|_slice)?\(\s*\d+\s*[,)]"), "a sheet row taken by number (sheet.row(5))"),
    ("column-letters", "FAIL", re.compile(r"\busecols\s*=\s*[\"'][A-Z]|\bcolumn_letter\s*==|\bget_column_letter\(\s*\d+\s*\)\s*==|[\"'][A-Z]{1,2}:[A-Z]{1,2}[\"']"), "columns chosen by letters (usecols=\"A:F\")"),
    ("positional-table-read", "WARN", re.compile(r"\b(?:skiprows|header)\s*=\s*[1-9]\d*\b|\bnrows\s*=\s*\d+"), "a table start / size fixed by a number (header=3, skiprows=2)"),
    ("literal-row-index", "WARN", re.compile(r"\b(?:rows?|sheet_rows|cells)\s*\[\s*[1-9]\d*\s*\]\s*\[\s*\d+\s*\]|\brows?\s*\[\s*[2-9]\d*\s*\]"), "a literal index into the rows of a sheet (rows[4][2])"),
    ("row-number-test", "WARN", re.compile(r"\b(?:grid_row|gr|g\.r|excel_row|row_no|rownum|row_number|xl_row)\s*(?:==|!=|in|<=|>=|<|>)\s*[\(\[{]?\s*\d+"), "a rule that tests a grid row NUMBER"),
    ("month-in-rule", "WARN", re.compile(rf"[\"'][^\"']*?(?<![A-Za-z])(?:{MONTHS})(?![a-z])[ _'\-]*(?:20)?\d{{2}}(?!\d)[^\"']*[\"']", re.I), "a month and year written into a rule or name (OCT26): the rule must not depend on the month"),
    ("year-month-literal", "WARN", re.compile(r"[\"']20\d\d[-/](?:0[1-9]|1[0-2])(?:[-/]\d\d)?[\"']"), "a dated literal (2026-11) in code"),
]


def added_lines(base_text, new_text):
    """[(line number in the new file, text)] of every line the new text adds to the base text"""
    base, new = base_text.splitlines(), new_text.splitlines()
    out = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, base, new, autojunk=False).get_opcodes():
        if tag in ("insert", "replace"):
            out.extend((j + 1, new[j]) for j in range(j1, j2))
    return out


def lint_lines(lines):
    hits = []
    for no, text in lines:
        code = text.split("#", 1)[0] if "#" in text and not re.search(r"[\"'][^\"']*#[^\"']*[\"']", text) else text
        if not code.strip():
            continue
        for name, severity, rx, why in RULES:
            m = rx.search(code)
            if m:
                hits.append(dict(line=no, rule=name, severity=severity, why=why, match=m.group(0)[:80], text=text.strip()[:160]))
    return hits


def lint_file(path, base_path=None, git_ref=None, all_lines=False):
    new_text = open(os.path.join(ROOT, path) if not os.path.isabs(path) else path, encoding="utf-8").read()
    if all_lines:
        return lint_lines(list(enumerate(new_text.splitlines(), 1)))
    if git_ref:
        base_text = subprocess.run(["git", "show", f"{git_ref}:{path.replace(os.sep, '/')}"], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    else:
        base_text = open(base_path, encoding="utf-8").read() if base_path else ""
    return lint_lines(added_lines(base_text, new_text))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--file", required=True)
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--git")
    g.add_argument("--base")
    g.add_argument("--all", action="store_true")
    a = ap.parse_args(argv)
    hits = lint_file(a.file, a.base, a.git, a.all)
    for h in hits:
        print(f"{h['severity']:4s} {h['rule']:26s} line {h['line']:>5}: {h['text']}")
    fails = sum(1 for h in hits if h["severity"] == "FAIL")
    print(f"{len(hits)} hit(s): {fails} FAIL, {len(hits) - fails} WARN" + ("" if a.all else " on the added lines"))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
