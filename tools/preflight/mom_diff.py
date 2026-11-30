"""What changed between last month's raw grid and this month's: sheets, headings, row labels, notes, make / model
conditions and RTO cluster mappings. Hidden sheets, rows and columns are ignored. Everything is named by labels.

    .venv\\Scripts\\python.exe tools\\preflight\\mom_diff.py <last month grid> <this month grid> [--report <file>.xlsx]

Excel only (.xlsx / .xlsm; .xlsb is read, but Excel's hidden state cannot be seen in it). PDF circulars: not yet.
It reads; it changes nothing. A change it cannot place is reported as removed and new, never guessed."""
import argparse
import collections
import difflib
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
MONTHS = r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
RATE_TEXT = re.compile(r"^\s*(?:\d+(?:\.\d+)?\s*%?|na|n/a|nil|irda|declined?|blocked?|restricted|cc|on approval|[-–])\s*$", re.I)
NOTE_WORDS = re.compile(r"\b(?:declin\w*|not\s+allowed|not\s+applicable|exclud\w*|excl|except|only|other\s+than|restricted|block\w*|upto|up\s+to|above|below|"
                        r"max\w*|min\w*|additional|reduce\w*|less|discount|payout|commission|effect\w*|w\.?e\.?f)\b|%", re.I)
MAKE_WORDS = re.compile(r"\b(?:make|makes|model|models|tata|ashok|leyland|mahindra|maruti|suzuki|eicher|bharat\s*benz|force|swaraj|volvo|bajaj|piaggio|tvs|atul|"
                        r"hero|honda|yamaha|enfield|ktm|hyundai|toyota|kia|renault|nissan|skoda|volkswagen|ford|bmw|mercedes|audi|bolero|dzire|eeco|supro|jeeto|"
                        r"dost|ambass?ador|ertiga|innova|omni)\b", re.I)
STATES = "AN|AP|AR|AS|BH|BR|CG|CH|DD|DL|DN|GA|GJ|HP|HR|JH|JK|KA|KL|LA|LD|MH|ML|MN|MP|MZ|NL|OD|OR|PB|PY|RJ|SK|TG|TN|TR|TS|UA|UK|UP|WB"
RTO_LIST = re.compile(rf"\b({STATES})\s*-?\s*(\d{{1,2}})((?:\s*[,/&]\s*\d{{1,2}}(?![\d.%]))*)(?![\d.%])")
MAPPING_HEAD = re.compile(r"cluster|zone|region|geo|location|area|group", re.I)
MIN_CODES = 20                      # a mapping sheet names at least this many RTO codes ...
MIN_CODE_ROWS = 0.3                 # ... and on at least this share of its rows (a rate sheet names a few in its notes: those are notes)
SECTIONS = ("Sheets", "Headings", "Rows", "Notes", "Make conditions", "RTO mappings")
DATES = re.compile(rf"\b\d{{1,2}}\s*(?:st|nd|rd|th)?\s*(?:{MONTHS})\b\s*'?\s*(?:\d{{2,4}}\b)?"
                   rf"|\b(?:{MONTHS})\b\s*'?\s*\d{{2,4}}\b|\b\d{{1,2}}[./-]\d{{1,2}}[./-]\d{{2,4}}\b", re.I)


def clean(value):
    return " ".join(str(value).split()) if value is not None else ""


def is_rate(value):
    if isinstance(value, bool):
        return False
    return isinstance(value, (int, float)) or (isinstance(value, str) and bool(RATE_TEXT.match(value)))


def undated(text):
    """A heading or label without its dates, so that a new month in a title is not a new heading."""
    return " ".join(DATES.sub("<date>", str(text).lower()).split())


def codes_in(text):
    found = set()
    for m in RTO_LIST.finditer(str(text).upper()):
        state = m.group(1)
        for digits in [m.group(2)] + re.findall(r"\d+", m.group(3) or ""):
            found.add(f"{state}{int(digits):02d}")
    return found


# ------------------------------------------------------------------ reading (visible content only)
def read_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    sheets, skipped = [], collections.Counter()
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            skipped["hidden sheets"] += 1
            continue
        used = [(r, c) for (r, c), cell in ws._cells.items() if cell.value not in (None, "")]
        if not used:
            continue
        last_r, last_c = max(r for r, _ in used), max(c for _, c in used)
        raw = [[ws._cells[(r, c)].value if (r, c) in ws._cells else None for c in range(1, last_c + 1)] for r in range(1, last_r + 1)]
        filled = [list(row) for row in raw]
        for m in ws.merged_cells.ranges:
            if m.min_row <= last_r and m.min_col <= last_c:
                value = raw[m.min_row - 1][m.min_col - 1]
                for r in range(m.min_row, min(m.max_row, last_r) + 1):
                    for c in range(m.min_col, min(m.max_col, last_c) + 1):
                        filled[r - 1][c - 1] = value
        hidden_rows = {r for r, d in ws.row_dimensions.items() if d.hidden}
        hidden_cols = set()
        for d in ws.column_dimensions.values():
            if d.hidden and d.min:
                hidden_cols.update(range(d.min, (d.max or d.min) + 1))
        skipped["hidden rows with data"] += sum(1 for r in hidden_rows if r <= last_r and any(v not in (None, "") for v in raw[r - 1]))
        skipped["hidden columns with data"] += sum(1 for c in hidden_cols if c <= last_c and any(row[c - 1] not in (None, "") for row in raw))
        keep_c = [c for c in range(last_c) if c + 1 not in hidden_cols]
        keep_r = [r for r in range(last_r) if r + 1 not in hidden_rows]
        sheets.append((ws.title, [[raw[r][c] for c in keep_c] for r in keep_r], [[filled[r][c] for c in keep_c] for r in keep_r]))
    return sheets, skipped


def read_xlsb(path):
    from pyxlsb import open_workbook
    sheets = []
    with open_workbook(path) as wb:
        for name in wb.sheets:
            with wb.get_sheet(name) as sh:
                rows = [[c.v for c in row] for row in sh.rows()]
            if any(v not in (None, "") for row in rows for v in row):
                sheets.append((name, rows, rows))
    return sheets, collections.Counter({"xlsb: hidden sheets, rows and columns cannot be detected": 1})


def read(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path)
    if ext == ".xlsb":
        return read_xlsb(path)
    sys.exit(f"cannot compare {os.path.basename(path)}: only Excel workbooks (.xlsx, .xlsm, .xlsb) so far")


# ------------------------------------------------------------------ one sheet as labels
class Sheet:
    def __init__(self, title, raw, filled):
        self.title = clean(title)
        height = next((i for i, row in enumerate(raw[:25]) if sum(is_rate(v) for v in row) >= 2), min(5, len(raw)))
        width = max((len(r) for r in filled), default=0)
        self.heads = []
        for j in range(width):
            chain = []
            for row in filled[:height]:
                text = clean(row[j]) if j < len(row) else ""
                if text and not is_rate(text) and (not chain or chain[-1] != text) and len(text) <= 120:
                    chain.append(text)
            self.heads.append(" > ".join(chain))
        self.rows = []                           # [(label parts [(heading, text)], values [(heading key, text)])]
        for row in raw[height:]:
            first = next((j for j, v in enumerate(row) if v not in (None, "") and is_rate(v)), len(row))
            parts = [(self.leaf(j), clean(v)) for j, v in enumerate(row[:first]) if clean(v) and len(clean(v)) <= 120]
            values = [(undated(self.heads[j]) if j < len(self.heads) else "", clean(row[j])) for j in range(first, len(row)) if row[j] not in (None, "")]
            if parts and values:                 # a table row has a label and at least one rate; a lone text is a note (compared under Notes)
                self.rows.append((parts, values))
        self.mapping = mapping_of(raw, height, self.heads)
        listed = [row for row in raw if not (self.mapping and any(isinstance(v, str) and codes_in(v) for v in row))]
        texts = [clean(v) for row in listed for v in row if isinstance(v, str) and clean(v)]
        self.notes = list(dict.fromkeys(t for t in texts if len(t) >= 25 or (len(t) >= 8 and NOTE_WORDS.search(t))))
        self.makes = list(dict.fromkeys(t for t in texts if MAKE_WORDS.search(t)))


    def leaf(self, j):
        return undated(self.heads[j].split(" > ")[-1]) if j < len(self.heads) else ""

    def labelled(self, common):
        """({row key: label as written}, {(row key, heading key): values}) using only the label columns both months have."""
        labels, values = {}, collections.defaultdict(list)
        for parts, held in self.rows:
            kept = [t for h, t in parts if h in common] or [t for _, t in parts]
            written = " | ".join(kept)[:240]
            key = undated(written)
            labels.setdefault(key, written)
            for head, v in held:
                values[(key, head)].append(v)
        return labels, values


def mapping_of(raw, height, heads):
    """{label: set of RTO codes} for a sheet that lists many codes; {} otherwise. Wide lists (a cluster per column) and
    long lists (a cluster beside each code or code list) are both read."""
    if sum(len(codes_in(v)) for row in raw for v in row if isinstance(v, str)) < MIN_CODES:
        return {}
    width = max(len(r) for r in raw)
    body = raw[height:] if height < len(raw) else raw
    with_codes = sum(1 for r in body if any(isinstance(v, str) and codes_in(v) for v in r))
    if with_codes < MIN_CODE_ROWS * max(1, sum(1 for r in body if any(v not in (None, "") for v in r))):
        return {}
    columns = []
    for j in range(width):
        cells = [str(r[j]) for r in body if j < len(r) and r[j] not in (None, "")]
        columns.append(sum(1 for c in cells if codes_in(c)) / len(cells) if cells else 0.0)
    code_columns = [j for j, share in enumerate(columns) if share >= 0.6]
    out = collections.defaultdict(set)
    if len(code_columns) >= 3 and all(j < len(heads) and heads[j] and not codes_in(heads[j]) for j in code_columns):
        for r in body:
            for j in code_columns:
                if j < len(r) and r[j] not in (None, ""):
                    out[heads[j]] |= codes_in(r[j])
        return dict(out)
    grouping = []                       # the columns that group the codes (a state, a status, a cluster): few different texts over many rows
    for j in range(width):
        cells = [clean(r[j]) for r in body if j < len(r) and clean(r[j]) and not is_rate(r[j])]
        if columns[j] < 0.5 and len(cells) >= 0.5 * with_codes and len(set(cells)) <= 0.5 * len(cells):
            grouping.append(j)
    named = next((j for j in range(width) if j < len(heads) and MAPPING_HEAD.search(heads[j] or "") and columns[j] < 0.5), None)
    for r in body:
        found = set()
        for v in r:
            if isinstance(v, str):
                found |= codes_in(v)
        if not found:
            continue
        label = " | ".join(clean(r[j]) for j in grouping if j < len(r) and clean(r[j]))
        if not label and named is not None and named < len(r):
            label = clean(r[named])
        if not label:
            label = next((clean(v) for v in r if isinstance(v, str) and clean(v) and not codes_in(v) and not is_rate(v)), "(no label on the row)")
        out[label] |= found
    return dict(out)


def title_key(title):
    words = re.sub(rf"\b(?:{MONTHS})\b|\d+|[^a-z]+", " ", title.lower().replace("'", " "))
    return " ".join(words.split()) or title.lower()


def pair_sheets(old, new):
    """[(old sheet or None, new sheet or None)] by title without month and year; then by shared headings."""
    left, pairs = list(new), []
    for o in old:
        match = next((n for n in left if title_key(n.title) == title_key(o.title)), None)
        if match:
            left.remove(match)
        pairs.append((o, match))
    for i, (o, n) in enumerate(pairs):
        if n is None and left:
            scored = [(len(set(o.heads) & set(c.heads) - {""}) / max(1, len(set(o.heads) | set(c.heads) - {""})), c) for c in left]
            score, best = max(scored, key=lambda x: x[0])
            if score >= 0.5:
                left.remove(best)
                pairs[i] = (o, best)
    return pairs + [(None, n) for n in left]


def words_changed(a, b, context=4):
    wa, wb = a.split(), b.split()
    parts = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, wa, wb, autojunk=False).get_opcodes():
        if tag != "equal":
            before = " ".join(wa[max(0, i1 - context):i1])
            parts.append(f"... {before} [{' '.join(wa[i1:i2]) or '(nothing)'} -> {' '.join(wb[j1:j2]) or '(nothing)'}]")
    return " ".join(parts)


def changed_texts(old, new):
    gone = [t for t in old if t not in set(new)]
    added = [t for t in new if t not in set(old)]
    out = []
    for t in list(gone):
        close = difflib.get_close_matches(t, added, n=1, cutoff=0.6)
        if close:
            kind = "date only" if undated(t) == undated(close[0]) else "edited"
            out.append((kind, close[0], words_changed(t, close[0])))
            gone.remove(t)
            added.remove(close[0])
    out += [("new", t, "") for t in added] + [("removed", t, "") for t in gone]
    return sorted(out, key=lambda x: x[0] == "date only")                   # dates alone last: they are stamps, not new conditions


def compare(old_path, new_path):
    old_raw, old_skipped = read(old_path)
    new_raw, new_skipped = read(new_path)
    old = [Sheet(*s) for s in old_raw]
    new = [Sheet(*s) for s in new_raw]
    found = {s: [] for s in SECTIONS}
    for o, n in pair_sheets(old, new):
        if o is None:
            found["Sheets"].append(("new sheet", n.title, ""))
            continue
        if n is None:
            found["Sheets"].append(("sheet gone", o.title, ""))
            continue
        name = n.title
        if title_key(o.title) != title_key(n.title):
            found["Sheets"].append(("renamed", name, f"was '{o.title}'"))
        oh = {undated(h): h for h in o.heads if h}
        nh = {undated(h): h for h in n.heads if h}
        found["Headings"] += [("new", name, nh[h]) for h in sorted(set(nh) - set(oh))] + [("removed", name, oh[h]) for h in sorted(set(oh) - set(nh))]
        common = {h for parts, _ in o.rows for h, _ in parts if h} & {h for parts, _ in n.rows for h, _ in parts if h}
        listing = bool(o.mapping or n.mapping)                     # a mapping sheet is compared cluster by cluster below, not row by row
        orows, ovalues = ({}, {}) if listing else o.labelled(common)
        nrows, nvalues = ({}, {}) if listing else n.labelled(common)
        found["Rows"] += [("new", name, nrows[r]) for r in nrows if r not in orows] + [("removed", name, orows[r]) for r in orows if r not in nrows]
        shared = set(ovalues) & set(nvalues)
        moved = sum(1 for k in shared if sorted(ovalues[k]) != sorted(nvalues[k]))
        if moved:
            found["Sheets"].append(("values changed", name, f"{moved:,} of {len(shared):,} places with the same row label and heading"))
        found["Notes"] += [(kind, name, text if not detail else f"{text}  ||  changed: {detail}") for kind, text, detail in changed_texts(o.notes, n.notes)]
        om, nm = set(o.makes), set(n.makes)
        found["Make conditions"] += [("new", name, t) for t in n.makes if t not in om] + [("removed", name, t) for t in o.makes if t not in nm]
        for label in sorted(set(o.mapping) | set(n.mapping)):
            a, b = o.mapping.get(label), n.mapping.get(label)
            if a == b:
                continue
            if a is None:
                found["RTO mappings"].append(("new cluster", name, f"{label}: {', '.join(sorted(b))}"))
            elif b is None:
                found["RTO mappings"].append(("cluster gone", name, f"{label}: {', '.join(sorted(a))}"))
            else:
                parts = ([f"added {', '.join(sorted(b - a))}"] if b - a else []) + ([f"removed {', '.join(sorted(a - b))}"] if a - b else [])
                found["RTO mappings"].append(("codes changed", name, f"{label}: {'; '.join(parts)}"))
    found["Notes"].sort(key=lambda x: x[0] == "date only")
    mapped = {"old": sum(1 for s in old if s.mapping), "new": sum(1 for s in new if s.mapping)}
    return found, {"old": old_skipped, "new": new_skipped}, mapped


def write_report(found, skipped, mapped, old_path, new_path, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["last month", os.path.basename(old_path)])
    ws.append(["this month", os.path.basename(new_path)])
    for section in SECTIONS:
        ws.append([section, len(found[section])])
    for side, counts in skipped.items():
        for what, n in counts.items():
            if n:
                ws.append([f"ignored ({'last' if side == 'old' else 'this'} month): {what}", n])
    ws.append(["sheets with an RTO mapping (last, this)", f"{mapped['old']}, {mapped['new']}"])
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 60, 60
    for section in SECTIONS:
        sh = wb.create_sheet(section)
        sh.append(["change", "sheet", "what"])
        for row in found[section]:
            sh.append([str(x)[:32000] for x in row])
        for i, width in enumerate((14, 30, 120), 1):
            sh.column_dimensions[sh.cell(1, i).column_letter].width = width
        for row in sh.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for cell in sh[1]:
            cell.font = Font(bold=True)
        sh.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Month-over-month diff of two raw grids, by labels (read only).")
    ap.add_argument("old", help="last month's raw grid")
    ap.add_argument("new", help="this month's raw grid")
    ap.add_argument("--report", help="also write the full list to this .xlsx (never inside output\\)")
    ap.add_argument("--show", type=int, default=6, help="items shown per section (default 6)")
    a = ap.parse_args(argv)
    if a.report:
        folder = os.path.normcase(os.path.realpath(os.path.join(ROOT, "output"))) + os.sep
        if os.path.normcase(os.path.realpath(a.report)).startswith(folder):
            ap.error("--report is inside output\\: that folder holds your uploads and is never written by this tool")
    found, skipped, mapped = compare(a.old, a.new)
    print(f"{os.path.basename(a.old)}  ->  {os.path.basename(a.new)}")
    for side, counts in skipped.items():
        shown = ", ".join(f"{n} {what}" for what, n in counts.items() if n)
        if shown:
            print(f"  ignored in the {'last' if side == 'old' else 'new'} grid: {shown}")
    if not mapped["old"] and not mapped["new"]:
        print("  no sheet with an RTO mapping was found in either grid")
    for section in SECTIONS:
        kinds = collections.Counter(k for k, _, _ in found[section])
        print(f"{section}: {len(found[section])} change(s)" + (f" ({', '.join(f'{k} {n}' for k, n in kinds.most_common())})" if kinds else ""))
        for kind, sheet, what in found[section][:a.show]:
            print(f"    {kind:<14} [{sheet}] {what[:180]}")
        if len(found[section]) > a.show:
            print(f"    ... {len(found[section]) - a.show} more" + ("" if a.report else " (use --report for all)"))
    if a.report:
        write_report(found, skipped, mapped, a.old, a.new, a.report)
        print(f"full list -> {a.report}")
    return found


if __name__ == "__main__":
    main()
