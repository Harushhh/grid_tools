"""Check an upload CSV before it goes to the portal. It reads; it never changes a file.

    .venv\\Scripts\\python.exe tools\\preflight\\preflight_check.py <upload.csv> [more.csv] [--master <make_model_master.xlsx>] [--report <file>.xlsx]

Rules: docs\\master-playbook.md. HARD findings (exit code 2): a wrong column list; a range whose min is not below its
max; a make group that is not verbatim in the make / model master (or blank, or the 'new mapping' warning text); a
negative rate. WARNINGS (listed, never blocking yet): combined values, rate-column routing (an IRDA row on OD 15, or
15 less a note modifier of irda_modifiers.json, is allowed), payout not payin - 7, overlapping or gapped age bands,
STP rows without NA, dates, repeated keys."""
import argparse
import collections
import csv
import datetime
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
COLUMNS = ["id", "insurance_company", "insurer_vertical", "product", "sub_product", "policy_type", "fuel_type", "make_model_class", "new_vehicle_makes",
           "new_rto_list", "vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "pi_od_rate", "pi_tp_rate", "pi_tp_2", "pi_tp_3",
           "pi_tp_4", "pi_tp_5", "pi_net_rate", "pi_flat_amount", "pi_vli", "pi_type", "tariff_min", "tariff_max", "is_ncb", "is_cpa", "is_zd", "from_date",
           "to_date", "user_id", "veh_use", "add_tnc", "remarks", "po_type", "po_od_rate", "po_tp_rate", "po_net_rate", "po_flat_amount"]
RANGES = [("vehicle_age_min", "vehicle_age_max"), ("cc_min", "cc_max"), ("sc_min", "sc_max"), ("tariff_min", "tariff_max")]
RATE_PAIRS = [("pi_od_rate", "po_od_rate"), ("pi_tp_rate", "po_tp_rate"), ("pi_net_rate", "po_net_rate")]
ROUTED = {"od": "pi_od_rate", "tp": "pi_tp_rate", "net": "pi_net_rate"}
NOT_KEY = {"id", "remarks", "vehicle_age_min", "vehicle_age_max", "po_type", "po_od_rate", "po_tp_rate", "po_net_rate", "po_flat_amount", "pi_od_rate",
           "pi_tp_rate", "pi_tp_2", "pi_tp_3", "pi_tp_4", "pi_tp_5", "pi_net_rate", "pi_flat_amount", "pi_vli", "pi_type"}
SPLIT_COLUMNS = ["product", "sub_product", "policy_type", "fuel_type", "make_model_class"]
DISCOUNT = {"tariff_min", "tariff_max"}
NEW_MAPPING = "new changes found"
PO_CUT = 7.0
IRDA_BASE = 15.0


def number(value):
    try:
        return float(str(value).strip())
    except ValueError:
        return None


def expected_column(product, sub_product):
    """The playbook's routing table: which payin column holds the rate. None = the table does not name this sub_product."""
    s = sub_product.strip().upper()
    if s == "1+5":
        return "net"
    if s == "STP":
        return "tp"
    if s == "SAOD":
        return "od"
    if s in ("1+1", "1+3"):
        return "od" if " ".join(product.split()).lower() == "private car" else "net"
    return None


def irda_modifiers(path=os.path.join(HERE, "irda_modifiers.json")):
    """The explicit grid notes that change the IRDA base (the person's rules)."""
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)["modifiers"]


def irda_shape(row, od, modifiers):
    """None, or why a rate on OD against the routing table is an IRDA payout: the base of 15, or 15 less a note modifier."""
    if od == IRDA_BASE:
        return "the IRDA base"
    for m in modifiers:
        if (m["insurer"].lower() in row["insurance_company"].lower() and row["product"] == m["product"]
                and all(row.get(k, "") == v for k, v in m["when"].items()) and abs(od - (IRDA_BASE - m["less"])) < 1e-6):
            return "the IRDA base less a note modifier"
    return None


def master_names(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = wb.worksheets[0].iter_rows(values_only=True)
    header = [str(c or "").strip().upper() for c in next(rows)]
    if "MAKE MODEL NAME" not in header:
        sys.exit(f"{path}: no 'MAKE MODEL NAME' heading in its first row - is it the make / model master export?")
    at = header.index("MAKE MODEL NAME")
    names = {str(r[at]) for r in rows if len(r) > at and r[at] is not None}
    wb.close()
    return names


class Findings:
    def __init__(self):
        self.items = collections.OrderedDict()

    def add(self, level, check, example):
        entry = self.items.setdefault((level, check), [0, collections.Counter()])
        entry[0] += 1
        entry[1][example] += 1

    def rows(self):
        order = {"HARD": 0, "WARNING": 1, "INFO": 2}
        return sorted(((lvl, chk, n, "; ".join(f"{e} (x{c:,})" for e, c in ex.most_common(5))) for (lvl, chk), (n, ex) in self.items.items()),
                      key=lambda r: (order[r[0]], -r[2]))

    def hard(self):
        return any(level == "HARD" for level, _ in self.items)


def check_rows(rows, names, out, modifiers=()):
    """Every row on its own, then the groups (age bands, repeated keys)."""
    groups = collections.defaultdict(list)
    seen = collections.Counter()
    for r in rows:
        card = f"{r['product']} {r['sub_product']}"
        for lo, hi in RANGES:
            a, b = number(r[lo]), number(r[hi])
            if a is None or b is None or not a < b:
                out.add("HARD", f"{lo[:-4]} range: min is not below max", f"{card}: {r[lo] or 'blank'} to {r[hi] or 'blank'}")
        make = r["new_vehicle_makes"]
        tokens = [t.strip() for t in make.split(",") if t.strip()]
        if names is not None:
            if NEW_MAPPING in make.lower():
                out.add("HARD", "make group is the 'new mapping needs to be created' warning, not a name", card)
            elif not tokens:
                out.add("HARD", "make group is blank", card)
            elif make not in names:
                for t in tokens:
                    if t not in names:
                        out.add("HARD", "make group not verbatim in the make / model master", t)
        rates = {c: number(r[c]) or 0.0 for pair in RATE_PAIRS for c in pair}
        if any(v < 0 for v in rates.values()):
            out.add("HARD", "negative rate", card)
        for c in SPLIT_COLUMNS:
            v = r[c]
            if any(s in v for s in ("/", "&", ",")) or " and " in v.lower():
                out.add("WARNING", f"combined value in {c} (split it into separate rows)", v)
        filled = [k for k, c in ROUTED.items() if rates[c]]
        expected = expected_column(r["product"], r["sub_product"])
        if expected is None:
            out.add("WARNING", "sub_product the routing table does not name", r["sub_product"])
        elif filled and filled != [expected]:
            irda = irda_shape(r, rates["pi_od_rate"], modifiers) if filled == ["od"] else None
            if irda:
                out.add("INFO", f"rate on OD against the table, allowed: {irda}", card)
            else:
                shape = " + ".join(f"{k.upper()} {rates[ROUTED[k]]:g}" for k in filled)
                out.add("WARNING", "rate column differs from the routing table", f"{card}: {shape}, table says {expected.upper()}")
        for pi, po in RATE_PAIRS:
            if abs(rates[po] - max(rates[pi] - PO_CUT, 0.0)) > 1e-6:
                out.add("WARNING", f"{po} is not {pi} - {PO_CUT:g} (floor 0)", f"{card}: {rates[pi]:g} -> {rates[po]:g}")
        if r["sub_product"].strip().upper() == "STP" and (r["is_ncb"].strip().upper() != "NA" or r["is_zd"].strip().upper() != "NA"):
            out.add("WARNING", "STP row with is_ncb or is_zd other than NA", card)
        try:
            start, end = (datetime.datetime.strptime(r[c].strip(), "%d/%m/%Y") for c in ("from_date", "to_date"))
            if end < start:
                out.add("WARNING", "to_date before from_date", f"{r['from_date']} to {r['to_date']}")
        except ValueError:
            out.add("WARNING", "date not DD/MM/YYYY", f"{r['from_date']} / {r['to_date']}")
        if r["remarks"].find("Manual Review Required") >= 0:
            out.add("INFO", "rows flagged for manual review", card)
        base = tuple(r[c] for c in COLUMNS if c not in NOT_KEY)
        a, b = number(r["vehicle_age_min"]), number(r["vehicle_age_max"])
        if a is not None and b is not None:
            # ages are judged per segment: a discount band that differs by age is not a gap (Go Digit's caps)
            groups[tuple(r[c] for c in COLUMNS if c not in NOT_KEY and c not in DISCOUNT)].append((a, b, card, r["new_rto_list"]))
            seen[base + (a, b)] += 1
    for (key, count) in seen.items():
        if count > 1:
            out.add("WARNING", "the same card written more than once", f"{key[3]} {key[4]} (x{count})")
    for bands in groups.values():
        bands.sort()
        for (a1, b1, card, rto), (a2, b2, _, _) in zip(bands, bands[1:]):
            if (a1, b1) == (a2, b2):
                continue                                                     # reported as a repeated card
            if a2 < b1:
                out.add("WARNING", "age bands of one card overlap", f"{card} {rto}: {a1:g}-{b1:g} and {a2:g}-{b2:g}")
            elif a2 > b1:
                out.add("WARNING", "age bands of one card leave a gap", f"{card} {rto}: {a1:g}-{b1:g} then {a2:g}-{b2:g}")


def check_file(path, names):
    out = Findings()
    with open(path, encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        columns = reader.fieldnames or []
        if columns != COLUMNS:
            missing = [c for c in COLUMNS if c not in columns]
            extra = [c for c in columns if c not in COLUMNS]
            out.add("HARD", "the columns are not the 42-column upload contract",
                    f"missing {missing or 'none'}, extra {extra or 'none'}" + ("" if missing or extra else ", order differs"))
            return out, 0
        rows = list(reader)
    check_rows(rows, names, out, irda_modifiers())
    return out, len(rows)


def write_report(results, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "Findings"
    ws.append(["upload", "level", "check", "rows", "examples"])
    for name, findings in results:
        for row in findings.rows():
            ws.append([name, *row])
    for i, width in enumerate((28, 9, 62, 9, 110), 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Check upload CSVs against the playbook's pre-upload rules (read only).")
    ap.add_argument("uploads", nargs="+")
    ap.add_argument("--master", default=os.path.join(ROOT, "master", "make_model_master.xlsx"), help="make / model master export ('none' to skip the name check)")
    ap.add_argument("--report", help="also write the findings to this .xlsx (never inside output\\)")
    a = ap.parse_args(argv)
    if a.report:
        folder = os.path.normcase(os.path.realpath(os.path.join(ROOT, "output"))) + os.sep
        if os.path.normcase(os.path.realpath(a.report)).startswith(folder):
            ap.error("--report is inside output\\: that folder holds your uploads and is never written by this tool")
    names = None if a.master == "none" else master_names(a.master)
    if names is not None:
        print(f"make / model master: {len(names)} names, dated {datetime.datetime.fromtimestamp(os.path.getmtime(a.master)):%d %b %Y}")
    results = []
    for path in a.uploads:
        findings, count = check_file(path, names)
        results.append((os.path.basename(path), findings))
        print(f"\n{os.path.basename(path)}: {count:,} rows - " + ("HARD FAILURE" if findings.hard() else "no hard failure"))
        for level, check, n, examples in findings.rows():
            print(f"  {level:<7} {n:>7,}  {check}")
            if level != "INFO":
                print(f"           e.g. {examples[:230]}")
    if a.report:
        write_report(results, a.report)
        print(f"\nfindings -> {a.report}")
    return 2 if any(f.hard() for _, f in results) else 0


if __name__ == "__main__":
    sys.exit(main())
