"""The testing team's feedback loop: their corrected CSV against ours, every change checked against the raw grid,
YOUR decision on each group of changes, and only what you approve is kept. No model, nothing written under output\\.

    loop.py review --corrected <theirs.csv> --generated <ours.csv> --grid <grid.xlsx> --out <folder> [--capture <folder>] [--insurer shriram]
    (fill the DECISION column of <folder>\\corrections.xlsx: approve, slip or later)
    loop.py apply  --review <folder>\\corrections.xlsx [--by <name>] [--dry-run]
    loop.py replay --insurer <x> --upload <new upload.csv> --out <new file.csv>
    loop.py verify [--insurer <x>] [--run]

--capture is a tools\\edge_cases\\capture.py folder of the SAME upload: it traces each row to its grid row (converters that
keep it). Without it the grid is searched by the row's labels."""
import argparse
import collections
import csv
import datetime
import hashlib
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
for folder in ("insurer_review", "preflight", "edge_cases"):
    sys.path.insert(0, os.path.join(ROOT, "tools", folder))
sys.path.insert(0, HERE)
import gridcheck as gc  # noqa: E402
import preflight_check as pf  # noqa: E402
import review_lib  # noqa: E402
import store  # noqa: E402
from capture import inside, sha256  # noqa: E402
from triage import INSURERS, insurer_of  # noqa: E402

DECISIONS = ("approve", "slip", "later")
SHEET_COLUMNS = ["id", "rows", "what changed", "grid check", "why", "evidence (first row)", "playbook", "earlier decision?", "what an approval keeps",
                 "DECISION", "your note"]
ROW_LIMIT = 5000
SUBSET_ONLY = ("age bands", "the same card", "rows flagged", "date not")      # meaningless on a few rows, or the portal's own date format
VALID_NAME = "valid name, their choice"


def refuse_output(path, what):
    if inside(path, os.path.join(ROOT, "output")):
        sys.exit(f"STOPPED - {what} is inside output\\: that folder holds your uploads and is never written by this tool")


def load_capture(folder, generated):
    """({data row: [grid row ids]}, {grid row id: its cells}) of a capture of the SAME upload, else (None, None)."""
    if not folder:
        return None, None
    with open(os.path.join(folder, "records.json"), encoding="utf-8") as fh:
        record = json.load(fh)
    grid = record.get("grid_rows")
    if not grid:
        print("capture: this converter keeps no grid row: searching the grid by labels")
        return None, None
    captured = review_lib.read_csv(os.path.join(folder, "upload.csv"))
    if list(captured.columns) != list(generated.columns) or len(captured) != len(generated) or not (captured.drop(columns=["id", "remarks"], errors="ignore")
            .reset_index(drop=True).equals(generated.drop(columns=["id", "remarks"], errors="ignore").reset_index(drop=True))):
        print("WARNING: the capture is of another upload than the one given: searching the grid by labels")
        return None, None
    return {i: found for i, (found, _) in enumerate(grid["positions"])}, record.get("grid_content", {})


def which_script(a, profile):
    """the converter that made our upload: said, or recorded by the capture, or the insurer's only one"""
    scripts = [s["file"] for s in profile["scripts"]]
    named = a.script
    if not named and a.capture:
        with open(os.path.join(a.capture, "records.json"), encoding="utf-8") as fh:
            named = json.load(fh).get("script")
    if not named and len(scripts) == 1:
        named = scripts[0]
    if named not in scripts:
        sys.exit(f"STOPPED - say which converter made our upload: --script, one of {', '.join(scripts)}")
    return named


def playbook(ours, theirs, makes):
    """findings their rows have that ours do not (hard first)"""
    def found(rows):
        out = pf.Findings()
        pf.check_rows(rows, makes, out, pf.irda_modifiers())
        return {(level, check) for level, check, _, _ in out.rows() if level != "INFO" and not any(w in check for w in SUBSET_ONLY)}
    new = sorted(found(theirs) - found(ours), key=lambda x: x[0] != "HARD")
    return "; ".join(f"{level}: {check}" for level, check in new)


def overall(verdicts):
    got = set(verdicts)
    if got & {gc.BREAKS, gc.NOT_MASTER}:
        return "breaks a rule"
    if got <= {gc.SUPPORTS, gc.NOT_GRID} and gc.SUPPORTS in got:
        return "supported"
    if got <= {gc.SUPPORTS, gc.MASTER, gc.NOT_GRID} and gc.MASTER in got:
        return VALID_NAME
    if got == {gc.OURS}:
        return "likely a tester slip"
    if got == {gc.NOT_GRID}:
        return gc.NOT_GRID
    return "check"


def judge_row(item, card, ours_card, evidence, masters, names_in_use):
    if item["kind"] == "only_generated":
        return gc.UNSURE, "the tester removed this card: the playbook keeps declined cards as 0% rows, so confirm"
    if item["kind"] == "only_verified":
        rates = [x for x in (gc.as_number(card.get(c, "")) for c in ("pi_od_rate", "pi_tp_rate", "pi_net_rate")) if x]
        if rates and evidence.source == "traced grid row" and all(gc.has(evidence.numbers, x) for x in rates):
            return gc.SUPPORTS, "the tester added this card and its rate is written there"
        if rates and all(gc.has(evidence.numbers, x) for x in rates):
            return gc.UNSURE, "the tester added this card; its rate is written in rows with these labels: check"
        return gc.UNSURE, "the tester added this card; its rate is not written in the evidence"
    return gc.judge(item["column"], str(item["generated_value"]), str(item["verified_value"]), card, evidence, masters, names_in_use)


def review(a):
    refuse_output(a.out, "--out")
    generated, verified = review_lib.read_csv(a.generated), review_lib.read_csv(a.corrected)
    for name, frame in (("generated", generated), ("corrected", verified)):
        if list(frame.columns) != pf.COLUMNS:
            sys.exit(f"STOPPED - the {name} file is not a 42-column upload")
    insurer = a.insurer or insurer_of(a.corrected if any(x in os.path.basename(a.corrected).lower() for x in INSURERS) else verified["insurance_company"].iloc[0])
    rep = review_lib.diff(generated, verified)
    profile = review_lib.load_profile(insurer)
    review_lib.decision_hits(rep, profile)
    script = which_script(a, profile)
    made = None
    if a.capture:
        with open(os.path.join(a.capture, "records.json"), encoding="utf-8") as fh:
            record = json.load(fh)
        if record.get("options") is not None:
            made = {"options": record["options"], "answers": record.get("answers", [])}
    trace, contents = load_capture(a.capture, generated)
    grid = gc.Grid(a.grid)
    masters = gc.Masters(a.master)
    gen_rows, ver_rows = generated.to_dict("records"), verified.to_dict("records")
    names_in_use = {t.strip() for v in generated["new_rto_list"].unique() for t in v.split(",") if t.strip()}
    grouped = collections.defaultdict(list)
    for r in rep["rows"]:
        grouped[r["cluster"]].append(r)
    cache, clusters = {}, []
    for meta in rep["clusters"]:
        items, ours, theirs = [], [], []
        for r in grouped[meta["id"]]:
            g = int(r["generated_line"]) - 2 if r["generated_line"] != "" else None
            v = int(r["verified_line"]) - 2 if r["verified_line"] != "" else None
            ours_card = gen_rows[g] if g is not None else None
            card = ver_rows[v] if v is not None else ours_card
            key = ("g", g) if g is not None else ("v", v)
            if key not in cache:
                cache[key] = gc.evidence_for(card, trace.get(g) if trace and g is not None else None, contents, grid)
            evidence = cache[key]
            verdict, why = judge_row(r, card, ours_card, evidence, masters, names_in_use)
            keep_card = {c: card.get(c, "") for c in pf.COLUMNS if c != "remarks"}
            items.append({"kind": r["kind"], "column": r["column"], "ours": str(r["generated_value"]), "theirs": str(r["verified_value"]), "card": keep_card,
                          "ours_card": {c: ours_card.get(c, "") for c in pf.COLUMNS if c != "remarks"} if ours_card else None,
                          "verdict": verdict, "why": why, "evidence": evidence.snippet(), "evidence_source": evidence.source})
            if ours_card is not None:
                ours.append(ours_card)
            if v is not None:
                theirs.append(ver_rows[v])
        hits = meta.get("decision_hits") or []
        cluster = {"id": meta["id"], "kind": meta["kind"], "column": meta["column"], "label": meta["label"], "count": meta["count"], "rows": items,
                   "verdict": overall([i["verdict"] for i in items]), "playbook": playbook(ours, theirs, masters.makes),
                   "decision": review_lib.hit_line(hits[0]) if hits else ""}
        rule, why = store.rule_from(cluster, masters)
        cluster["keeps"] = "a rename rule + memory + test" if rule else f"memory + a test that waits: {why}"
        clusters.append(cluster)
    dates = collections.Counter((r["from_date"], r["to_date"]) for r in ver_rows)
    (from_date, to_date), _ = dates.most_common(1)[0] if dates else (("", ""), 0)
    ident = hashlib.sha1("|".join(sha256(p) for p in (a.grid, a.generated, a.corrected)).encode()).hexdigest()[:10]
    data = {"id": ident, "insurer": insurer, "script": script, "run": made, "grid": os.path.abspath(a.grid), "grid_sha256": sha256(a.grid), "generated": os.path.abspath(a.generated),
            "corrected": os.path.abspath(a.corrected), "from_date": from_date, "to_date": to_date, "summary": rep["summary"], "clusters": clusters,
            "traced": trace is not None}
    os.makedirs(a.out, exist_ok=True)
    with open(os.path.join(a.out, "review.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, default=str)
    sheet = os.path.join(a.out, "corrections.xlsx")
    write_sheet(data, sheet)
    s = rep["summary"]
    print(f"{insurer}: ours {s['generated_rows']:,} rows, theirs {s['verified_rows']:,}: {s['identical_rows']:,} identical, {len(clusters)} group(s) of changes")
    print(f"grid evidence: {'traced grid rows' if trace is not None else 'label search'}")
    for verdict, n in collections.Counter(c["verdict"] for c in clusters).most_common():
        rows = sum(c["count"] for c in clusters if c["verdict"] == verdict)
        print(f"  {verdict:<22} {n:>4} group(s) {rows:>7,} change(s)")
    print(f"decide in {sheet}")
    return data


def write_sheet(data, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    how = wb.active
    how.title = "How to decide"
    for line in ("Each row of 'Corrections' is one group of changes the testing team made to our upload.",
                 "Choose in DECISION: approve (it is right: keep it), slip (the tester's mistake: remember it, keep no rule), later (or leave blank: nothing happens).",
                 "'grid check' compares with the raw grid. 'breaks a rule' can be approved only with your note saying why; it never makes a rule.",
                 "Then run: loop.py apply --review <this file>. A rename of a name or text becomes a rule; anything else waits for a converter change, shown to you first.",
                 "Rates are never stored as rules: they are only ever read from the grid."):
        how.append([line])
    how.column_dimensions["A"].width = 150
    ws = wb.create_sheet("Corrections")
    ws.append(SHEET_COLUMNS)
    order = {"breaks a rule": 0, "likely a tester slip": 1, "check": 2, VALID_NAME: 3, "supported": 4, gc.NOT_GRID: 5}
    for c in sorted(data["clusters"], key=lambda c: (order.get(c["verdict"], 6), -c["count"])):
        whys = collections.Counter(i["why"] for i in c["rows"])
        ws.append([c["id"], c["count"], c["label"], c["verdict"], "; ".join(w for w, _ in whys.most_common(2)), c["rows"][0]["evidence"] if c["rows"] else "",
                   c["playbook"], c["decision"], c["keeps"], "", ""])
    pick = ws.cell(1, SHEET_COLUMNS.index("DECISION") + 1).column_letter
    choice = DataValidation(type="list", formula1=f'"{",".join(DECISIONS)}"', allow_blank=True)
    ws.add_data_validation(choice)
    if ws.max_row > 1:
        choice.add(f"{pick}2:{pick}{ws.max_row}")
    rows = wb.create_sheet("Rows")
    rows.append(["id", "kind", "column", "ours", "theirs", "product", "sub_product", "new_rto_list", "new_vehicle_makes", "ages", "grid check", "why", "evidence"])
    n = 0
    for c in data["clusters"]:
        for i in c["rows"]:
            if n >= ROW_LIMIT:
                break
            card = i["card"]
            rows.append([c["id"], i["kind"], i["column"], i["ours"], i["theirs"], card["product"], card["sub_product"], card["new_rto_list"], card["new_vehicle_makes"],
                         f"{card['vehicle_age_min']}-{card['vehicle_age_max']}", i["verdict"], i["why"], i["evidence"]])
            n += 1
    if sum(c["count"] for c in data["clusters"]) > n:
        rows.append([f"(first {n:,} rows shown; review.json holds all)"])
    widths = {"Corrections": (10, 7, 60, 22, 50, 60, 36, 44, 40, 11, 30), "Rows": (10, 14, 18, 24, 24, 12, 11, 30, 30, 10, 18, 44, 70)}
    for name, sizes in widths.items():
        sheet = wb[name]
        for k, width in enumerate(sizes, 1):
            sheet.column_dimensions[sheet.cell(1, k).column_letter].width = width
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        sheet.freeze_panes = "A2"
    for cell in ws[pick]:
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
    wb.active = 1
    wb.save(path)


def read_decisions(path):
    """{cluster id: (decision, note)} from the Corrections sheet; stops on a decision it does not know."""
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True, data_only=True)["Corrections"]
    rows = list(ws.iter_rows(values_only=True))
    head = [str(c) for c in rows[0]]
    at_id, at_choice, at_note = head.index("id"), head.index("DECISION"), head.index("your note")
    out, unknown = {}, []
    for r in rows[1:]:
        if not r or r[at_id] in (None, ""):
            continue
        choice = str(r[at_choice] or "").strip().lower()
        if choice and choice not in DECISIONS:
            unknown.append(f"{r[at_id]}: '{r[at_choice]}'")
            continue
        if choice and choice != "later":
            out[str(r[at_id])] = (choice, str(r[at_note] or "").strip())
    if unknown:
        sys.exit(f"STOPPED - DECISION must be {', '.join(DECISIONS)} or blank; nothing was applied. Unknown: {'; '.join(unknown[:5])}")
    return out


def apply(a):
    refuse_output(a.store, "--store")
    decisions = read_decisions(a.review)
    with open(os.path.join(os.path.dirname(os.path.abspath(a.review)), "review.json"), encoding="utf-8") as fh:
        data = json.load(fh)
    clusters = {c["id"]: c for c in data["clusters"]}
    strange = sorted(set(decisions) - set(clusters))
    if strange:
        sys.exit(f"STOPPED - the sheet names groups this review does not have: {strange[:5]}; nothing was applied")
    unexplained = [i for i, (d, note) in decisions.items() if d == "approve" and clusters[i]["verdict"] == "breaks a rule" and not note]
    if unexplained:
        sys.exit(f"STOPPED - approving a change that breaks a rule needs your note saying why ({', '.join(unexplained[:5])}); nothing was applied")
    if not decisions:
        print("no decision in the sheet: nothing to keep")
        return 0
    masters = gc.Masters(a.master)
    today = f"{datetime.date.today():%d %b %Y}"
    for cid, (decision, note) in decisions.items():
        cluster = clusters[cid]
        if a.dry_run:
            rule, why = store.rule_from(cluster, masters)
            print(f"[dry run] {cid} {decision}: {cluster['label']} -> " + ("slip memory" if decision == "slip" else "rule + memory + test" if rule else f"memory + waiting test ({why})"))
        else:
            print(f"{cid} {decision}: {cluster['label']} -> {store.keep(data, cluster, decision, note, a.by, masters, today, a.store)}")
    print(f"{len(decisions)} decision(s) " + ("checked (nothing written)" if a.dry_run else f"kept under {a.store}"))
    return 0


def replay(a):
    refuse_output(a.out, "--out")
    if os.path.exists(a.out) or os.path.normcase(os.path.abspath(a.out)) == os.path.normcase(os.path.abspath(a.upload)):
        sys.exit("STOPPED - --out must be a new file: an existing upload is never overwritten")
    with open(a.upload, encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        columns, rows = reader.fieldnames, list(reader)
    rules = store.load_rules(a.insurer, a.store)
    done = store.replay(rows, rules, gc.Masters(a.master))
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, columns, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    for rule_id, n, why in done:
        print(f"  {rule_id}: {n:,} row(s)" + (f" - {why}" if why else ""))
    print(f"{len(rules)} rule(s), {sum(n for _, n, _ in done):,} row change(s) -> {a.out}")
    return 0


def card_holds(card, rows, key_columns):
    """Does a rebuilt upload give the tester's card? (None = yes; else why not)"""
    after, before, column = card["after"], card["before"], card["column"]
    if card["kind"] == "only_generated":
        match = [r for r in rows if all(r.get(c) == before.get(c) for c in key_columns)]
        return None if not match else "the removed card is still written"
    keys = [c for c in key_columns if c != column]
    match = [r for r in rows if all(r.get(c) == after.get(c) for c in keys)]
    if not match:
        return "no card with the same key"
    wanted = ("pi_od_rate", "pi_tp_rate", "pi_net_rate") if card["kind"] == "only_verified" else (column,)
    return None if any(all(gc.as_number(r.get(c)) == gc.as_number(after.get(c)) if gc.as_number(after.get(c)) is not None else r.get(c) == after.get(c) for c in wanted) for r in match) else "another value"


def rebuild(case, folder):
    """The case's upload made again: the way the reviewed upload was made (a capture records it), else the review profile's
    tested way. The exported masters in master\\ are used, as in the regression cases: never the portal's live master."""
    out = os.path.join(folder, case["id"] + ".csv")
    env = dict(os.environ, PYTHONIOENCODING="utf-8", GRID_LEARNED_READINGS="off", GRID_MASTER_SOURCE="excel")
    run, stdin = case.get("run"), ""
    if run:
        options = list(run["options"])
        for i, option in enumerate(options[:-1]):
            if option == "--grid" and not os.path.isfile(os.path.join(ROOT, options[i + 1])):
                options[i + 1] = case["grid"]
        cmd = [sys.executable, "-I", case["script"], *options, "--out", out]
        stdin = "\n".join(run.get("answers", [])) + "\n"
    else:
        cmd = [sys.executable, "-I", os.path.join(ROOT, "tools", "insurer_review", "review_tool.py"), "rebuild", "--insurer", case["insurer"], "--input", f"grid={case['grid']}",
               "--out", out, "--script", case["script"], "--env", "GRID_MASTER_SOURCE=excel"]
        if case.get("from_date") and case.get("to_date"):
            cmd += ["--from-date", case["from_date"], "--to-date", case["to_date"]]
    p = subprocess.run(cmd, cwd=ROOT, env=env, input=stdin, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=1800)
    if not os.path.exists(out):
        return None, (p.stdout + p.stderr)[-300:]
    with open(out, encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh)), ""


def verify(a):
    masters = gc.Masters(a.master)
    base = os.path.join(a.store, "cases")
    insurers = [a.insurer] if a.insurer else sorted(os.listdir(base)) if os.path.isdir(base) else []
    failed = checked = waiting = 0
    keys = review_lib.shared().KEY_COLUMNS
    with tempfile.TemporaryDirectory(prefix="feedback-verify-") as tmp:
        for insurer in insurers:
            folder = os.path.join(base, insurer)
            for name in sorted(os.listdir(folder)) if os.path.isdir(folder) else []:
                with open(os.path.join(folder, name), encoding="utf-8") as fh:
                    case = json.load(fh)
                checked += 1
                if case["kind"] == "rename":
                    rows = [dict(c["before"]) for c in case["cards"] if c["before"]]
                    store.replay(rows, store.load_rules(insurer, a.store), masters)
                    wrong = [r for r, c in zip(rows, (c for c in case["cards"] if c["before"])) if r.get(c["column"]) != c["theirs"]]
                    state = "holds" if not wrong else f"{len(wrong)} card(s) not renamed"
                elif not a.run:
                    waiting += 1
                    print(f"  waits   {case['id']}: {case['what']} (a converter rule; --run checks it)")
                    continue
                else:
                    if not os.path.isfile(case["grid"]):
                        state = f"grid not found: {case['grid']}"
                    else:
                        rows, error = rebuild(case, tmp)
                        if rows is None:
                            state = f"the converter did not run: {error}"
                        else:
                            wrong = [why for why in (card_holds(c, rows, keys) for c in case["cards"]) if why]
                            state = "holds" if not wrong else f"{len(wrong)} of {len(case['cards'])} card(s) differ ({collections.Counter(wrong).most_common(1)[0][0]})"
                if state == "holds":
                    print(f"  holds   {case['id']}: {case['what']}")
                elif case.get("enforce"):
                    failed += 1
                    print(f"  FAILS   {case['id']}: {case['what']} - {state}")
                else:
                    waiting += 1
                    print(f"  waits   {case['id']}: {case['what']} - {state}")
    print(f"{checked} case(s): {failed} failing, {waiting} waiting for a converter rule")
    return 1 if failed else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="The testing team's feedback loop.")
    sub = ap.add_subparsers(dest="command", required=True)
    p = sub.add_parser("review")
    p.add_argument("--corrected", required=True), p.add_argument("--generated", required=True), p.add_argument("--grid", required=True), p.add_argument("--out", required=True)
    p.add_argument("--capture"), p.add_argument("--insurer", choices=INSURERS), p.add_argument("--script"), p.add_argument("--master")
    p = sub.add_parser("apply")
    p.add_argument("--review", required=True), p.add_argument("--by", default="the user"), p.add_argument("--dry-run", action="store_true")
    p.add_argument("--store", default=store.STORE), p.add_argument("--master")
    p = sub.add_parser("replay")
    p.add_argument("--insurer", required=True, choices=INSURERS), p.add_argument("--upload", required=True), p.add_argument("--out", required=True)
    p.add_argument("--store", default=store.STORE), p.add_argument("--master")
    p = sub.add_parser("verify")
    p.add_argument("--insurer", choices=INSURERS), p.add_argument("--run", action="store_true"), p.add_argument("--store", default=store.STORE), p.add_argument("--master")
    a = ap.parse_args(argv)
    result = {"review": review, "apply": apply, "replay": replay, "verify": verify}[a.command](a)
    return 0 if a.command == "review" else result


if __name__ == "__main__":
    sys.exit(main())
