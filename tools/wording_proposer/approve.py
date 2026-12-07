"""The approval command of the learned CD1 readings (phase D of the user's local-model plan, 25 Nov 2026).  The PERSON decides, the rules propose, the converter's own checks verify.  No model, no network.

When the Go Digit script cannot read a CD1 text it flags the rows and lists the text in the sheet 'CD1 unread' of its review workbook.  This command works through that list, one PATTERN at a time
(a pattern = the wording with its numbers blanked; every wording of the pattern gets the same decision, each with its own numbers):

    python tools/wording_proposer/approve.py review <review workbook .xlsx | wordings .txt>      the rules propose a reading, you answer, an approved reading becomes a rule
    python tools/wording_proposer/approve.py review <source> --dry-run                           show every proposal with its code; ask nothing, write nothing (a shadow run)
    python tools/wording_proposer/approve.py apply  <source> --approve CODE ... --reject CODE ... apply decisions a person has already made (in a chat: the agent shows the dry run, the
                                                                                                person names the codes, the agent runs this with exactly those codes - nothing else)
    python tools/wording_proposer/approve.py list                                                the rules of the file in plain words, each re-checked by the converter's own check
    python tools/wording_proposer/approve.py remove <rule id>                                    take a rule back out (the wordings of its pattern are flagged again)
    python tools/wording_proposer/approve.py proposals <file.jsonl>                              show what the triage proposed, for ANY insurer; it approves nothing and writes nothing

`--text "wording"` (repeatable) can replace or add to the source.  `--rules PATH` names another rules file (default: rules/learned_readings.json beside the Go Digit script, which is where the
script looks); `--again` also asks about readings rejected earlier; `--by NAME` is written into the rule as the approver (default 'person').

What it guarantees:
  * nothing is saved without an explicit answer: Enter means 'not now', end of input means quit, and a dry run writes nothing;
  * a reading is offered only when it passes the four checks of the script (cd1_prove) - with this row's payout cells when the review workbook has them - and when it is the ONLY reading the checks accept,
    or one of several the person must choose between (two readings that both pass are never decided by a program).  A reading is a GROUPING of the age phrases: two groupings that give the same limits for
    the wording at hand only because two of its numbers are equal are still two readings (a rule is for the whole pattern), and the person is told why they are asked;
  * after a rule is written the converter's own loader (cd1_rules / cd1_learned_slots) must read the wording back to exactly what was shown; if it does not, the file is put back byte for byte;
  * the rules file is canonical (one rule per line, written atomically); every approval, rejection and removal is appended to rules/learned_readings.history.jsonl, so a rule id is never used twice and a
    reading rejected once is not offered again; a rule never exists without its history line (if the line cannot be written the rule is taken back);
  * a rules file that is not what this tool writes, a file it cannot write, a text file that is not UTF-8 and a wording of more than 100 pieces are messages ('STOPPED - ...', exit code 2), never a traceback and never half a change.

Nothing here changes the Go Digit script: a conversion run reads the rules file by itself and lists what the rules read in the sheet 'CD1 learned readings'."""
import argparse
import datetime
import hashlib
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import baseline_cd1  # noqa: E402
import common  # noqa: E402
import rules_store  # noqa: E402

SHEET = "CD1 unread"
HISTORY_SUFFIX = ".history.jsonl"
CODE_LEN = 8
TOOL = "tools/wording_proposer/approve.py"
WORKBOOKS = (".xlsx", ".xlsm")
DECISION_KINDS = ("read", "ambiguous")


class Stop(Exception):
    """a problem the person must know about: main prints 'STOPPED - <message>' and exits with 2"""


def today():
    return datetime.date.today().isoformat()


# ---------------------------------------------------------------- the sources
def norm_label(s):
    return re.sub(r"[\s_]+", " ", str(s)).strip().lower()


def read_workbook(path):
    """a review workbook -> ([entry], note): the entries of its sheet 'CD1 unread' (found by the sheet's name, its columns by their headers, never by position); no such sheet = nothing was left unread"""
    import pandas as pd
    try:
        book = pd.ExcelFile(path)
    except Exception as e:                      # a damaged file raises BadZipFile, ValueError or OSError depending on the library: whatever it is, it is a message and not a traceback
        raise Stop(f"{path} cannot be opened as a workbook ({type(e).__name__}: {e})")
    names = {norm_label(n): n for n in book.sheet_names}
    if norm_label(SHEET) not in names:
        return [], f"the workbook has no sheet '{SHEET}' (it has: {', '.join(book.sheet_names)}): the converter left no CD1 wording unread"
    frame = pd.read_excel(book, sheet_name=names[norm_label(SHEET)], dtype=str, keep_default_na=False).fillna("")      # keep_default_na=False: a cell that says 'NA' or 'None' is a text, not an empty cell
    cols = {norm_label(c): c for c in frame.columns}
    if "text" not in cols:
        raise Stop(f"the sheet '{SHEET}' has no column headed 'text' (its headers: {', '.join(map(str, frame.columns))})")
    out = []
    for _, row in frame.iterrows():
        raw = str(row[cols["text"]]).strip()
        if not raw:
            continue
        rows = str(row[cols["grid rows"]]).strip() if "grid rows" in cols else ""
        out.append(dict(raw=raw, grid_rows=int(float(rows)) if re.fullmatch(r"\d+(?:\.0+)?", rows) else None, cells_text=str(row[cols["payout cells"]]) if "payout cells" in cols else ""))
    return out, ""


def read_textfile(path):
    """a text file, one wording per line; blank lines and lines starting with # are ignored"""
    try:
        with open(path, encoding="utf-8-sig") as fh:
            text = fh.read()
    except UnicodeDecodeError as e:
        raise Stop(f"{path} is not UTF-8 text ({e.reason}, byte {e.start}); save it as UTF-8 (Notepad: File > Save As > Encoding: UTF-8) and run it again")
    except OSError as e:
        raise Stop(f"{path} cannot be read ({e})")
    lines = text.split("\n")                      # not splitlines(): that also cuts a wording at a form feed or a line separator inside it
    return [dict(raw=ln.strip(), grid_rows=None, cells_text="") for ln in lines if ln.strip() and not ln.lstrip().startswith("#")], ""


def read_source(source, texts):
    """-> (entries, notes) from a review workbook / a text file and the --text wordings"""
    entries, notes = [], []
    if source:
        if not os.path.exists(source):
            raise Stop(f"{source} does not exist")
        ext = os.path.splitext(source)[1].lower()
        if ext in WORKBOOKS:
            got, note = read_workbook(source)
        elif ext == ".txt":
            got, note = read_textfile(source)
        else:
            raise Stop(f"{source}: the source must be a review workbook (.xlsx) or a text file (.txt) with one wording per line")
        entries += got
        if note:
            notes.append(note)
    entries += [dict(raw=x.strip(), grid_rows=None, cells_text="") for x in texts if x.strip()]
    if not source and not texts:
        raise Stop("name a source: a review workbook (.xlsx), a text file (.txt) or --text \"wording\"")
    return entries, notes


def split_cells(cells_text):
    """the sheet writes the row's eight payout cells as one text joined with ' | ' -> the list of eight, or None when it does not split into exactly eight"""
    parts = [p.strip() for p in str(cells_text).split(" | ")] if str(cells_text).strip() else []
    return parts if len(parts) == 8 else None


def prepare(gd, entry):
    """an entry -> the item the rest works on: the text exactly as the script hands it to the grammar (cd1_slots strips the 'TATA age 0 - ...' clause and normalises the dashes first), its shape and cells"""
    t = gd.norm(entry["raw"]).replace("–", "-").replace("—", "-")
    m = gd.TATA_CLAUSE_RX.search(t)
    if m:
        t = t[:m.start()].strip()
    return dict(entry, text=t, cells=split_cells(entry["cells_text"]), shape=gd.cd1_shape(t))


# ---------------------------------------------------------------- the history (append-only)
def history_path(rules_path):
    return os.path.splitext(rules_path)[0] + HISTORY_SUFFIX


def read_history(rules_path):
    path = history_path(rules_path)
    if not os.path.exists(path):
        return []
    out = []
    try:
        with open(path, encoding="utf-8") as fh:
            lines = fh.read().split("\n")
    except (OSError, UnicodeError) as e:
        raise Stop(f"the history file {path} cannot be read ({e})")
    for n, line in enumerate(lines, 1):
        if line.strip():
            try:
                event = json.loads(line)
            except ValueError:
                event = None
            if not isinstance(event, dict):
                raise Stop(f"{path}, line {n}, is not a JSON object: the history is append-only and is never edited by hand")
            out.append(event)
    return out


def append_history(rules_path, event):
    path = history_path(rules_path)
    try:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        with open(path, "a", encoding="utf-8", newline="\n") as fh:
            fh.write(json.dumps(event, sort_keys=True, ensure_ascii=False, separators=(",", ":")) + "\n")
    except OSError as e:
        raise Stop(f"the history file {path} cannot be written ({e})")


def load_rules(rules_path):
    """the rules document, or a Stop that names the file and says what is wrong with it (the file is never touched or 'repaired' here)"""
    try:
        return rules_store.load(rules_path)
    except (ValueError, OSError) as e:
        raise Stop(f"the rules file {rules_path} cannot be used ({e}); it is not touched")


def rejected_codes(history):
    """readings a person turned down - by rejecting them, or by removing the rule they had become"""
    return {e["code"] for e in history if e.get("event") in ("rejected", "removed") and e.get("code")}


# ---------------------------------------------------------------- readings and how they are told
def reading_code(shape, proposal):
    """a short stable name of ONE reading of ONE pattern: it depends on the pattern and the token spans, never on the numbers, so a reading rejected this month is the same reading next month"""
    body = json.dumps([shape, proposal], sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(body.encode("utf-8")).hexdigest()[:CODE_LEN]


def readings_for(gd, item):
    """every different reading the four checks accept for the item (with its payout cells when it has them), the way a RULE would apply it to the whole pattern -> ([reading], why not).
    Two proposals that group the age phrases differently are two readings even when this wording's numbers make their limits equal (baseline_cd1.all_structures)"""
    structures, why, _ = baseline_cd1.all_structures(gd, item["text"], item["cells"])
    return [dict(code=reading_code(item["shape"], s["proposal"]), proposal=s["proposal"], slots=s["slots"], show=s["show"]) for s in structures], why


def piece(t, toks, span):
    return t[toks[span[0]][0]:toks[span[1] - 1][1]]


def explain(gd, item, reading):
    """a reading in plain words: the groups (which age phrases go with which limit), then the limit for each vehicle age"""
    t, toks = gd.cd1_tokens(item["text"])
    lines = []
    for n, g in enumerate(reading["proposal"]["groups"], 1):
        ages = " + ".join(f'"{piece(t, toks, a)}"' for a in g["ages"])
        lines.append(f'group {n}: ages {ages}  ->  limit "{piece(t, toks, g["cap"])}"')
    lines.append("so the limit for each vehicle age is:  " + by_age(gd, reading["slots"]))
    return lines


def by_age(gd, slots):
    return " | ".join(f"{label} {gd.cd1_show(s)}" for (label, _, _), s in zip(gd.AGES, slots))


# ---------------------------------------------------------------- deciding what each wording needs
def classify(gd, item, rules_by_shape, rejected, again):
    """what this wording needs -> dict(kind, ...).  kind: grammar (the script reads it itself), covered (a rule reads it), rule_fails / rule_broken (a rule has the pattern but cannot be used for it),
    refused (the rules cannot read it either), rejected (every reading was turned down earlier), read (one reading to approve), ambiguous (several readings: the person chooses)"""
    t, cells = item["text"], item["cells"]
    if not t:
        return dict(kind="refused", why="the wording is empty")
    if gd.slot_of(t) or gd.cd1_read(t, cells) is not None:
        return dict(kind="grammar", why="the Go Digit script reads this wording itself (the review workbook may be older than the script)")
    rule = rules_by_shape.get(item["shape"])
    if rule is not None:
        problem = gd.cd1_rule_problem(rule)
        if problem:
            return dict(kind="rule_broken", rule=rule["id"], why=f"{problem} - remove the rule first (approve.py remove {rule['id']})")
        slots, why = gd.cd1_prove(t, rule["proposal"], cells)
        if slots is not None:
            return dict(kind="covered", rule=rule["id"], slots=slots)
        return dict(kind="rule_fails", rule=rule["id"], why=f"rule {rule['id']} has this pattern but its phrases do not pass the checks for this wording ({why})")
    readings, why = readings_for(gd, item)
    if not readings:
        return dict(kind="refused", why=why)
    live = [r for r in readings if again or r["code"] not in rejected]
    if not live:
        return dict(kind="rejected", why="every reading of this pattern was rejected earlier (--again offers them again)", readings=readings)
    return dict(kind="ambiguous" if len(live) > 1 else "read", readings=live, turned_down=len(readings) - len(live))


def plan(gd, items, rules_path, again):
    """-> (groups needing a decision, the others as (item, result)); a group = one pattern: its items, the representative (most grid rows) and the readings offered for it"""
    doc = load_rules(rules_path)
    by_shape = {r["shape"]: r for r in doc["rules"] if isinstance(r.get("shape"), str)}          # a hand-edited rule without a pattern matches nothing (list shows it as a PROBLEM)
    rejected = rejected_codes(read_history(rules_path))
    seen, groups, others = {}, {}, []
    for item in items:
        if item["text"] in seen:                                              # the same text for the grammar (e.g. with and without a TATA clause): one wording, its grid rows added
            first = seen[item["text"]]
            if item["grid_rows"] is not None:
                first["grid_rows"] = (first["grid_rows"] or 0) + item["grid_rows"]
            continue
        seen[item["text"]] = item
        res = classify(gd, item, by_shape, rejected, again)
        if res["kind"] in DECISION_KINDS:
            groups.setdefault(item["shape"], []).append((item, res))
        else:
            others.append((item, res))
    out = []
    for shape, pairs in groups.items():
        pairs.sort(key=lambda p: (-(p[0]["grid_rows"] or 0), p[0]["text"]))
        rep, res = pairs[0]
        out.append(dict(shape=shape, items=[p[0] for p in pairs], rep=rep, readings=res["readings"], turned_down=res["turned_down"], kind=res["kind"]))
    out.sort(key=lambda g: (-sum(i["grid_rows"] or 0 for i in g["items"]), g["rep"]["text"]))
    return out, others


def show_group(gd, out, n, total, grp, dry_run):
    rep, items = grp["rep"], grp["items"]
    rows = sum(i["grid_rows"] or 0 for i in items)
    out("-" * 78)
    out(f"[{n} of {total}]  {len(items)} wording{'s' if len(items) != 1 else ''} of this pattern" + (f", on {rows} grid rows" if rows else ""))
    out(f"  The wording:   {rep['raw']}")
    if rep["text"] != rep["raw"]:
        out(f"  As the grammar sees it:  {rep['text']}")
    out(f"  The pattern:   {rep['shape']}")
    for other in [i["raw"] for i in items if i is not rep][:5]:
        out(f"  Also:          {other}")
    if len(items) > 6:
        out(f"                 ... and {len(items) - 6} more")
    readings = grp["readings"]
    if len(readings) == 1:
        out("  The rules read it this way (all four checks passed):")
    else:
        out(f"  {len(readings)} different readings pass all four checks - only you can say which one the insurer means:")
    for k, r in enumerate(readings, 1):
        if len(readings) > 1:
            out(f"   Reading {k}   (code {r['code']})")
        for line in explain(gd, rep, r):
            out(f"     {line}")
        if len(readings) == 1:
            out(f"     code {r['code']}")
    same = [(a + 1, b + 1) for a in range(len(readings)) for b in range(a + 1, len(readings)) if readings[a]["show"] == readings[b]["show"]]
    if same:
        out(f"  Note: readings {', '.join(f'{a} and {b}' for a, b in same)} give the same limits for THIS wording (some of its numbers are equal), but they group the ages differently, so they would give different limits for "
            "a wording of this pattern with other numbers. A rule is for the whole pattern: choose the grouping the insurer means.")
    if grp["turned_down"]:
        out(f"  ({grp['turned_down']} other reading(s) of this pattern were rejected earlier.)")
    out("  Approving saves a rule for the PATTERN: every CD1 wording of this pattern is then read this way, with its own numbers, and the checks still run on every wording.")
    if not dry_run:
        out("  Enter = not now.")


# ---------------------------------------------------------------- approving: validate, write, verify with the converter's own loader, roll back on any failure
def converter_check(gd, rules_path, item, rule, reading):
    """the Go Digit script's OWN loader reads the file back: the rule must be loaded without a problem and read the wording to exactly what the person was shown -> (ok, why not)"""
    keys = ("GRID_LEARNED_READINGS", "GRID_LEARNED_READINGS_FILE")
    saved = {k: os.environ.get(k) for k in keys}
    try:
        os.environ.pop("GRID_LEARNED_READINGS", None)
        os.environ["GRID_LEARNED_READINGS_FILE"] = rules_path
        gd.cd1_rules_reset()
        rules = gd.cd1_rules()
        mine = rules.get(rule["shape"])
        problems = [p for p in gd.CD1_RULES["problems"] if rule["id"] in p or "could not be used" in p]
        if mine is None or mine["id"] != rule["id"] or problems:
            return False, problems[0] if problems else "the converter did not load the rule"
        slots = gd.cd1_learned_slots(item["text"], item["cells"])
        if slots is None:
            return False, "the rule does not read the wording it was approved on"
        if common.show(gd, slots) != reading["show"]:
            return False, f"the converter reads the wording as '{common.show(gd, slots)}', not as '{reading['show']}'"
        return True, ""
    finally:
        for k, v in saved.items():
            os.environ.pop(k, None)
            if v is not None:
                os.environ[k] = v
        gd.cd1_rules_reset()
        gd.CD1_LEARNED.pop(item["text"], None)


def restore(path, before):
    """put the rules file back exactly as it was (before = its bytes, None = it did not exist)"""
    try:
        if before is None:
            if os.path.exists(path):
                os.remove(path)
        else:
            with open(path, "wb") as fh:
                fh.write(before)
    except OSError as e:
        raise Stop(f"the rules file {path} could NOT be put back ({e}); check it with 'approve.py list' before the next conversion run")


def read_bytes(path):
    """the file's bytes, None when it does not exist"""
    try:
        with open(path, "rb") as fh:
            return fh.read()
    except FileNotFoundError:
        return None
    except OSError as e:
        raise Stop(f"the rules file {path} cannot be read ({e}); it is not touched")


def approve_reading(gd, rules_path, item, reading, offered, by, how, source):
    """save the rule for this reading -> the rule.  Any failure leaves BOTH files exactly as they were: the rules file is written atomically and put back byte for byte when the converter's own loader
    does not confirm the rule or the history line cannot be written (a rule never exists without its history line)"""
    doc = load_rules(rules_path)
    retired = [e["id"] for e in read_history(rules_path) if e.get("id")]
    rule_id = rules_store.next_id(doc, retired)
    provenance = dict(proposed_by="baseline_cd1 (the rules, no model)", tool=TOOL, approved_by=by, approved_on=today(), how=how, source=source, code=reading["code"],
                      grid_rows_seen=item["grid_rows"], readings_offered=offered)
    try:
        rule = rules_store.make_rule(gd, item["text"], reading["proposal"], provenance, rule_id)
    except ValueError as e:
        raise Stop(f"the reading no longer passes the checks: {e}")
    before = read_bytes(rules_path)
    try:
        rules_store.add(rules_path, rule)
    except ValueError as e:
        raise Stop(str(e))
    except OSError as e:                        # the write is atomic (a temporary file, then a rename): the file is as it was
        raise Stop(f"the rules file {rules_path} cannot be written ({e}); nothing was saved")
    try:
        ok, why = converter_check(gd, rules_path, item, rule, reading)
    except BaseException:                       # an interrupt (Ctrl-C) between the write and the read-back must not leave a rule the converter's loader never confirmed
        restore(rules_path, before)
        raise
    if not ok:
        restore(rules_path, before)
        raise Stop(f"the Go Digit script's own loader does not accept the new rule ({why}); the rules file is back exactly as it was")
    try:
        append_history(rules_path, dict(event="approved", id=rule_id, code=reading["code"], shape=rule["shape"], example=rule["example"], date=today(), by=by, how=how, source=source))
    except Stop as e:
        restore(rules_path, before)
        raise Stop(f"{e}; the new rule was not kept - the rules file is back exactly as it was")
    except BaseException:
        restore(rules_path, before)
        raise
    return rule


def reject_reading(rules_path, item, reading, by, source):
    append_history(rules_path, dict(event="rejected", code=reading["code"], shape=item["shape"], example=item["text"], date=today(), by=by, source=source))


def check_siblings(gd, grp, rule):
    """the other wordings of the pattern, read by the new rule -> [(item, why not)] for those the rule cannot read (their numbers or payout cells fail a check: they stay flagged)"""
    left = []
    for it in grp["items"]:
        slots, why = gd.cd1_prove(it["text"], rule["proposal"], it["cells"])
        if slots is None:
            left.append((it, why))
    return left


# ---------------------------------------------------------------- the conversation
def ask_choice(ask, out, readings):
    """-> ('approve', reading) | ('skip', None) | ('reject', None) | ('quit', None)"""
    if len(readings) == 1:
        prompt, valid = "  Your answer:  [y] approve   [n] not now   [r] reject for good   [q] quit  > ", {"y": 0, "yes": 0}
    else:
        nums = "/".join(str(k) for k in range(1, len(readings) + 1))
        prompt, valid = f"  Your answer:  [{nums}] approve that reading   [n] not now   [r] reject all of them   [q] quit  > ", {str(k): k - 1 for k in range(1, len(readings) + 1)}
    while True:
        try:
            raw = ask(prompt)
        except (EOFError, KeyboardInterrupt):
            return "quit", None
        a = raw.strip().lower()
        if a in valid:
            return "approve", readings[valid[a]]
        if a in ("", "n", "no", "s", "skip"):
            return "skip", None
        if a in ("r", "reject"):
            return "reject", None
        if a in ("q", "quit"):
            return "quit", None
        out("  Please answer " + ("y, n, r or q." if len(readings) == 1 else f"{'/'.join(str(k) for k in range(1, len(readings) + 1))}, n, r or q."))


def summary_lines(res, dry_run=False):
    if dry_run:
        lines = ["=" * 78, f"Dry run: {res['skipped']} pattern(s) are waiting for a decision. Nothing was asked and nothing was written."]
    else:
        lines = ["=" * 78, "Done." if not res["quit"] else "Stopped early - what you approved so far is saved."]
        lines.append(f"  approved: {len(res['approved'])}" + (f" ({', '.join(res['approved'])})" if res["approved"] else "") + f"   rejected: {res['rejected']}   not now: {res['skipped']}")
    if res["covered"]:
        lines.append(f"  already read by a rule: {res['covered']} wording(s)")
    for item, why in res["unread"]:
        lines.append(f"  STILL UNREAD  {item['raw']!r}  - {why}")
    if res["approved"]:
        lines.append("  Next: run the converter again. It finds the rules file by itself; the review sheet 'CD1 learned readings' lists every wording the rules read.")
    return lines


def new_result():
    return dict(approved=[], rejected=0, skipped=0, covered=0, unread=[], quit=False)


def tally_others(others, res, out):
    for item, r in others:
        if r["kind"] == "covered":
            res["covered"] += 1
        elif r["kind"] == "grammar":
            out(f"  (skipped: {item['raw']!r} - {r['why']})")
        else:
            res["unread"].append((item, r["why"]))


def review(gd, items, rules_path, ask=input, out=print, dry_run=False, again=False, by="person", source="typed", source_arg=""):
    """the conversation -> dict(approved=[rule ids], rejected, skipped, covered, unread=[(item, why)], quit)"""
    groups, others = plan(gd, items, rules_path, again)
    res = new_result()
    tally_others(others, res, out)
    if not groups:
        out("Nothing to decide: no wording of this list is waiting for a reading." + ("" if not others else " (The others are listed below.)"))
    for n, grp in enumerate(groups, 1):
        show_group(gd, out, n, len(groups), grp, dry_run)
        if dry_run:
            res["skipped"] += 1
            continue
        action, reading = ask_choice(ask, out, grp["readings"])
        if action == "quit":
            res["quit"] = True
            res["skipped"] += len(groups) - n + 1
            break
        if action == "skip":
            res["skipped"] += 1
        elif action == "reject":
            for r in grp["readings"]:
                reject_reading(rules_path, grp["rep"], r, by, source)
            res["rejected"] += len(grp["readings"])
            out("  Rejected: these readings are not offered again for this pattern (--again shows them).")
        else:
            try:
                rule = approve_reading(gd, rules_path, grp["rep"], reading, len(grp["readings"]), by, "interactive", source)
            except Stop as e:
                out(f"  NOT SAVED: {e}")
                res["skipped"] += 1
                continue
            res["approved"].append(rule["id"])
            out(f"  Saved as rule {rule['id']} in {rules_path}.")
            for it, why in check_siblings(gd, grp, rule):
                res["unread"].append((it, f"rule {rule['id']} cannot read this one ({why})"))
    if dry_run and groups:
        out("-" * 78)
        out("To approve a reading, name its code:")
        arg = f'"{source_arg}"' if source_arg else "--text ..."
        out(f"   python {TOOL} apply {arg} --approve CODE [CODE ...] [--reject CODE ...]")
    for line in summary_lines(res, dry_run):
        out(line)
    return res


def apply(gd, items, rules_path, approve_codes, reject_codes, out=print, by="person", source="typed"):
    """decisions already made by a person, given as codes -> dict like review().  Every code must name a reading of this list; two readings of one pattern cannot both be approved"""
    groups, others = plan(gd, items, rules_path, True)
    index = {r["code"]: (g, r) for g in groups for r in g["readings"]}
    unknown = [c for c in list(approve_codes) + list(reject_codes) if c not in index]
    if unknown:
        raise Stop(f"no reading with the code {', '.join(unknown)} in this list; 'review <source> --dry-run' shows the codes")
    both = set(approve_codes) & set(reject_codes)
    if both:
        raise Stop(f"the code {', '.join(sorted(both))} is both approved and rejected")
    repeated = sorted({c for c in approve_codes if list(approve_codes).count(c) > 1} | {c for c in reject_codes if list(reject_codes).count(c) > 1})
    if repeated:                                                                       # a decision is made once: stop before the first write, not after it
        raise Stop(f"the code {', '.join(repeated)} is named twice: name each reading once")
    twice = [c for c in approve_codes if any(o != c and index[o][0] is index[c][0] for o in approve_codes)]
    if twice:
        raise Stop(f"the codes {', '.join(twice)} are two readings of one pattern: approve only one of them")
    res = new_result()
    tally_others(others, res, out)
    for code in reject_codes:
        grp, reading = index[code]
        reject_reading(rules_path, grp["rep"], reading, by, source)
        res["rejected"] += 1
    for code in approve_codes:
        grp, reading = index[code]
        rule = approve_reading(gd, rules_path, grp["rep"], reading, len(grp["readings"]), by, "apply", source)
        res["approved"].append(rule["id"])
        out(f"Saved as rule {rule['id']} in {rules_path}: {grp['rep']['raw']!r}")
        for it, why in check_siblings(gd, grp, rule):
            res["unread"].append((it, f"rule {rule['id']} cannot read this one ({why})"))
    decided = {g["shape"] for g, _ in (index[c] for c in list(approve_codes) + list(reject_codes))}
    res["skipped"] = sum(1 for g in groups if g["shape"] not in decided)
    for line in summary_lines(res):
        out(line)
    return res


def list_rules(gd, rules_path, out=print):
    """the rules of the file in plain words; each is re-checked with the script's own check -> the number of rules with a problem"""
    doc = load_rules(rules_path)
    history = read_history(rules_path)
    out(f"{len(doc['rules'])} learned CD1 reading(s) in {rules_path}")
    bad = 0
    for r in sorted(doc["rules"], key=lambda x: str(x.get("id", ""))):
        problem = gd.cd1_rule_problem(r)
        bad += bool(problem)
        p = r.get("provenance") if isinstance(r.get("provenance"), dict) else {}
        out(f"  {r.get('id', '?')}   approved {p.get('approved_on', '?')} by {p.get('approved_by', '?')}   check: " + ("OK" if not problem else f"PROBLEM - {problem}"))
        out(f"      pattern:   {r.get('shape', '?')}")
        out(f"      example:   {r.get('example', '?')}")
        slots, _ = gd.cd1_prove(r["example"], r["proposal"]) if not problem else (None, None)
        out(f"      reads as:  {by_age(gd, slots)}" if slots else f"      reads as:  {r.get('expect', '?')}")
    removed = [e for e in history if e.get("event") == "removed"]
    rej = [e for e in history if e.get("event") == "rejected"]
    if removed or rej:
        out(f"  history: {len(removed)} rule(s) removed, {len(rej)} reading(s) rejected (rules/learned_readings.history.jsonl)")
    return bad


def remove_rule(gd, rules_path, rule_id, by="person", ask=input, out=print, yes=False):
    """take a rule out of the file -> True when it was removed"""
    doc = load_rules(rules_path)
    rule = next((r for r in doc["rules"] if r["id"] == rule_id), None)
    if rule is None:
        raise Stop(f"there is no rule {rule_id} in {rules_path} ('list' shows the rules)")
    out(f"Rule {rule_id}: pattern {rule.get('shape', '?')}")
    out(f"  example: {rule.get('example', '?')}   (reads as: {rule.get('expect', '?')})")
    if not yes:
        try:
            answer = ask("Remove it? The wordings of this pattern are flagged again on the next run, and this reading is not offered again.  [y/N] > ")
        except (EOFError, KeyboardInterrupt):
            answer = ""
        if answer.strip().lower() not in ("y", "yes"):
            out("Nothing removed.")
            return False
    append_history(rules_path, dict(event="removed", id=rule_id, code=reading_code(rule.get("shape"), rule.get("proposal")), shape=rule.get("shape"), date=today(), by=by))   # first: a crash after this line only retires an id early
    try:
        rules_store.remove(rules_path, rule_id)
    except (ValueError, OSError) as e:
        raise Stop(f"rule {rule_id} could not be removed ({e}); the rules file is as it was (the history already notes the removal, which only retires the id)")
    out(f"Removed rule {rule_id}. The id is never used again.")
    return True


# ---------------------------------------------------------------- the command line
def show_proposals(path, out=print):
    """what the triage (triage.py) proposed, for any insurer - read-only: approving an entry into the registry is the person's own step (Phase 4), and a CD1 reading still becomes a rule only through
    review / apply from the review workbook.  Go Digit's script is not loaded."""
    import core
    import triage
    try:
        records = core.read_proposals(path)
    except core.ProposalError as e:
        raise Stop(str(e))
    proposed = [r for r in records if r.get("entry") is not None]
    out(f"{len(records)} record(s) in {path}: {len(proposed)} proposal(s), {len(records) - len(proposed)} escalated. Nothing is approved or written here.")
    for r in proposed:
        for line in triage.describe(r):
            out(line)
    return 0


def build_parser():
    ap = argparse.ArgumentParser(prog="approve.py", description="Approve, list or remove learned CD1 readings: the rules propose, you decide, the Go Digit script's own checks verify.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common_args(p, source=True):
        if source:
            p.add_argument("source", nargs="?", help="a review workbook (.xlsx) with the sheet 'CD1 unread', or a text file (.txt) with one wording per line")
            p.add_argument("--text", action="append", default=[], help="a wording typed here (repeatable)")
        p.add_argument("--rules", default=common.RULES, help="the rules file (default: rules/learned_readings.json beside the Go Digit script)")
        p.add_argument("--by", default="person", help="who approves (written into the rule)")

    p = sub.add_parser("review", help="the rules propose, you answer one pattern at a time")
    common_args(p)
    p.add_argument("--dry-run", action="store_true", help="show every proposal with its code; ask nothing, write nothing")
    p.add_argument("--again", action="store_true", help="also offer readings rejected earlier")
    p = sub.add_parser("apply", help="apply decisions already made by a person, given as codes")
    common_args(p)
    p.add_argument("--approve", nargs="+", default=[], metavar="CODE")
    p.add_argument("--reject", nargs="+", default=[], metavar="CODE")
    p = sub.add_parser("list", help="the rules of the file in plain words, each re-checked")
    common_args(p, source=False)
    p = sub.add_parser("remove", help="take a rule back out")
    common_args(p, source=False)
    p.add_argument("rule_id")
    p.add_argument("--yes", action="store_true", help="do not ask for confirmation")
    p = sub.add_parser("proposals", help="show a proposals file of the triage (any insurer); approves nothing")
    p.add_argument("file")
    return ap


def prompt_user(prompt):
    """input(), but an answer that arrives from a pipe (not typed) is echoed, so a log of the session reads like a conversation"""
    answer = input(prompt)
    if not sys.stdin.isatty():
        print(answer)
    return answer


def main(argv=None, ask=prompt_user, out=print):
    args = build_parser().parse_args(argv)
    try:
        if args.cmd == "proposals":
            return show_proposals(args.file, out)
        gd = common.load_godigit()
        if args.cmd == "list":
            return 1 if list_rules(gd, args.rules, out) else 0
        if args.cmd == "remove":
            remove_rule(gd, args.rules, args.rule_id, args.by, ask, out, args.yes)
            return 0
        entries, notes = read_source(args.source, args.text)
        for note in notes:
            out(note)
        items = [prepare(gd, e) for e in entries]
        source = os.path.basename(args.source) if args.source else "typed"
        if args.cmd == "review":
            review(gd, items, args.rules, ask, out, args.dry_run, args.again, args.by, source, args.source or "")
        else:
            if not (args.approve or args.reject):
                raise Stop("name what to do: --approve CODE ... and / or --reject CODE ... ('review <source> --dry-run' shows the codes)")
            apply(gd, items, args.rules, args.approve, args.reject, out, args.by, source)
        return 0
    except Stop as e:
        print(f"STOPPED - {e}", file=sys.stderr)
        return 2
    except OSError as e:                        # a file problem nothing above named (a folder instead of a file, no permission, a full disk): a message, never a traceback
        print(f"STOPPED - a file could not be read or written: {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nInterrupted - what was approved so far is saved.", file=sys.stderr)
        sys.exit(130)
