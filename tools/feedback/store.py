"""What an approval keeps, in three places under tools\\feedback\\store:
  rules\\<insurer>.json      renames of names and texts, applied later by `loop.py replay` (never a rate, never a range)
  memory\\corrections.jsonl  every decided correction, with its grid evidence: local examples for the resolver
  cases\\<insurer>\\<id>.json  the corrected cards, checked by `loop.py verify` as a regression test
Nothing here touches regression\\cases.json or a baseline."""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
STORE = os.path.join(HERE, "store")
RENAMEABLE = ("new_vehicle_makes", "new_rto_list", "add_tnc", "make_model_class")
CARD_LIMIT = 500


def _read(path, empty):
    if not os.path.exists(path):
        return empty
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def _write(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")


def rule_from(cluster, masters):
    """(rule, None) when a cluster is one rename of a name or text; else (None, why it needs a converter change)"""
    column = cluster["column"]
    if column not in RENAMEABLE or cluster["kind"] not in ("key_edit", "value_change"):
        return None, f"{cluster['kind'].replace('_', ' ')} of {column or 'whole rows'}: it needs a converter rule (rates and ranges are only ever read from the grid)"
    pairs = {(r["ours"], r["theirs"]) for r in cluster["rows"]}
    if len(pairs) != 1:
        return None, f"{len(pairs)} different renames in one group: it needs a converter rule"
    old, new = pairs.pop()
    if column in ("new_vehicle_makes", "new_rto_list") and not masters.known(column, new):
        return None, "the new name is not in the master: create it in the portal first (a name is never guessed)"
    if not old.strip() or not new.strip():
        return None, "a rename needs the old and the new text"
    return {"column": column, "from": old, "to": new, "products": sorted({r["card"]["product"] for r in cluster["rows"]}),
            "sub_products": sorted({r["card"]["sub_product"] for r in cluster["rows"]})}, None


def rules_path(insurer, store=STORE):
    return os.path.join(store, "rules", f"{insurer}.json")


def load_rules(insurer, store=STORE):
    return _read(rules_path(insurer, store), {"rules": []})["rules"]


def case_path(insurer, case_id, store=STORE):
    return os.path.join(store, "cases", insurer, f"{case_id}.json")


def keep(review, cluster, decision, note, approved_by, masters, today, store=STORE):
    """Record one decision. Returns a plain sentence of what was kept. Re-applying the same review replaces its entries."""
    entry_id = f"{review['id']}-{cluster['id']}"
    memory = os.path.join(store, "memory", "corrections.jsonl")
    kept = []
    if os.path.exists(memory):
        with open(memory, encoding="utf-8") as fh:
            kept = [json.loads(line) for line in fh if line.strip() and json.loads(line)["id"] != entry_id]
    examples = [{k: r[k] for k in ("card", "ours", "theirs", "verdict", "evidence")} for r in cluster["rows"][:5]]
    kept.append({"id": entry_id, "date": today, "insurer": review["insurer"], "grid": review["grid"], "grid_sha256": review["grid_sha256"], "decision": decision,
                 "approved_by": approved_by, "note": note, "what": cluster["label"], "column": cluster["column"], "rows": cluster["count"],
                 "grid_check": cluster["verdict"], "examples": examples})
    os.makedirs(os.path.dirname(memory), exist_ok=True)
    with open(memory, "w", encoding="utf-8", newline="\n") as fh:
        for item in kept:
            fh.write(json.dumps(item, ensure_ascii=False) + "\n")
    rules = [r for r in load_rules(review["insurer"], store) if r["id"] != entry_id]
    case_file = case_path(review["insurer"], entry_id, store)
    if decision != "approve":
        if os.path.exists(case_file):
            os.remove(case_file)
        if rules or os.path.exists(rules_path(review["insurer"], store)):
            _write(rules_path(review["insurer"], store), {"rules": rules})
        return "kept in the correction memory as a tester slip (no rule, no test)"
    rule, why = rule_from(cluster, masters)
    if rule:
        rules.append({"id": entry_id, "status": "active", "approved_by": approved_by, "date": today, "note": note, **rule})
        _write(rules_path(review["insurer"], store), {"rules": rules})
    elif os.path.exists(rules_path(review["insurer"], store)):
        _write(rules_path(review["insurer"], store), {"rules": rules})
    _write(case_file, {"id": entry_id, "insurer": review["insurer"], "script": review.get("script", ""), "run": review.get("run"), "kind": "rename" if rule else "converter",
                       "enforce": bool(rule), "date": today,
                       "approved_by": approved_by, "what": cluster["label"], "column": cluster["column"], "grid": review["grid"], "grid_sha256": review["grid_sha256"],
                       "from_date": review.get("from_date", ""), "to_date": review.get("to_date", ""), "why": why or "",
                       "cards": [{"kind": r["kind"], "before": r["ours_card"], "after": r["card"], "column": r["column"], "ours": r["ours"], "theirs": r["theirs"]}
                                 for r in cluster["rows"][:CARD_LIMIT]], "cards_total": cluster["count"]})
    return ("kept: a rename rule, the memory and a test" if rule else f"kept in the memory and as a test that waits for a converter rule ({why})")


def replay(rows, rules, masters):
    """Apply the active rename rules to upload rows (dicts). Returns [(rule id, rows changed, skipped reason)]."""
    done = []
    for rule in rules:
        if rule.get("status") != "active":
            continue
        if rule["column"] not in RENAMEABLE:
            done.append((rule["id"], 0, "not a rename column: refused"))
            continue
        if rule["column"] in ("new_vehicle_makes", "new_rto_list") and not masters.known(rule["column"], rule["to"]):
            done.append((rule["id"], 0, f"'{rule['to']}' is no longer in the master: skipped"))
            continue
        n = 0
        for row in rows:
            if row.get(rule["column"]) == rule["from"] and row.get("product") in rule["products"] and row.get("sub_product") in rule["sub_products"]:
                row[rule["column"]] = rule["to"]
                n += 1
        done.append((rule["id"], n, ""))
    return done
