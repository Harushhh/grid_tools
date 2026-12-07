"""What has already been decided.  Reads only.

A person's decisions live in three places: the rule registry (the shared memory), the web app's memory (webapp\\data\\app.db: imported into the registry once, in Phase 1, and
used by the web app since) and this month's own choices in the run folder.  The ledger reads all three.  A rule the web app switched off or deleted after the import is
not applied from the registry either: the person's later choice wins.  An unreviewed entry decides nothing."""
import json
import os
import re
import sys

from . import config

CODE_RESOLVER = "skip: code"        # a ruling with this resolver is an escalation: it waits for a converter change, it settles nothing


def registry_pkg():
    """registry\\registry.py and registry\\migrate_legacy.py (the reader of the web app's rules)"""
    if config.ROOT not in sys.path:
        sys.path.insert(0, config.ROOT)
    from registry import migrate_legacy, registry
    return registry, migrate_legacy


def _label(text):
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _web_tuples(web_rules):
    """the web app's rules as it hands them over -> the rows its database holds"""
    return [(r.get("id"), r.get("kind"), r.get("scope"), r.get("fp"), r.get("match_text") or "", json.dumps(r.get("data") or {}), r.get("explanation") or "",
             1 if r.get("enabled") else 0, r.get("created_at") or "") for r in web_rules]


class Ledger:
    def __init__(self, entries=(), conflicts=(), switched_off=0, problem=""):
        self.entries = list(entries)          # (namespace, section, entry, origin, status)
        self.conflicts, self.switched_off, self.problem = list(conflicts), switched_off, problem

    @classmethod
    def load(cls, env=None, web_rules=None):
        """web_rules: the web app's memory.listRules() when it asks; None = read its database (read-only snapshot), if there is one"""
        registry, migrate = registry_pkg()
        reg = registry.Registry.load(config.registry_file(env), missing_ok=True)
        rows, problem = None, ""
        if web_rules is not None:
            rows = _web_tuples(web_rules)
        elif os.path.isfile(config.web_db(env)):
            try:
                rows = migrate.snapshot_rules(config.web_db(env), None)
            except Exception as e:
                problem = f"the web app's memory could not be read ({type(e).__name__}): only the registry is used"
        scripts, by_name, _ = migrate.read_scripts(config.APP_SCRIPTS)
        web = []                                  # (rule number, switched on, what it is about, as an entry) of each rule the web app holds
        for row in rows or []:
            rid, _, _, _, _, _, _, on, _ = row
            c = migrate.web_candidate(row, scripts, by_name)
            ident = None
            if "reason" not in c:
                try:
                    ident = (c["insurer"], c["section"], c["script"], registry.identity(c["section"], c["data"]))
                except registry.RegistryError:
                    pass
            web.append((str(rid), bool(on), ident, c))
        imported = [(ns, section, e, [s["ref"].split(":", 1)[1] for s in e["sources"] if s["ref"].startswith("rules:")]) for ns, section, e in reg.entries()
                    if e["status"] == "approved" and all(s["store"] == "webapp_memory" for s in e["sources"])]
        # the database those came from still holds at least one of them under its number: a new or another database must not read as "you deleted them all"
        there = {(rid, ident) for rid, _, ident, _ in web}
        same = any((x, (ns, section, e["scope"]["script"], e["key"])) in there for ns, section, e, refs in imported for x in refs)
        if rows is not None and imported and not same:
            problem = f"the web app's memory holds none of the {len(imported)} rule(s) imported from it (a new or another database): the registry's copy of them is used"
        enabled = {rid for rid, on, _, _ in web if on}
        gone = {e["id"] for _, _, e, refs in imported if same and refs and not any(x in enabled for x in refs)}
        entries, held = [], {}
        for ns, section, e in reg.entries():
            status = "switched_off" if e["id"] in gone else e["status"]
            entries.append((ns, section, e, "registry", status))
            if status in ("approved", "disabled"):
                held[(ns, section, e["scope"]["script"], e["key"])] = e
        conflicts = []
        for rid, _, ident, c in web:
            if ident is None or c["status"] != "approved":
                continue
            insurer, section, script, key = ident
            if ident in held:
                kept = held[ident]
                if kept["status"] == "disabled" or registry.decision(section, kept["data"]) != registry.decision(section, c["data"]):
                    conflicts.append(f"{insurer}: the web app and the registry differ on {key[:90]!r}; the registry's choice is used")
                continue
            e = {"id": f"web:{rid}", "key": key, "status": "approved", "scope": {"script": script}, "data": c["data"], "explanation": c["explanation"],
                 "approved": c["approved"], "created": c["created"], "sources": [{"store": "webapp_memory", "ref": f"rules:{rid}", "legacy_kind": c["legacy_kind"]}]}
            held[ident] = e
            entries.append((insurer, section, e, "web", "approved"))
        return cls(entries, conflicts, len(gone), problem)

    def warnings(self):
        """what the person should know about where the rules came from"""
        out = list(self.conflicts)
        if self.problem:
            out.append(self.problem)
        if self.switched_off:
            out.append(f"{self.switched_off} rule(s) imported from the web app are switched off or deleted there, so they are not applied")
        return out

    def of(self, insurer, script, section):
        """[(entry, origin)] approved for this converter, the most general first and the newest last: a later one wins"""
        found = []
        for ns, sec, e, origin, status in self.entries:
            if sec != section or status != "approved" or ns not in (insurer, "*") or e["scope"]["script"] not in (None, script):
                continue
            rank = (0 if ns == "*" else 1) + (1 if e["scope"]["script"] else 0)
            found.append(((rank, (e.get("approved") or {}).get("on", ""), e["id"]), e, origin))
        return [(e, origin) for _, e, origin in sorted(found, key=lambda t: t[0])]

    def entry(self, entry_id):
        for ns, sec, e, _, status in self.entries:
            if e["id"] == entry_id:
                return ns, sec, e, status
        return None

    # ------------------------------------------------------------ what a conversion is given
    def aliases_channel(self, insurer, script, overrides):
        """GRID_ALIASES_FILE: plain name mappings only (a mapping limited to a column or product is applied to the finished upload instead)"""
        registry, _ = registry_pkg()
        out = {"rto": {}, "makes": {}}
        for e, _ in self.of(insurer, script, "aliases"):
            d = e["data"]
            if d.get("name_kind") not in out or d.get("column") or d.get("products") or d.get("sub_products"):
                continue
            table = out[d["name_kind"]]
            for known in [k for k in table if registry.fold_name(k) == registry.fold_name(d["from"])]:
                del table[known]
            if d["action"] == "map":
                table[d["from"]] = d["to"]
        for kind in out:
            out[kind].update(overrides["aliases"][kind])
        return out

    def notes_channel(self, insurer, script, overrides):
        """GRID_STANDING_NOTES_FILE: notes the converter must not flag; a later 'keep flagged' takes a note back out"""
        registry, _ = registry_pkg()
        out = {}
        for e, _ in self.of(insurer, script, "standing_notes"):
            d = e["data"]
            if d.get("action") in ("ignore", "explain"):
                out[registry.fold_key(d["text"])] = d["text"]
            elif d.get("action") == "keep_flagged":
                out.pop(registry.fold_key(d["text"]), None)
        for text in overrides["notes"]:
            out[registry.fold_key(text)] = text
        return sorted(out.values())

    def renames(self, insurer, script):
        """approved renames limited to a column (the testers' corrections): applied to the finished upload as tools\\feedback replays them"""
        out = []
        for e, _ in self.of(insurer, script, "aliases"):
            d = e["data"]
            if d["action"] == "map" and d.get("column"):
                out.append({"id": e["id"], "status": "active", "column": d["column"], "from": d["from"], "to": d["to"], "products": d.get("products") or [],
                            "sub_products": d.get("sub_products") or []})
        return out

    def answer_for(self, insurer, script, q, overrides):
        """({'pick': [...]} or {'text': ...}, where from) for a converter's question, else (None, ''): this month's choice, else an approved answer whose
        question and option labels are the same.  Nothing similar is guessed."""
        for a in overrides["answers"]:
            if a.get("id") == q.get("id"):
                return {k: a[k] for k in ("pick", "text") if k in a}, "this month"
        for e, _ in reversed(self.of(insurer, script, "qa_overrides")):
            d = e["data"]
            if d.get("kind") != "answer" or not d.get("fp") or d["fp"] != q.get("fp"):
                continue
            a = d["answer"]
            if q.get("kind") == "text" and a["kind"] == "text":
                return {"text": a["text"]}, e["id"]
            if q.get("kind") == "choose" and a["kind"] == "choose":
                picks = []
                for label in a["labels"]:
                    hit = [o["n"] for o in q.get("options", []) if _label(o["label"]) == _label(label)]
                    if len(hit) != 1:
                        picks = []
                        break
                    picks.append(hit[0])
                if picks and (q.get("multi") or len(picks) == 1):
                    return {"pick": picks}, e["id"]
        return None, ""

    # ------------------------------------------------------------ the status of an item
    def _ruling(self, insurer, script, text):
        found = None
        for e, _ in self.of(insurer, script, "standing_notes"):
            d = e["data"]
            if d.get("action") == "ruling" and re.search(d["pattern"], text, re.I):
                found = ("escalated" if d["resolver"].startswith(CODE_RESOLVER) else "settled", e["id"], d["ruling"])
        return found

    def note_status(self, insurer, script, raw, grid_note, overrides):
        """(status, entry id or 'this month', detail) of one flagged wording, or None"""
        registry, _ = registry_pkg()
        keys = {registry.fold_key(t) for t in (raw, grid_note) if t}
        if any(registry.fold_key(t) in keys for t in overrides["notes"]):
            return "one_off", "this month", "silenced for this month"
        found = None
        for e, _ in self.of(insurer, script, "standing_notes"):
            d = e["data"]
            action = d.get("action")
            if action in ("ignore", "explain") and registry.fold_key(d["text"]) in keys:
                found = ("permanent", e["id"], "no action needed" if action == "ignore" else f"explained: {e['explanation']}")
            elif action == "keep_flagged" and registry.keep_key(d["text"]) == registry.keep_key(raw):
                found = ("keep_flagged", e["id"], e["explanation"] or "kept flagged")
            elif action == "ruling" and re.search(d["pattern"], raw, re.I):
                found = ("escalated" if d["resolver"].startswith(CODE_RESOLVER) else "settled", e["id"], d["ruling"])
        return found

    def status(self, item, overrides):
        """{status, by, detail} of a queue item: 'pending' when nothing decides it"""
        def say(status, by="", detail=""):
            return {"status": status, "by": by, "detail": detail}

        insurer, script, kind = item["insurer"], item.get("script"), item["kind"]
        registry, _ = registry_pkg()
        if kind == "standing_review":
            found = self.entry(item["entry_id"])
            state = found[3] if found else "gone"
            return say({"approved": "permanent", "disabled": "escalated", "unreviewed": "pending"}.get(state, "settled"), item["entry_id"])
        if kind == "note":
            if item.get("settled") and CODE_RESOLVER not in item.get("resolver", ""):
                return say("settled", ", ".join(item.get("settled_by") or []), item.get("ruling") or "no upload column can hold it")
            got = [self.note_status(insurer, script, raw, item.get("grid_notes", {}).get(raw, ""), overrides) for raw in item["wordings"]]
            if not got or not all(got):
                return say("pending")
            order = ("escalated", "keep_flagged", "one_off", "permanent", "settled")
            first = min(got, key=lambda g: order.index(g[0]))
            return say(*first)
        if kind == "name":
            name_kind = item["name_kind"]
            if any(registry.fold_name(k) == registry.fold_name(item["name"]) for k in overrides["aliases"][name_kind]):
                return say("one_off", "this month", "mapped for this month")
            found = None
            for e, _ in self.of(insurer, script, "aliases"):
                d = e["data"]
                if d["name_kind"] != name_kind or registry.fold_name(d["from"]) != registry.fold_name(item["name"]) or d.get("column") not in (None, item.get("column")):
                    continue
                found = say("permanent", e["id"], f"mapped to {d['to']}") if d["action"] == "map" else say("keep_flagged", e["id"], "kept as it is")
            for raw in item["wordings"]:
                ruled = self._ruling(insurer, script, raw)
                if ruled:
                    found = say(*ruled)
            return found or say("pending")
        if kind == "question":
            answer, by = self.answer_for(insurer, script, item["question"], overrides)
            if answer is None:
                return say("pending")
            return say("one_off" if by == "this month" else "permanent", by, "answered")
        if kind == "qa":
            if any(r.get("item") == item["id"] for r in overrides["renames"]):
                return say("one_off", "this month", "applied to this month's upload only")
            for e, _ in self.of(insurer, script, "qa_overrides"):
                d = e["data"]
                if d.get("kind") == "qa_correction" and d["id"] == item["qa_id"]:
                    if d["decision"] == "slip":
                        return say("keep_flagged", e["id"], "rejected as a tester's slip")
                    return say("permanent" if item.get("renameable") else "escalated", e["id"], "approved")
            ruled = self._ruling(insurer, script, item["title"])
            return say(*ruled) if ruled else say("pending")
        raise config.ApprovalError(f"unknown item kind {kind!r}")
