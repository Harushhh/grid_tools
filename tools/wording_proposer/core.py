"""core - the family-neutral part of the local-model triage (Phase 3 of PLAN_90_AUTOMATION.md, 6 Dec 2026).  Standard library only; nothing here is used by a conversion run.

An unresolved flag cluster (grid_core.flags) ends in exactly ONE record, never silently dropped: a PROPOSAL (tier high / medium: a candidate registry entry for a person to approve) or an
ESCALATION (tier escalate_to_code: nothing can be decided as data).  What this file owns:

  * the record (`triage_proposal.v1`) and `record_problems`: a closed schema; an entry is only a CANDIDATE and must pass the registry's own `data_problems` (rate keys, cell addresses, shape);
    no record names an approver (a model never approves, and this phase does not either: the person does, in Phase 4); an escalation carries no entry; the columns it names must be columns of
    MASTER_SCHEMA.md that the proposing family may touch, never a pricing column;
  * `decide_tier`: the ONE tier policy, a pure function.  The model never writes a tier.  A check that fails can only move a proposal DOWN: risk, an invalid or an ambiguous proposal ->
    escalate_to_code; `high` needs a verifier of CODE that agrees; a decision that silences a flag (ignore / explain) is never above medium;
  * the GBNF helpers: the only replies a model can give are an exact choice among options code built, or a short sentence of letters;
  * `write_proposals`: proposals.jsonl only, never under output\\, the registry, the masters, the baselines or the web app's data, and never over a file this tool did not write;
  * `Context`: what a family may read (the approved registry entries, the profiles, the schema, the masters, the model), each loaded once and only when asked for.
"""
import datetime
import hashlib
import json
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import guards
import schema_ref

ROOT = guards.ROOT
SCHEMA = "triage_proposal.v1"
TIERS = ("high", "medium", "escalate_to_code")
TIER_RANK = {t: i for i, t in enumerate(TIERS)}
FAMILIES = ("cd1", "note_decision", "alias_candidate", "guard")
SOURCES = ("rules", "taxonomy", "model", "guard")
ACTIONS = ("map", "keep_flagged", "ignore", "explain", "cd1_reading", "escalate")
SILENCING = ("ignore", "explain")                       # an approved entry of these makes the converters stop flagging the note: never `high`
SECTION_OF = {"note_decision": "standing_notes", "alias_candidate": "aliases", "cd1": "wording_rules"}
FAMILY_COLUMNS = {"note_decision": ("remarks",), "alias_candidate": ("new_rto_list", "new_vehicle_makes"), "cd1": ("tariff_min", "tariff_max"), "guard": ()}
RECORD_KEYS = frozenset({"schema", "code", "insurer", "family", "cluster", "action", "tier", "reasons", "source", "entry", "affects", "values", "evidence", "model"})
CLUSTER_KEYS = ("key", "pattern", "category", "bucket", "rows_total", "rows_exact", "cases", "example")
APPROVER_KEYS = ("approved", "approver", "approved_by", "approved_on")


class ProposalError(ValueError):
    pass


# ------------------------------------------------------------------ the tier policy
def decide_tier(risk=(), valid=True, verified=False, agrees=False, ambiguous=False, silencing=False, caps=()):
    """-> (tier, reasons).  Pure.  Order matters and only ever goes DOWN: a risk word, an invalid proposal or an ambiguous reading escalates whatever else is true; `high` needs a verifier of code
    (`verified`) AND a second, independent reader that agrees (`agrees`); a decision that silences a flag, or any named cap (a master file that is out of date, say), is never above medium."""
    if risk:
        return "escalate_to_code", ["risk:" + r for r in sorted(set(risk))]
    if not valid:
        return "escalate_to_code", ["invalid_proposal"]
    if ambiguous:
        return "escalate_to_code", ["ambiguous"]
    if caps or silencing:
        return "medium", [str(c) for c in caps] + (["silences_a_flag_so_medium_at_most"] if silencing else [])
    if verified and agrees:
        return "high", ["verified_by_code_and_confirmed_by_a_second_reader"]
    return "medium", ["valid_but_not_independently_confirmed"]


# ------------------------------------------------------------------ the record
def code_of(insurer, key, family, action, identity=""):
    """the stable name of ONE proposal (what the person approves or rejects by): the cluster, the family, the decision"""
    return hashlib.sha256("\x1f".join((insurer, key, family, action, identity)).encode("utf-8")).hexdigest()[:12]


def make_record(cluster, family, action, tier, reasons, source, entry=None, affects=(), values=None, evidence=None, model=None, identity=""):
    return {
        "schema": SCHEMA,
        "code": code_of(cluster["insurer"], cluster["cluster"], family, action, identity),
        "insurer": cluster["insurer"],
        "family": family,
        "cluster": {"key": cluster["cluster"], "pattern": cluster["pattern"], "category": cluster["category"], "bucket": cluster["bucket"], "rows_total": cluster["rows_total"],
                    "rows_exact": cluster["rows_exact"], "cases": list(cluster.get("cases") or []), "example": cluster["example"]},
        "action": action,
        "tier": tier,
        "reasons": list(reasons),
        "source": source,
        "entry": entry,
        "affects": list(affects),
        "values": dict(values or {}),
        "evidence": dict(evidence or {}),
        "model": dict(model or {"used": False, "why": "no model was asked"}),
    }


def escalation(cluster, reasons, family="guard", source="guard", evidence=None, model=None, profile=None):
    """a cluster nothing can decide as data -> a record of tier escalate_to_code with the reasons; the insurer's logic topics (profile) say where a code change would go"""
    evidence = dict(evidence or {})
    if profile is not None and profile.topics:
        evidence.setdefault("logic_topics", list(profile.topics))
    return make_record(cluster, family, "escalate", "escalate_to_code", reasons, source, evidence=evidence, model=model)


def propose(ctx, cluster, family, action, entry, affects, source, risk=(), verified=False, agrees=False, ambiguous=False, silencing=None, caps=(), values=None, evidence=None, model=None,
            identity=""):
    """The ONE way a family ends a cluster with a candidate.  The tier is decided here by `decide_tier`, never by the caller's wish, and the finished record must pass `record_problems`:
    a candidate that fails is not written, it becomes an escalation that says why (so a bug in a family can only make a record safer)."""
    silencing = (action in SILENCING) if silencing is None else silencing
    tier, reasons = decide_tier(risk, True, verified, agrees, ambiguous, silencing, caps)
    profile = _profile_of(ctx, cluster)
    if tier == "escalate_to_code":
        return escalation(cluster, reasons, family, source, evidence, model, profile)
    rec = make_record(cluster, family, action, tier, reasons, source, entry, affects, values, evidence, model, identity)
    problems = record_problems(rec, ctx.schema, profile)
    if problems:
        return escalation(cluster, ["invalid_proposal"] + ["problem: " + p[:200] for p in problems[:3]], family, "guard", evidence, model, profile)
    return rec


def _profile_of(ctx, cluster):
    try:
        return ctx.profile(cluster["insurer"])
    except Exception:                                            # a missing profile must not stop a run: the escalation simply carries no logic topics
        return None


def _approver_problems(obj, path="record"):
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if str(k).lower() in APPROVER_KEYS and v not in (None, "", False):
                out.append(f"{path}.{k}: a proposal names no approver (a model never approves; the person does, later)")
            out += _approver_problems(v, f"{path}.{k}")
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out += _approver_problems(v, f"{path}[{i}]")
    return out


def record_problems(rec, schema, profile=None):
    """everything wrong with one record ([] = fine).  Strict: the closed key set, the vocabularies, the entry through the registry's own checks, the columns through MASTER_SCHEMA.md"""
    if not isinstance(rec, dict):
        return ["the record is not an object"]
    if set(rec) != RECORD_KEYS:
        return [f"the fields differ from the schema: missing {sorted(RECORD_KEYS - set(rec))}, unknown {sorted(set(rec) - RECORD_KEYS)}"]
    p = []
    if rec["schema"] != SCHEMA:
        p.append(f"schema is {rec['schema']!r}, this tool writes {SCHEMA!r}")
    for field, vocab in (("tier", TIERS), ("family", FAMILIES), ("source", SOURCES), ("action", ACTIONS)):
        if rec[field] not in vocab:
            p.append(f"{field} {rec[field]!r} is not one of {vocab}")
    if not (isinstance(rec["code"], str) and re.fullmatch(r"[0-9a-f]{12}", rec["code"])):
        p.append("code is 12 hex digits")
    if rec["insurer"] not in schema_ref.INSURERS:
        p.append(f"insurer {rec['insurer']!r} has no profile")
    if not (isinstance(rec["reasons"], list) and rec["reasons"] and all(isinstance(r, str) and r for r in rec["reasons"])):
        p.append("a record says why: reasons is a non-empty list of texts")
    c = rec["cluster"]
    if not (isinstance(c, dict) and set(c) == set(CLUSTER_KEYS)):
        p.append(f"cluster must hold exactly {CLUSTER_KEYS}")
    if not isinstance(rec["evidence"], dict) or not isinstance(rec["model"], dict) or not isinstance(rec["model"].get("used"), bool):
        p.append("evidence is an object and model is {used: true / false, ...}")
    if not isinstance(rec["affects"], list) or not isinstance(rec["values"], dict):
        p.append("affects is a list and values an object")
        return p
    p += _approver_problems(rec)
    if rec["action"] in SILENCING and rec["tier"] == "high":
        p.append(f"{rec['action']} silences a flag: it is never tier high")
    # an escalation decides nothing; a proposal is a candidate entry the registry itself would accept
    entry = rec["entry"]
    if rec["tier"] == "escalate_to_code" or rec["action"] == "escalate":
        if rec["tier"] != "escalate_to_code" or rec["action"] != "escalate":
            p.append("tier escalate_to_code and action escalate go together")
        if entry is not None:
            p.append("an escalation carries no entry")
        if rec["affects"] or rec["values"]:
            p.append("an escalation touches no column")
    else:
        reg = guards.registry_module()
        if not (isinstance(entry, dict) and set(entry) == {"section", "data", "explanation"}):
            p.append("an entry is {section, data, explanation}")
        else:
            if entry["section"] != SECTION_OF.get(rec["family"]):
                p.append(f"family {rec['family']} proposes entries of the section {SECTION_OF.get(rec['family'])!r}, not {entry['section']!r}")
            p += [f"entry: {x}" for x in reg.data_problems(entry["section"], entry["data"])]
            if not isinstance(entry["explanation"], str):
                p.append("entry.explanation must be a text")
            else:
                p += [f"entry: {x}" for x in reg._text_problems("explanation", entry["explanation"])]
            d = entry["data"] if isinstance(entry["data"], dict) else {}
            coherent = {"note_decision": d.get("action") == rec["action"], "alias_candidate": d.get("action") == "map" and rec["action"] == "map",
                        "cd1": d.get("kind") == "cd1_reading" and rec["action"] == "cd1_reading"}.get(rec["family"], False)
            if not coherent:
                p.append("the entry does not say what the action says")
    allowed = set(FAMILY_COLUMNS.get(rec["family"], ()))
    if rec["family"] == "note_decision" and profile is not None:
        allowed &= set(profile.user_managed)                      # only a column the person alone writes (remarks, id)
    p += [f"columns: {x}" for x in schema.problems(columns=rec["affects"], values=rec["values"], allowed=allowed)]
    return p


# ------------------------------------------------------------------ the replies a model may give (GBNF)
def literal(s):
    """a GBNF string literal that produces the JSON-escaped form of s (a quote or a backslash of the text must be escaped twice: once for JSON, once for the grammar)"""
    body = json.dumps(s, ensure_ascii=False)[1:-1]
    return '"' + body.replace("\\", "\\\\").replace('"', '\\"') + '"'


def compact(groups):
    return json.dumps({"groups": groups}, ensure_ascii=False, separators=(",", ":"))


def messages(system, examples, text):
    out = [{"role": "system", "content": system}]
    for ex in examples:
        out.append({"role": "user", "content": ex["text"]})
        out.append({"role": "assistant", "content": compact(ex["groups"])})
    out.append({"role": "user", "content": text})
    return out


def chat_messages(system, shots, text):
    """a chat of one system instruction, worked examples [(what the user wrote, what the model answered)] and the one text to decide"""
    out = [{"role": "system", "content": system}]
    for user, answer in shots:
        out.append({"role": "user", "content": user})
        out.append({"role": "assistant", "content": answer})
    out.append({"role": "user", "content": text})
    return out


def clean_reason(text, default="A person decided this earlier.", limit=160):
    """a person's explanation as a worked example's reason: only letters, spaces, commas and full stops (what decision_grammar can write), at most `limit` characters"""
    t = re.sub(r"\s+", " ", re.sub(r"[^A-Za-z ,.]", " ", str(text or ""))).strip()
    t = t[:limit].rstrip(" ,")
    return t or default


def choice_grammar(options, key="pick"):
    """the ONLY replies the server can produce: {"<key>":"<one of the options>"} - the model chooses, it cannot write"""
    alts = " | ".join(literal(s) for s in sorted(set(options), key=lambda s: (-len(s), s)))
    return f'root ::= "{{\\"{key}\\":" value "}}"\nvalue ::= "\\"" body "\\""\nbody ::= {alts}\n'


def decision_grammar(actions, max_len=160):
    """{"action":"<one of the actions>","reason":"<one short sentence of letters, spaces, commas and full stops>"} - no digit, no percent sign, no quote can be written"""
    alts = " | ".join(literal(a) for a in actions)
    return (f'root ::= "{{\\"action\\":" action ",\\"reason\\":" reason "}}"\n'
            f'action ::= "\\"" abody "\\""\nabody ::= {alts}\n'
            f'reason ::= "\\"" [A-Za-z ,.]{{1,{int(max_len)}}} "\\""\n')


def parse_reply(raw, keys):
    """a model's reply -> (dict of exactly `keys` with text values, '') or (None, why)"""
    try:
        d = json.loads(raw)
    except (ValueError, TypeError):
        return None, "the reply is not JSON"
    if not (isinstance(d, dict) and set(d) == set(keys) and all(isinstance(d[k], str) for k in keys)):
        return None, f"the reply is not an object with exactly {list(keys)}"
    return d, ""


# ------------------------------------------------------------------ the file
def dumps_line(rec):
    return json.dumps(rec, sort_keys=True, ensure_ascii=False, separators=(",", ":"))


def _ours(path):
    """a file this tool may replace: it does not exist, is empty, or starts with one of our own records"""
    if not os.path.exists(path):
        return True
    if not os.path.isfile(path):
        return False
    with open(path, encoding="utf-8", errors="replace") as fh:
        first = fh.readline().strip()
    if not first:
        return True
    try:
        return json.loads(first).get("schema") == SCHEMA
    except (ValueError, AttributeError):
        return False


def write_proposals(path, records, schema, profiles):
    """Write the records, one canonical JSON line each, atomically.  Refuses: a destination the guards forbid; a file that is not ours; any record that fails `record_problems`
    (a bug in a family, never something to write anyway)."""
    why = guards.forbidden_destination(path)
    if why:
        raise ProposalError(why)
    for rec in records:
        problems = record_problems(rec, schema, profiles.get(rec.get("insurer")) if isinstance(rec, dict) else None)
        if problems:
            raise ProposalError(f"record {rec.get('code') if isinstance(rec, dict) else '?'}: {problems[0]} (and {len(problems) - 1} more)")
    if not _ours(path):
        raise ProposalError(f"{path} exists and is not a proposals file of this tool: it is not overwritten")
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".proposals-", suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            for rec in records:
                fh.write(dumps_line(rec) + "\n")
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def read_proposals(path):
    """the records of a proposals file (each line must be a record of this schema)"""
    out = []
    try:
        with open(path, encoding="utf-8") as fh:
            lines = fh.read().split("\n")
    except (OSError, UnicodeError) as e:
        raise ProposalError(f"{path} cannot be read ({e})")
    for n, line in enumerate(lines, 1):
        if not line.strip():
            continue
        try:
            rec = json.loads(line)
        except ValueError:
            raise ProposalError(f"{path}, line {n}, is not JSON: this is not a proposals file")
        if not (isinstance(rec, dict) and rec.get("schema") == SCHEMA):
            raise ProposalError(f"{path}, line {n}, is not a {SCHEMA} record: this is not a proposals file")
        out.append(rec)
    return out


def summarize(records):
    """{tier: n, family: n, source: n, model_used: n} of a list of records"""
    out = {"records": len(records), "tier": {}, "family": {}, "source": {}, "model_used": 0}
    for r in records:
        for field in ("tier", "family", "source"):
            out[field][r[field]] = out[field].get(r[field], 0) + 1
        out["model_used"] += 1 if r["model"].get("used") else 0
    return out


# ------------------------------------------------------------------ what a family may read
class Context:
    """Everything a family reads, each loaded once and only when asked for.  Every part can be replaced (the tests do): rules_factory(insurer) -> a grid_core.rules.Rules (approved entries only),
    profile_loader(insurer), master_loader(profile, kind) -> (names, provenance), gd_loader() -> the Go Digit module, model_factory() -> a started server (an object with .chat and .model_id),
    today() -> the date the age of a master file is measured from."""

    def __init__(self, rules_factory=None, schema=None, profile_loader=None, master_loader=None, gd_loader=None, model_factory=None, today=None):
        self.today = today or datetime.date.today
        self.rules_factory = rules_factory or self._default_rules
        self._schema = schema
        self.profile_loader = profile_loader or schema_ref.load_profile
        self.master_loader = master_loader or schema_ref.load_master_names
        self.gd_loader = gd_loader or (lambda: __import__("common").load_converter("godigit_agency_to_config.py"))
        self.model_factory = model_factory
        self._profiles, self._rules, self._masters, self._gd, self._model = {}, {}, {}, None, None
        self.model_error = ""
        self.model_calls, self.model_seconds = 0, 0.0

    @staticmethod
    def _default_rules(insurer):
        if ROOT not in sys.path:
            sys.path.insert(0, ROOT)
        from grid_core import rules
        return rules.Rules.load(insurer)

    @property
    def schema(self):
        if self._schema is None:
            self._schema = schema_ref.MasterSchema.load()
        return self._schema

    def profile(self, insurer):
        if insurer not in self._profiles:
            self._profiles[insurer] = self.profile_loader(insurer)
        return self._profiles[insurer]

    def rules(self, insurer):
        if insurer not in self._rules:
            self._rules[insurer] = self.rules_factory(insurer)
        return self._rules[insurer]

    def resolver_of(self, category):
        """what the registry's taxonomy says to do with a category ('attempt: ...' or 'skip: ...'); '' when it has no entry"""
        return str(((self.rules(None).categories or {}).get(category) or {}).get("resolver", ""))

    def examples(self, insurer, section, actions=None, near="", k=6):
        return schema_ref.approved_examples(self.rules(insurer), section, actions, near, k)

    def master(self, insurer, kind):
        """({name: entries}, provenance) of the master, or None when it cannot be read (the reason is kept in `master_error`)"""
        key = (insurer, kind)
        if key not in self._masters:
            try:
                self._masters[key] = self.master_loader(self.profile(insurer), kind) + (None,)
            except schema_ref.MasterUnavailable as e:
                self._masters[key] = (None, None, str(e))
        names, prov, why = self._masters[key]
        return (names, prov) if names is not None else (None, why)

    def gd(self):
        if self._gd is None:
            self._gd = self.gd_loader()
        return self._gd

    def close(self):
        """stop the model server (idempotent)"""
        m, self._model = self._model, None
        if m is not None and hasattr(m, "stop"):
            m.stop()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def model(self):
        """the started local model, or None (no model asked for, or it could not be started: model_error says why)"""
        if self._model is None and self.model_factory is not None and not self.model_error:
            try:
                self._model = self.model_factory()
            except Exception as e:
                self.model_error = f"{type(e).__name__}: {str(e)[:300]}"
        return self._model

    def ask(self, msgs, grammar, max_tokens=200):
        """one reply of the model under a grammar -> the reply dict, or None when there is no (working) model; counts the calls and the seconds"""
        m = self.model()
        if m is None:
            return None
        try:
            reply = m.chat(msgs, grammar=grammar, max_tokens=max_tokens)
        except Exception as e:                                   # a dead server is not asked again: every later cluster says why it had no model
            self.model_error = f"{type(e).__name__}: {str(e)[:300]}"
            self.close()
            return None
        self.model_calls += 1
        self.model_seconds += float(reply.get("seconds") or 0)
        return reply

    def model_record(self, reply=None, why=""):
        """the `model` field of a record"""
        if reply is None:
            return {"used": False, "why": why or self.model_error or "no model was asked"}
        m = self._model
        return {"used": True, "id": getattr(m, "model_id", ""), "sha256": (getattr(m, "entry", None) or {}).get("sha256", ""), "seconds": reply.get("seconds"),
                "prompt_tokens": reply.get("prompt_tokens"), "completion_tokens": reply.get("completion_tokens"), "reply": reply.get("text", "")}
