"""alias_candidate - a RTO or make group name the converter could not find in the portal's master ("new_vehicle_makes 'X' is not in the make / model master").

Guardrail 6 of CLAUDE.md: the master is the authority and a name it lacks is flagged, never replaced by a guess.  So a candidate is made only when the master HAS a group that is the same name written
differently - the same name once capitals, spaces, underscores, hyphens and '&' are ignored (`squash`, which keeps what tells groups apart: comparison signs, '+', '%' and a mark between two
digits).  Everything else is not an alias but a group somebody has to create:
  * no such group, or more than one: escalate_to_code (the nearest spellings are shown to the person, never proposed);
  * a name of an RTO column the person types into the grid (Go Digit, Shriram): used exactly as typed, never questioned, so nothing is proposed;
  * the converter's own note may carry a hint ("the master spells it 'Y'"): that is a second reader that needs no model; the local model is asked only to be the second reader when there is none
    (is this the same group, same / different), and its 'different' only lowers the tier.
`high` = the master has the group, and a second reader agrees, and the master file is not old; an old master file caps a proposal at medium (the group may have been renamed since)."""
import datetime
import difflib
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import core
import schema_ref

NAME = "alias_candidate"
KIND_OF = {"new_rto_list": "rto", "new_vehicle_makes": "makes"}
STALE_DAYS = 31                                          # a master export older than this may not be the portal's list any more
SYSTEM = (
    "You compare two names of vehicle groups or RTO groups of an insurance portal. Answer with JSON only: {\"answer\":\"same\"} when both names are the same group written differently "
    "(only capital letters, spaces, underscores, hyphens or an ampersand differ), otherwise {\"answer\":\"different\"}. If a letter, a word or a number differs, answer different."
)
GENERIC_SHOTS = (                                        # how the question is put; the names are made up, no insurer's data
    ("grid name: SAMPLE_BRAND_A_B\nmaster name: sample brand a b", '{"answer":"same"}'),
    ("grid name: SAMPLE_BRAND_A\nmaster name: SAMPLE_BRAND_A_PLUS", '{"answer":"different"}'),
)

_COLS = r"(?P<col>new_rto_list|new_vehicle_makes)"
_LABEL = r"(?P<label>RTO master|make / model master)"
_ONE = re.compile(rf"^{_COLS} '(?P<name>.+?)' is not in the {_LABEL}(?: \((?P<hints>.*)\))?$", re.S)
_MANY = re.compile(rf"^{_COLS} has the name\(s\) (?P<names>.+?) \(in '(?P<value>.*?)'\) that are not in the {_LABEL}(?: \((?P<hints>.*)\))?$", re.S)
_HINT = re.compile(r"'(?P<name>[^']+)' - the master spells it '(?P<near>[^']+)'")


_PARTS = re.compile(r"[a-z0-9]+|[<>=+%]|[^a-z0-9<>=+%]+")
_KEPT = re.compile(r"[a-z0-9]+|[<>=+%]")                    # letters, digits, and the signs that change which vehicles or places a group holds


def squash(name):
    """a name as it reads, to ask 'is this the same group written differently?': capitals, spaces, underscores, hyphens and punctuation are ignored ('&' reads as 'and'), but never what tells
    two groups apart - '<', '>', '=', '+' and '%' stay, and so does a mark between two digits ('2.5T' is not '25T', '1_2' is not '12')"""
    parts = _PARTS.findall(str(name).lower().replace("&", "and"))
    out = []
    for i, part in enumerate(parts):
        if _KEPT.fullmatch(part):
            out.append(part)
        elif out and i + 1 < len(parts) and out[-1][-1].isdigit() and parts[i + 1][0].isdigit():
            out.append(re.sub(r"[\s_]+", "", part) or "_")
    return "".join(out)


def parse(note):
    """the note of the shared engine's name check -> {col, kind, names, hints} or None (a note of any other shape is not this family's)"""
    m = _ONE.match(note)
    names = None
    if m:
        names = [m.group("name")]
    else:
        m = _MANY.match(note)
        if m:
            names = [n for n in re.split(r"'\s*,\s*'", m.group("names").strip().strip("'")) if n]
    if not m or not names:
        return None
    hints = {h.group("name"): h.group("near") for h in _HINT.finditer(m.group("hints") or "")}
    return {"col": m.group("col"), "kind": KIND_OF[m.group("col")], "names": names, "hints": hints}


def matches(cluster):
    return parse(cluster["example"]) is not None


def _shots(ctx, insurer, name, target):
    out = list(GENERIC_SHOTS)
    for e in ctx.examples(insurer, "aliases", ("map",), name, 3):
        if e["text"] and e["to"]:
            out.append((f"grid name: {e['text']}\nmaster name: {e['to']}", '{"answer":"same"}'))
    return out


def triage(cluster, ctx):
    insurer, note = cluster["insurer"], cluster["example"]
    p = parse(note)
    profile = core._profile_of(ctx, cluster)
    evidence = {"category": cluster["category"], "resolver": ctx.resolver_of(cluster["category"]), "column": p["col"], "names_in_note": p["names"]}

    def escalate(reasons, model=None, **more):
        return core.escalation(cluster, reasons, NAME, "guard", dict(evidence, **more), model, profile)

    if len(p["names"]) != 1:
        return escalate(["several_names_in_one_note"])
    name, kind = p["names"][0], p["kind"]
    if kind == "rto" and profile is not None and profile.rto_as_typed:
        return escalate(["rto_name_used_exactly_as_typed"], why="the RTO column of this insurer's grid is the person's own: a name in it is never questioned (2 Dec 2026)")
    if not re.search(r"[A-Za-z0-9]", name):
        return escalate(["unusable_name"])
    names, prov = ctx.master(insurer, kind)
    if names is None:
        return escalate(["master_unavailable"], why=prov)
    evidence["master"] = prov
    candidates = sorted(n for n in names if squash(n) == squash(name) and n != name)
    nearest = difflib.get_close_matches(name, list(names), n=3, cutoff=0.6)
    if not candidates:
        return escalate(["group_missing_in_master"], nearest_names=nearest,
                        why=("the portal's master has no group of this name: a person creates the group there" if prov.get("source") == "api" else
                             "the exported master workbook has no group of this name: check the portal, and a person creates the group there if it is missing"))
    if len(candidates) > 1:
        return escalate(["ambiguous_master_names"], candidates=candidates[:5])
    target = candidates[0]
    caps = []
    try:
        age = (ctx.today() - datetime.date.fromisoformat(prov["modified"])).days
    except (KeyError, ValueError, TypeError):
        age = None
    evidence["master_age_days"] = age
    if age is None or age > STALE_DAYS:
        caps.append("master_file_old_or_undated")
    hint = p["hints"].get(name)
    evidence["converter_hint"] = hint
    agrees, model = hint == target, None
    if not agrees:                                       # no second reader yet: ask the local model, if there is one
        reply = ctx.ask(core.chat_messages(SYSTEM, _shots(ctx, insurer, name, target), f"grid name: {name}\nmaster name: {target}"), core.choice_grammar(["same", "different"], key="answer"), max_tokens=24)
        if reply is not None:
            model = ctx.model_record(reply)
            got, _ = core.parse_reply(reply.get("text", ""), ("answer",))
            if got is not None and got["answer"] == "same":
                agrees = True
            else:
                caps.append("second_reader_did_not_confirm")
    second = "the converter's own hint" if hint == target else ("the local model said same" if agrees else "none")
    explanation = (f"Proposed by the local-model triage and not yet approved. The master spells it '{target}'; the grid's '{name}' differs from it only in capitals, separators or '&'. "
                   f"Second reader: {second}. Master file {prov.get('file', '?')} dated {prov.get('modified', '?')}.")
    entry = {"section": "aliases", "data": {"action": "map", "name_kind": kind, "from": name, "to": target}, "explanation": explanation}
    evidence["target"] = target
    return core.propose(ctx, cluster, NAME, "map", entry, [p["col"]], "rules", verified=True, agrees=agrees, caps=caps, evidence=evidence, model=model, identity=target)
