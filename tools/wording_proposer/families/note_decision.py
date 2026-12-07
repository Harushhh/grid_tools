"""note_decision - what to do with a note the converter could not apply (any insurer): keep it flagged, leave it out, or call it explained by an earlier decision.

The order of the gates is the safety of this family, and it is all code:
  1. a note that touches a rate, a limit, a band, a make, a place or a date (guards.risk_of: wide on purpose) is NEVER decided here and no model is asked: escalate_to_code;
  2. only then is the local model asked, with the insurer's own approved standing notes as the worked examples, and it can only answer with one of three actions and one short sentence of letters;
  3. a sentence that talks about rates, an action outside the three, an unreadable reply, a dead server: escalate_to_code;
  4. `ignore` and `explain` make the converters STOP flagging the note, so they are proposed only when an approved precedent of the same action is very close to this note, and are never above medium;
  5. `keep_flagged` hides nothing; it reaches `high` only when an approved precedent of the same action backs it.
Whatever is proposed is a candidate entry for the approval page of Phase 4: nothing here is written into the registry."""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import core
import guards
import schema_ref

NAME = "note_decision"
ACTIONS = ("keep_flagged", "ignore", "explain")          # keep_flagged first: the only action that cannot hide a flag
MAX_NOTE = 600                                           # a longer note is a paragraph of terms: it is not a data decision
PRECEDENT_MIN = 0.6                                      # how close (word overlap) an approved note must be to count as a precedent
SHOTS = 6
SYSTEM = (
    "You help a person who turns an insurer's grid into an upload file. A converter met ONE note it cannot apply, so it flagged the rows. "
    "Decide what the person should do with the note and answer with JSON only: {\"action\":\"...\",\"reason\":\"...\"}. "
    "Actions: keep_flagged = a person must keep seeing this note (choose it whenever you are not sure); "
    "ignore = the note changes nothing in the upload and may be left out; "
    "explain = an earlier decision shown in the examples already explains the note. "
    "Write the reason as one short plain sentence without any digit or percent sign. "
    "Choose ignore or explain only when an example above is clearly about the same kind of note."
)


def matches(cluster):
    return True                                          # the family of last resort: everything that is not a CD1 text, a name or a skipped category


def _precedents(ctx, insurer, note):
    """[(similarity, example)] of the approved standing notes nearest to the note, nearest first"""
    found = ctx.examples(insurer, "standing_notes", ACTIONS, note, SHOTS)
    return [(schema_ref.similarity(note, e["text"]), e) for e in found]


def _shots(found):
    out = []
    for _, e in found:
        user = e["text"][:300]
        answer = json.dumps({"action": e["action"], "reason": core.clean_reason(e["explanation"])}, separators=(",", ":"))
        out.append((user, answer))
    return out


def triage(cluster, ctx):
    insurer, note = cluster["insurer"], cluster["example"]
    profile = core._profile_of(ctx, cluster)
    evidence = {"category": cluster["category"], "resolver": ctx.resolver_of(cluster["category"])}

    def escalate(reasons, model=None, source="guard", **more):
        return core.escalation(cluster, reasons, NAME, source, dict(evidence, **more), model, profile)

    hits = guards.risk_hits(note)
    if hits:
        return escalate(["risk:" + k for k in hits], risk_words=hits)
    if len(note) > MAX_NOTE:
        return escalate(["note_too_long"], length=len(note))
    found = _precedents(ctx, insurer, note)
    reply = ctx.ask(core.chat_messages(SYSTEM, _shots(found), note), core.decision_grammar(ACTIONS), max_tokens=120)
    if reply is None:
        return escalate(["no_model_available"], ctx.model_record(None))
    model = ctx.model_record(reply)
    got, why = core.parse_reply(reply.get("text", ""), ("action", "reason"))
    if got is None or got["action"] not in ACTIONS:
        return escalate(["model_reply_unreadable"], model, why=why or f"action {got['action']!r} is not one of {ACTIONS}")
    action, reason = got["action"], got["reason"].strip()
    said = guards.reply_risk(reason)
    if said:
        return escalate(["model_reason_risk:" + k for k in said], model, reason_rejected=reason[:200])
    best = max(found, key=lambda p: (p[0], p[1]["id"]), default=None)
    same = [p for p in found if p[1]["action"] == action and p[0] >= PRECEDENT_MIN]
    precedent = max(same, key=lambda p: (p[0], p[1]["id"]), default=None)
    if action != "keep_flagged" and precedent is None:
        return escalate(["silencing_without_precedent"], model, proposed_action=action, nearest_precedent=(None if best is None else {"id": best[1]["id"], "action": best[1]["action"], "similarity": round(best[0], 2)}))
    explanation = ("Proposed by the local-model triage and not yet approved. The model's reason: " + reason.rstrip(".") + ". "
                   + (f"Closest approved precedent: {precedent[1]['id']} ({precedent[1]['action']}, similarity {precedent[0]:.2f})." if precedent else "No approved precedent of this action was close enough."))
    entry = {"section": "standing_notes", "data": {"action": action, "text": note}, "explanation": explanation}
    evidence.update(precedent=None if precedent is None else {"id": precedent[1]["id"], "action": precedent[1]["action"], "similarity": round(precedent[0], 2)}, examples_shown=len(found))
    return core.propose(ctx, cluster, NAME, action, entry, ["remarks"], "model", verified=precedent is not None, agrees=precedent is not None, evidence=evidence, model=model)
