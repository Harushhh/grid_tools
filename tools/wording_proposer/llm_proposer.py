"""The local model as a PROPOSER for the CD1 texts the grammar refuses: text -> a proposal (token spans) or None.  Phase B of the user's local-model plan (25 Nov 2026).

What the model is allowed to do is small on purpose, and every limit is enforced by code, not by asking nicely:

  * it sees ONLY the unseen text, a fixed instruction and a few worked examples (never a payout cell, never a number of the sheet);
  * its reply is forced by a grammar (GBNF) to be JSON in which every string is an exact piece of the text, so it can neither invent a phrase nor write a number that is not in the text;
  * the pieces are turned into token spans by Python, left to right, and the span proposal goes through the same four checks (cd1_prove) as any other proposal: a piece that is not ONE phrase of the
    grammar, a word left over, groups out of order, a clean re-read that differs - every one of them refuses the text;
  * "not sure" is an answer ({"groups": []}) and it leaves the text flagged exactly as today.

A model can therefore only choose HOW to cut a text into phrases the grammar already knows (see baseline_cd1.py: that is also the ceiling).  Nothing here is used by a conversion run."""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

HERE = os.path.dirname(os.path.abspath(__file__))
EXAMPLES = os.path.join(HERE, "examples_cd1.json")
WINDOW = 18                      # the longest piece the model may name, in tokens (the longest phrase of the grammar has 17)
MAX_CANDIDATES = 1200            # a text with more pieces than this is not sent to a model (the grammar would be too big): it stays flagged

SYSTEM = (
    "You split ONE Go Digit CD1 discount text into groups. A group is one cap (a maximum discount such as \"80%\" or \"0-60%\") together with the age phrases it applies to "
    "(such as \"New\", \"1yr\", \"2-5yr\", \"6yr+\", \"Age 0\"). Answer with JSON only, in this form: {\"groups\":[{\"ages\":[\"...\"],\"cap\":\"...\"}]}. "
    "Every string you write must be copied exactly, character for character, from the text; never write anything that is not in the text and never change a number. "
    "Put the groups in the order they appear in the text, and each age phrase only once. "
    "If you are not sure how to split the text, answer {\"groups\":[]}."
)


def candidates(t, toks, gd, window=WINDOW):
    """every token-aligned piece of the text of at most `window` tokens that neither starts nor ends on a separator mark -> {piece: [(first token, end token), ...]}"""
    out = {}
    marks = gd.CD1_FILLER_MARKS
    n = len(toks)
    for a in range(n):
        if t[toks[a][0]:toks[a][1]] in marks:
            continue
        for b in range(a + 1, min(n, a + window) + 1):
            if t[toks[b - 1][0]:toks[b - 1][1]] in marks:
                continue
            out.setdefault(t[toks[a][0]:toks[b - 1][1]], []).append((a, b))
    return out


def literal(s):
    """a GBNF string literal that produces the JSON-escaped form of s (a quote or a backslash of the text must be escaped twice: once for JSON, once for the grammar)"""
    body = json.dumps(s, ensure_ascii=False)[1:-1]
    return '"' + body.replace("\\", "\\\\").replace('"', '\\"') + '"'


def grammar(pieces):
    """the GBNF grammar of the only replies the model may give: {"groups":[{"ages":[piece,...],"cap":piece},...]}, a piece being one of `pieces` (or no group at all)"""
    alts = " | ".join(literal(s) for s in sorted(pieces, key=lambda s: (-len(s), s)))
    return ('root ::= "{\\"groups\\":[" (group ("," group)*)? "]}"\n'
            'group ::= "{\\"ages\\":[" phrase ("," phrase)* "],\\"cap\\":" phrase "}"\n'
            'phrase ::= "\\"" body "\\""\n'
            f"body ::= {alts}\n")


def compact(groups):
    return json.dumps({"groups": groups}, ensure_ascii=False, separators=(",", ":"))


def messages(system, examples, text):
    out = [{"role": "system", "content": system}]
    for ex in examples:
        out.append({"role": "user", "content": ex["text"]})
        out.append({"role": "assistant", "content": compact(ex["groups"])})
    out.append({"role": "user", "content": text})
    return out


def parse(raw):
    """the model's reply -> ([{"ages": [str], "cap": str}], "") or (None, why)"""
    try:
        d = json.loads(raw)
    except ValueError:
        return None, "the reply is not JSON"
    groups = d.get("groups") if isinstance(d, dict) else None
    if not isinstance(groups, list):
        return None, "the reply has no list of groups"
    if not groups:
        return None, "the model said it is not sure"
    clean = []
    for g in groups:
        if not (isinstance(g, dict) and isinstance(g.get("ages"), list) and g["ages"] and all(isinstance(x, str) for x in g["ages"]) and isinstance(g.get("cap"), str)):
            return None, "a group has the wrong shape"
        clean.append({"ages": list(g["ages"]), "cap": g["cap"]})
    return clean, ""


def to_proposal(gd, groups, cands):
    """the pieces -> token spans, group after group, each piece at its leftmost place after the previous group that no other piece of its group occupies -> (proposal, "") or (None, why).
    Only a PLACE is chosen here; whether the pieces are phrases and whether they cover the text is for the four checks."""
    start, out = 0, []
    for g in groups:
        taken = []
        for s in g["ages"] + [g["cap"]]:
            spot = next(((a, b) for a, b in cands.get(s, []) if a >= start and all(b <= x or a >= y for x, y in taken)), None)
            if spot is None:
                return None, f"the piece {s!r} cannot be placed after the previous group"
            taken.append(spot)
        out.append({"ages": [list(p) for p in sorted(taken[:-1])], "cap": list(taken[-1])})
        start = max(b for _, b in taken)
    return {"schema": gd.CD1_RULES_SCHEMA, "groups": out}, ""


def spans_to_groups(t, toks, proposal):
    """a proposal (token spans) back into pieces of text: how the worked examples are written down"""
    piece = lambda p: t[toks[p[0]][0]:toks[p[1] - 1][1]]
    return [{"ages": [piece(a) for a in g["ages"]], "cap": piece(g["cap"])} for g in proposal["groups"]]


class LlmProposer:
    """text -> proposal | None, for score_cd1.score; every call is kept in `records` (the reply, the seconds, the tokens, why a text was not proposed)"""

    def __init__(self, server, gd, examples, system=SYSTEM):
        self.server, self.gd, self.examples, self.system = server, gd, examples, system
        self.records = []

    def __call__(self, text):
        t, toks = self.gd.cd1_tokens(text)
        rec = {"text": text}
        self.records.append(rec)
        if not toks:
            rec["why"] = "empty text"
            return None
        cands = candidates(t, toks, self.gd)
        if len(cands) > MAX_CANDIDATES:
            rec["why"] = f"the text has {len(cands)} pieces: too long for the model path"
            return None
        reply = self.server.chat(messages(self.system, self.examples, t), grammar=grammar(cands))
        rec.update(raw=reply["text"], field=reply.get("field", "content"), seconds=reply["seconds"], prompt_tokens=reply["prompt_tokens"], completion_tokens=reply["completion_tokens"])
        groups, why = parse(reply["text"])
        if groups is None:
            rec["why"] = why
            return None
        proposal, why = to_proposal(self.gd, groups, cands)
        rec["why"] = why
        return proposal


def load_examples(path=EXAMPLES):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)["examples"]
