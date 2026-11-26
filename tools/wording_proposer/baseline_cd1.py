"""The deterministic baseline: what the closed vocabulary alone can decide for a CD1 text - no model.

It lists EVERY way to cut a text into age phrases and cap phrases that the grammar knows (CD1_AGE_WORDS / CD1_CAPS), with only separators and filler words left over, pairs the phrases into groups,
and keeps the pairings that pass all four checks (cd1_prove).  A text is READ only when every surviving pairing gives the same eight slots; two different readings = AMBIGUOUS (a person decides, nothing
is guessed); none = REFUSED.  A model can never beat this ceiling: whatever it proposes has to pass the same four checks.

Caveat that goes with every number from this file: the vocabulary was written by looking at the real wordings, so the baseline's coverage on them is optimistic - it is a ceiling, not an estimate of
what the next month's new wordings will do."""
import itertools

import common

PHRASE_WINDOW = 24            # the longest phrase (the NCB text) has 17 tokens
SEQUENCE_LIMIT = 4000         # more ways to cut one text than this = refused as too ambiguous
MAX_TOKENS = 100              # a longer text is refused: the longest real wording has 51 tokens, and the time of the enumeration grows steeply (143 tokens 0.2 s, 179 tokens 4 s, 540 tokens minutes)


def phrases(gd, t, toks):
    """every span of the text that is ONE age phrase ('A') or ONE cap phrase ('C') of the grammar, found the way cd1_lex finds them (each regex run at the start of a token, on the WHOLE text, so its
    look-aheads see what follows) -> {start token: [(kind, end token)]}"""
    ends = {end: i + 1 for i, (_, end) in enumerate(toks)}
    by_start = {}
    for a, (start, _) in enumerate(toks):
        colon = a >= 2 and t[toks[a - 1][0]:toks[a - 1][1]] == ":"
        found = set()
        for tag, table in (("A", gd.CD1_AGE_WORDS), ("C", gd.CD1_CAPS)):
            for _, rx in table:
                m = rx.match(t, start)
                b = ends.get(len(t[:m.end()].rstrip())) if m else None
                if b and b > a:
                    found.add((tag, b))
        m = gd.CD1_BARE.match(t, start) if colon else None
        b = ends.get(len(t[:m.end()].rstrip())) if m else None
        if b and b > a:
            found.add(("C", b))
        for tag, b in sorted(found):
            end = toks[b - 1][1]
            ok = gd.cd1_age_phrase(t, start, end) is not None if tag == "A" else gd.cd1_cap_phrase(t, start, end, colon)[0] is not None
            if ok:
                by_start.setdefault(a, []).append((tag, b))
    return by_start


def sequences(t, toks, by_start, gd):
    """every way to cover the tokens with phrases and fillers -> ([[(kind, a, b)]], overflowed)"""
    n, memo, over = len(toks), {}, [False]
    filler = [t[a:b] in gd.CD1_FILLER_MARKS or t[a:b].lower() in gd.CD1_FILLER_WORDS for a, b in toks]

    def go(i):
        if i == n:
            return [[]]
        if i in memo:
            return memo[i]
        res = []
        if filler[i]:
            res.extend(go(i + 1))
        for kind, b in by_start.get(i, []):
            res.extend([(kind, i, b)] + rest for rest in go(b))
        if len(res) > SEQUENCE_LIMIT:
            over[0] = True
            res = res[:SEQUENCE_LIMIT]
        memo[i] = res
        return res

    return go(0), over[0]


def groupings(seq):
    """every way to pair the phrases of one sequence into groups (ages + one cap, the ages before or after the cap) -> [proposal groups]"""
    kinds = [k for k, _, _ in seq]
    caps = [i for i, k in enumerate(kinds) if k == "C"]
    if not caps or "A" not in kinds:
        return []
    span = lambda i: [seq[i][1], seq[i][2]]
    first, last = caps[0], caps[-1]
    gaps =[list(range(caps[j] + 1, caps[j + 1])) for j in range(len(caps) - 1)]             # the ages between two caps
    out = []
    for cut in itertools.product(*[range(len(g) + 1) for g in gaps]):                         # how many of them belong to the cap before
        ages = [[] for _ in caps]
        ages[0].extend(range(0, first))                                                       # ages before the first cap
        ages[-1].extend(range(last + 1, len(seq)))                                            # ages after the last cap
        for j, (g, k) in enumerate(zip(gaps, cut)):
            ages[j].extend(g[:k])
            ages[j + 1].extend(g[k:])
        if any(not a for a in ages):
            continue
        out.append([{"ages": [span(i) for i in sorted(a)], "cap": span(c)} for a, c in zip(ages, caps)])
    return out


def valid_proposals(gd, text, cells=None):
    """every proposal (a way to cut the text into phrases and to pair them into groups) that passes the four checks, WITH the row's payout cells when it has them, in the order found
    -> ([(show, slots, proposal)], why, overflowed).  why = what the checks last said when there is none (or why nothing was tried); overflowed = the text is too long or has more ways to be cut than
    SEQUENCE_LIMIT: nothing is decided"""
    t, toks = gd.cd1_tokens(text)
    if not toks:
        return [], "empty text", False
    if len(toks) > MAX_TOKENS:
        return [], f"the wording is too long for the rules to read ({len(toks)} pieces, the limit is {MAX_TOKENS}): a person must read it", True
    seqs, over = sequences(t, toks, phrases(gd, t, toks), gd)
    if over:
        return [], "too many ways to cut the text", True
    found, why, grouped = [], "no way to cut the text into known phrases", False
    for seq in seqs:
        for groups in groupings(seq):
            grouped = True
            prop = {"schema": gd.CD1_RULES_SCHEMA, "groups": groups}
            slots, w = gd.cd1_prove(text, prop, cells)
            if slots is None:
                why = w
            else:
                found.append((common.show(gd, slots), slots, prop))
    if not found and seqs and not grouped:
        why = "the text names no age group (one cap for every age is the grammar's own job)"
    return found, why, False


def all_readings(gd, text):
    """every DIFFERENT reading the four checks accept for the text, by the enumeration above -> (readings, why, overflowed).  readings = {the eight slots as the tables write them: the first proposal that
    gives them}, in the order found; why = what the checks last said when there is no reading (or why nothing was tried); overflowed = more ways to cut the text than SEQUENCE_LIMIT, nothing is decided.
    This is the answer for ONE text: what it is read as.  A RULE is for a whole pattern - see all_structures"""
    valid, why, over = valid_proposals(gd, text)
    found = {}
    for show, _, prop in valid:
        found.setdefault(show, prop)
    return found, why, over


def content_tokens(gd, t, toks, span):
    """the pieces of a phrase that carry its meaning: the filler words and the separator marks are left out, so 'for age 6+ years' and '6+ years' have the same content"""
    out = set()
    for i in range(span[0], span[1]):
        s = t[toks[i][0]:toks[i][1]]
        if s not in gd.CD1_FILLER_MARKS and s.lower() not in gd.CD1_FILLER_WORDS:
            out.add(i)
    return frozenset(out)


def grouping_signature(gd, t, toks, prop):
    """WHICH age phrases go with WHICH limit, whatever filler words sit inside the phrases and however a range ('0-5 years') is cut into phrases"""
    return frozenset((frozenset().union(*(content_tokens(gd, t, toks, a) for a in g["ages"])), content_tokens(gd, t, toks, g["cap"])) for g in prop["groups"])


def phrase_count(prop):
    return sum(len(g["ages"]) + 1 for g in prop["groups"])


def all_structures(gd, text, cells=None):
    """every DIFFERENT reading of the text AS A RULE would apply it -> ([dict(show, slots, proposal)], why, overflowed).  A rule is stored for the pattern (the text with its numbers blanked) and then read
    with the numbers of every wording of that pattern, so two proposals that group the age phrases differently are two readings EVEN WHEN this wording's numbers happen to make their limits equal
    (two limits of 70% hide the difference between '0-1yr, 2-5yr | 6yr+' and '0-1yr | 2-5yr, 6yr+' that a wording with 70% and 80% shows).  Proposals with the same limits AND the same grouping differ only
    in filler words or in how a range is cut into phrases: they are one reading, and the proposal kept is the one with the fewest phrases (the longest-match cut the grammar's own lexer makes)"""
    valid, why, over = valid_proposals(gd, text, cells)
    t, toks = gd.cd1_tokens(text)
    index, out = {}, []
    for show, slots, prop in valid:
        key = (show, grouping_signature(gd, t, toks, prop))
        if key not in index:
            index[key] = len(out)
            out.append(dict(show=show, slots=slots, proposal=prop))
        elif phrase_count(prop) < phrase_count(out[index[key]]["proposal"]):
            out[index[key]] = dict(show=show, slots=slots, proposal=prop)
    return out, why, over


def solve(gd, text, cells=None):
    """-> dict(status = 'read' | 'ambiguous' | 'refused', proposal, slots, why, readings): the baseline's answer for one CD1 text"""
    found, why, _ = all_readings(gd, text)
    if not found:
        return dict(status="refused", why=why, proposal=None, slots=None, readings=0)
    if len(found) > 1:
        return dict(status="ambiguous", why=f"{len(found)} different readings", proposal=None, slots=None, readings=len(found))
    prop = next(iter(found.values()))
    slots, w = gd.cd1_prove(text, prop, cells)
    if slots is None:
        return dict(status="refused", why=w, proposal=None, slots=None, readings=1)
    return dict(status="read", why="", proposal=prop, slots=slots, readings=1)


def proposer(gd):
    """the baseline as a proposer for score_cd1: text -> a proposal (token spans) or None"""
    return lambda text: solve(gd, text)["proposal"]
