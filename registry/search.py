"""Hybrid search over the rule registry - SUGGESTIONS ONLY.

Word search (BM-25 over this module's own tokens, so codes, names and numbers match exactly), meaning search (vectors from the embedder the caller passes in) and reciprocal rank
fusion to merge the two rankings.  Without an embedder the search is word-only and says so.  This package reaches no network: the local model's client is
tools/wording_proposer/embedder.py, and the command line is tools/approval/search_rules.py.

SAFETY: nothing here writes or applies a rule.  grid_core, the converters and the queue's decide step never import this module: a run silences or answers only by exact (folded) wording.
A suggestion whose numbers, comparisons or scope words differ from the text asked about carries those differences, so an opposite condition is not taken for the same one.
"""
import collections
import hashlib
import json
import math
import os
import re

from registry import registry as rules_registry

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

MODES = ("hybrid", "word", "meaning")
RRF_K = 60
POOL = 50                                             # how deep each ranking goes into the merge
RULING_SECTIONS = ("standing_notes", "aliases", "qa_overrides")      # what a person decided; wording_rules are sorting patterns, not rulings
ASKS = ("<", ">", "<=", ">=", "upto", "after", "before", "not", "without", "except", "only", "declined", "allowed", "less", "extra", "zero")

# ------------------------------------------------------------------------------------------------ the number and polarity guard
_UNITS = ((r"%|percent(?:age)?", "%"), (r"\+", "+"), (r"years?|yrs?", "yr"), (r"months?|mths?", "month"), (r"days?", "day"), (r"tonn?es?|tons?|t", "t"), (r"cc", "cc"), (r"kgs?", "kg"),
          (r"gvw", "gvw"), (r"seaters?|seats?", "seat"), (r"lakhs?|lacs?", "lakh"), (r"kw", "kw"))
_NUMBER = r"(?<![a-z0-9.])(?P<num>[a-z]{0,3}\d+(?:\.\d+)?)(?:\s?(?P<unit>" + "|".join(u for u, _ in _UNITS) + r")(?![a-z]))?"
# (what is written, the one token it stands for) - the longer phrase before the shorter one that starts it
_WORDS = (
    (r"<=|≤", "<="), (r">=|≥", ">="), (r"<", "<"), (r">", ">"),
    (r"(?<![\da-z])(?<!\d )-(?=\s?\d)", "less"), (r"(?<!\d)(?<!\d )\+(?=\s?\d)", "extra"),          # -2% is a cut, +2% an addition; MH-12, 9 - 25 and 10+ are not
    (r"not\s+allowed|not\s+permitted|not\s+applicable|disallowed|declined?|restricted|avoid\w*|negative", "declined"),
    (r"less\s+than|lower\s+than|below|under", "<"), (r"more\s+than|greater\s+than|higher\s+than|above|over|beyond|exceeding", ">"),
    (r"and\s+above|or\s+above|at\s+least|minimum|onwards", ">="), (r"up\s*-?\s*to|till|until|at\s+most|maximum", "upto"),
    (r"other\s+than|except\w*|excluding|excluded?|excl|barring", "except"), (r"without|w/o", "without"), (r"not|no|non|never", "not"), (r"only|solely|exclusively", "only"),
    (r"after|post", "after"), (r"before|prior", "before"), (r"allowed|permitted|applicable|accepted", "allowed"),
    (r"less|reduc\w*|lower|deduct\w*|decreas\w*|minus", "less"), (r"extra|additional|more|higher|increas\w*|plus|loading", "extra"), (r"zero|nil", "zero"),
    (r"petrol", "petrol"), (r"diesel", "diesel"), (r"cng", "cng"), (r"lpg", "lpg"), (r"ev|electric", "ev"), (r"third\s*party|tp", "tp"), (r"own\s+damage|od", "od"),
    (r"satp", "satp"), (r"saod", "saod"), (r"comprehensive|comp|package", "comp"), (r"new", "new"), (r"old", "old"), (r"renew\w*|roll\s*over", "renewal"), (r"ncb", "ncb"), (r"stp", "stp"),
    (r"hazardous", "hazardous"),
)


def _word_pattern(written):
    return written if written[0] in "<>≤≥(" else r"(?<![a-z0-9])(?:" + written + r")(?![a-z0-9])"


_GUARD = re.compile("|".join([f"(?P<w{i}>{_word_pattern(w)})" for i, (w, _) in enumerate(_WORDS)] + [_NUMBER]))
_UNIT_NAMES = [(re.compile(u), name) for u, name in _UNITS]


def _clean(text):
    s = str(text or "").lower().replace("–", "-").replace("—", "-")
    s = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", s)                              # 1,500 -> 1500
    return re.sub(r"(?<![a-z])(upto|above|below|after|before|over|under)(?=\d)", r"\1 ", s)      # upto3 -> upto 3


def _marked(text):
    """[(token, as written)] - the numbers, comparisons, negations and scope words of a text, in the order they are written"""
    out = []
    for m in _GUARD.finditer(_clean(text)):
        if m.lastgroup and m.lastgroup.startswith("w"):
            out.append((_WORDS[int(m.lastgroup[1:])][1], m.group(0)))
            continue
        num = m.group("num")
        if "." in num:
            num = num.rstrip("0").rstrip(".")
        unit = m.group("unit") or ""
        out.append((num + next((name for rx, name in _UNIT_NAMES if rx.fullmatch(unit)), ""), m.group(0)))
    return out


def signature(text):
    return [token for token, _ in _marked(text)]


def differences(here, there):
    """None when both texts have the same signature, else {"here": only in the first, "there": only in the second, "order": same items in another order}, quoted as written"""
    return _differ(_marked(here), _marked(there))


def _differ(a, b):
    if [t for t, _ in a] == [t for t, _ in b]:
        return None

    def quoted(items, extra):
        left, out = collections.Counter(extra), []
        for token, written in items:
            if left[token] > 0:
                left[token] -= 1
                out.append(written)
        return out
    ca, cb = collections.Counter(t for t, _ in a), collections.Counter(t for t, _ in b)
    only_here, only_there = quoted(a, ca - cb), quoted(b, cb - ca)
    return {"here": only_here, "there": only_there, "order": not only_here and not only_there}


def describe(diff):
    if diff["order"]:
        return "the same numbers and words in a different order"
    return " / ".join(part for part in (diff["here"] and f"this text: {' '.join(diff['here'])}", diff["there"] and f"the ruling: {' '.join(diff['there'])}") if part)


# The converters' own match (fold_key) ignores every number outside an RTO code or a list, and every sign: "<10 age" and ">10 age" are one note to them.  The two functions below only say so.
def folded_away(text):
    """what of a note the converters' match ignores, apart from percentages (meant to be ignored: the user, 31 Oct 2026)"""
    folded = rules_registry.fold_note(str(text or ""))
    out = ["numbers"] if re.search(r"#(?![\d.#]*\s?%)", folded) else []
    signs = r"[<>≤≥]=?\s?#|#\s?[<>≤≥]|(?<![A-Za-z0-9#])(?<!# )[+-]\s?#|#\s?\+"          # only beside a number: <sheet> is not a comparison, 1000-1500 not a sign
    return out + (["signs (< > + -)"] if re.search(signs, folded) else [])


def loose_silences(silenced, rule_texts):
    """[(note, rule, differences)] for the silenced notes whose rule states another condition: more than a percentage differs"""
    def condition(text):
        return [(t, written) for t, written in _marked(text) if not t.endswith("%")]
    out = []
    for note in silenced or []:
        key = rules_registry.fold_key(note)
        same = [r for r in rule_texts or [] if rules_registry.fold_key(r) == key]
        if same and all(_differ(condition(note), condition(r)) for r in same):
            out.append((note, same[0], _differ(condition(note), condition(same[0]))))
    return out


# ------------------------------------------------------------------------------------------------ word search
_STOP = frozenset("a an the of for to in on is are be by with and or as at it this that will shall case cases please kindly".split())


def tokens(text):
    """the words, codes and numbers of a text for word search"""
    out = []
    for t in re.findall(r"[a-z0-9]+(?:\.\d+)*[a-z]*", re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", str(text or "").lower())):
        if t in _STOP:
            continue
        out.append(t[:-1] if len(t) > 3 and t.endswith("s") and not t.endswith("ss") else t)
        number = re.fullmatch(r"(\d+(?:\.\d+)?)[a-z]+", t)                      # 7.5t is also found by 7.5
        if number:
            out.append(number.group(1))
    return out


class Bm25:
    def __init__(self, texts, k1=1.5, b=0.75):
        """texts = {id: text}"""
        self.k1, self.b = k1, b
        self.tf = {i: collections.Counter(tokens(t)) for i, t in texts.items()}
        self.length = {i: sum(c.values()) for i, c in self.tf.items()}
        self.average = sum(self.length.values()) / max(len(self.length), 1) or 1
        self.df = collections.Counter(t for c in self.tf.values() for t in c)

    def rank(self, query, strict=False):
        """ids, best first.  strict (for suggestions): two shared words, or one that hardly any other entry has - a word a fifth of the entries carry does not count"""
        wanted, scores, common = set(tokens(query)), [], max(2, len(self.tf) // 5)
        for i, tf in self.tf.items():
            shared = [t for t in wanted if t in tf]
            telling = [t for t in shared if self.df[t] <= common]
            if not shared or (strict and len(telling) < 2 and not any(self.df[t] <= 2 for t in telling)):
                continue
            score = sum(math.log(1 + (len(self.tf) - self.df[t] + 0.5) / (self.df[t] + 0.5)) * tf[t] * (self.k1 + 1)
                        / (tf[t] + self.k1 * (1 - self.b + self.b * self.length[i] / self.average)) for t in shared)
            scores.append((-score, i))
        return [i for _, i in sorted(scores)]


def rrf(rankings, k=RRF_K):
    """reciprocal rank fusion: each list gives an id 1 / (k + its place); -> [(id, score)], best first (ties: the better single place, then the id)"""
    score, best = collections.defaultdict(float), {}
    for ranking in rankings:
        for place, i in enumerate(ranking, 1):
            score[i] += 1.0 / (k + place)
            best[i] = min(place, best.get(i, place))
    return sorted(score.items(), key=lambda t: (-t[1], best[t[0]], str(t[0])))


# ------------------------------------------------------------------------------------------------ meaning search
class EmbedderError(RuntimeError):
    """what an embedder raises when it cannot start or answer: the search then goes by words and says why"""


# An embedder is a context manager with id, query_prefix, doc_prefix, floor (the least similarity worth showing) and embed(texts) -> one vector per text.
# The local one is tools/wording_proposer/embedder.py: nothing in this package opens a connection.


def _cosine(a, b):
    na, nb = math.sqrt(sum(x * x for x in a)), math.sqrt(sum(x * x for x in b))
    return sum(x * y for x, y in zip(a, b)) / (na * nb) if na and nb else 0.0


def _doc_vectors(embedder, texts, env):
    """{id: vector}; computed vectors are kept under the runs folder, keyed by the model and the text"""
    root = env.get("GRID_RUNS_DIR") or os.path.join(ROOT, "runs")
    path = os.path.join(root, "search_cache", re.sub(r"[^A-Za-z0-9_.-]+", "-", embedder.id) + ".json")
    try:
        with open(path, encoding="utf-8") as fh:
            cache = json.load(fh)
    except (OSError, ValueError):
        cache = {}
    keys = {i: hashlib.sha256((embedder.doc_prefix + t).encode("utf-8")).hexdigest() for i, t in texts.items()}
    missing = sorted({keys[i]: i for i in texts if keys[i] not in cache}.values(), key=str)
    if missing:
        for i, vector in zip(missing, embedder.embed([embedder.doc_prefix + texts[i] for i in missing])):
            cache[keys[i]] = [round(x, 6) for x in vector]
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path + ".tmp", "w", encoding="utf-8") as fh:
                json.dump(cache, fh)
            os.replace(path + ".tmp", path)
        except OSError:
            pass                                          # the cache only saves time
    return {i: cache[k] for i, k in keys.items()}


# ------------------------------------------------------------------------------------------------ the registry as documents
_NOTE_RULINGS = {"ignore": "silenced: no action needed", "explain": "explained", "keep_flagged": "kept flagged", "ruling": "ruling", "standing_reason": "standing reason"}


def documents(path=None, env=None):
    """every registry entry as a searchable document"""
    env = os.environ if env is None else env
    path = path or env.get("GRID_REGISTRY_FILE") or rules_registry.DEFAULT_PATH
    out = []
    for insurer, section, e in rules_registry.Registry.load(path, missing_ok=True).entries():
        d, also = e["data"], ""
        if section == "standing_notes":
            text, ruling = d.get("text", ""), _NOTE_RULINGS.get(d.get("action"), d.get("action", ""))
        elif section == "aliases":
            text, also = d.get("from", ""), d.get("to", "")
            ruling = f"{d.get('name_kind', '')} name mapped to {d.get('to', '')}" if d.get("action") != "keep" else f"{d.get('name_kind', '')} name kept flagged"
        elif section == "qa_overrides":
            answer = d.get("answer") if isinstance(d.get("answer"), dict) else {}
            text = d.get("problem") or d.get("question") or ""                # the question is stored with # for every number
            labels = ", ".join(str(x) for x in answer.get("labels") or [])
            also, ruling = f"{labels} {d.get('question', '')}".strip(), "answered: " + (labels or str(answer.get("kind", "")))
        else:
            text, ruling = d.get("pattern", "") or d.get("category", ""), f"sorting pattern: {d.get('category', '')}"       # the category is a label: not searched
        status = e.get("status", "approved")
        out.append({"id": e["id"], "insurer": insurer, "section": section, "status": status, "script": (e.get("scope") or {}).get("script"), "text": text, "also": also,
                    "ruling": ruling + (" (not yet reviewed)" if status == "unreviewed" else ""), "explanation": e.get("explanation", "") or d.get("reason", ""),
                    "date": (e.get("approved") or {}).get("on") or e.get("created", "")})
    return out


def rulings(docs):
    """what a suggestion may show: decisions a person approved"""
    return [d for d in docs if d["section"] in RULING_SECTIONS and d["status"] == "approved"]


# ------------------------------------------------------------------------------------------------ search
def search_many(queries, docs, *, mode="hybrid", top=8, strict=False, embedder=None, env=None, reason=""):
    """queries = {key: (text, ids to leave out)} -> {"results": {key: [...]}, "mode": the mode really used, "note": why it is not the one asked}.
    Every result carries "differs": the guard's differences between the query and the ruling.  Nothing is applied."""
    env = os.environ if env is None else env
    if mode not in MODES:
        raise ValueError(f"mode is one of {', '.join(MODES)}")
    by_id = {d["id"]: d for d in docs}
    full = {i: " ".join(x for x in (d["text"], d["explanation"], d.get("also", ""), "" if strict else d["insurer"].strip("*")) if x)
            for i, d in by_id.items()}                       # never the display label ("kept flagged"): it would match words the ruling does not hold
    used, note, vectors, asked, floor = mode, "", {}, {}, 0.0
    if mode != "word" and queries and by_id:
        if embedder is None:
            used, note = "word", reason or "no local embedding model is installed"
        else:
            try:
                with embedder:
                    vectors = _doc_vectors(embedder, {i: d["text"] for i, d in by_id.items()}, env)
                    keys = list(queries)
                    asked = dict(zip(keys, embedder.embed([embedder.query_prefix + queries[k][0] for k in keys])))
                    floor = embedder.floor
            except EmbedderError as e:
                used, note, vectors, asked = "word", str(e), {}, {}
    index = Bm25(full)
    results = {}
    for key, (text, leave_out) in queries.items():
        leave_out = set(leave_out or ())
        word = [i for i in index.rank(text, strict) if i not in leave_out][:POOL] if used != "meaning" else []
        similarity = {i: _cosine(asked[key], v) for i, v in vectors.items() if i not in leave_out} if key in asked else {}
        meaning = [i for i in sorted(similarity, key=lambda i: (-similarity[i], str(i))) if similarity[i] >= floor][:POOL]
        rankings = [r for r, wanted in ((word, used != "meaning"), (meaning, used != "word")) if wanted]
        out = []
        for i, score in rrf(rankings)[:top]:
            out.append(dict(by_id[i], score=round(score, 6), word_rank=word.index(i) + 1 if i in word else None, meaning_rank=meaning.index(i) + 1 if i in meaning else None,
                            similarity=round(similarity[i], 3) if i in similarity else None, differs=differences(text, by_id[i]["text"])))
        results[key] = out
    return {"results": results, "mode": used, "note": note}


def search(query, docs, **kw):
    """one query -> {"results": [...], "mode", "note"}.  A difference is shown only when the query itself states a condition (a number, a comparison, a negation)."""
    got = search_many({"q": (query, ())}, docs, **kw)
    results = got["results"]["q"]
    if not any(t in ASKS or any(c.isdigit() for c in t) for t in signature(query)):
        for r in results:
            r["differs"] = None
    return dict(got, results=results)
