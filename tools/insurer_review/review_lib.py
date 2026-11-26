"""The deterministic core of the insurer review flows (no model, no network).

Given the user's MANUALLY VERIFIED CSV and the GENERATED CSV of one insurer it answers, with the project's own comparison semantics (the shared block of the converter scripts: key_of, KEY_COLUMNS,
NUMERIC_COLUMNS, OUTPUT_COLUMNS, fold_note - identical in every script), the questions Job E asks:

  * which rows are the same, which have the same key but other values, which pair up once ONE key column is relaxed ("N rows changed new_rto_list from X to Y": a hand edit of one column would
    otherwise show as "N removed + N new"), which exist on one side only;
  * the differences grouped into CLUSTERS with a stable id, so an analyst (or an agent) works through families of differences, not rows;
  * the FATE of every `Manual Review Required` note of the generated file: kept as written, edited, or removed in the verified file;
  * after a fix: whether the rebuilt output differs from the verified file in anything NOT explained (accepted clusters).

Nothing here guesses a cause: it only measures.  The cause of a cluster is found by reading the grid (by labels) and the script, which is the job of the flow's agents.
Everything is vectorised (the real pairs have up to 134,000 rows and thousands of hand edits)."""
import datetime as dt
import hashlib
import importlib.util
import itertools
import json
import os
import re
from collections import Counter, defaultdict

import numpy as np
import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
SHARED_SCRIPT = "godigit_agency_to_config.py"            # the shared block is identical in every script (check_regressions.py proves it): any script gives the same key_of
NOTE_PREFIX = re.compile(r"^\s*Manual Review Required:\s*", re.I)
IGNORED = ("id", "remarks")                               # never compared: the portal numbers its own rows, remarks carry the converter's notes
NUMERIC_KEY = ("vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "sc_min", "sc_max", "tariff_min", "tariff_max")
RELAX_ORDER = ["new_rto_list", "new_vehicle_makes", "add_tnc", "make_model_class", "fuel_type", "policy_type", "sub_product", "product", "vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max",
               "sc_min", "sc_max", "tariff_min", "tariff_max", "is_ncb", "is_cpa", "is_zd"]
CONTEXT = ["product", "sub_product", "policy_type", "fuel_type", "new_rto_list", "new_vehicle_makes", "make_model_class", "vehicle_age_min", "vehicle_age_max", "cc_min", "cc_max", "tariff_max"]
_MOD = {}


def shared(script=SHARED_SCRIPT):
    """a converter script as a module (only its shared block is used here); the learned-readings layer stays off"""
    if script not in _MOD:
        os.environ.setdefault("GRID_LEARNED_READINGS", "off")
        spec = importlib.util.spec_from_file_location(script[:-3], os.path.join(ROOT, script))
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        _MOD[script] = m
    return _MOD[script]


def read_csv(path):
    return pd.read_csv(path, dtype=str, keep_default_na=False, na_values=[], encoding="utf-8-sig", encoding_errors="replace")


def key_parts(d, mod):
    """the key columns of a frame, each normalised exactly as the shared key_of does (a test proves "|".join of the parts == key_of); kept apart so a key with one column relaxed is a cheap join"""
    p = d[mod.KEY_COLUMNS].copy()
    for c in NUMERIC_KEY:
        p[c] = pd.to_numeric(p[c], errors="coerce").map("{:.4f}".format)
    for c in ("new_vehicle_makes", "new_rto_list"):
        p[c] = p[c].astype(str).str.lower().map(lambda s: ",".join(sorted(t.strip() for t in s.split(","))))
    p["add_tnc"] = p["add_tnc"].astype(str).str.replace(r"[^\x00-\x7f]", "-", regex=True).str.replace(" - ", "-", regex=False)
    return p.astype(str)


def join_parts(p, cols):
    out = p[cols[0]]
    for c in cols[1:]:
        out = out + "|" + p[c]
    return out


def _date(x):
    s = str(x).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    return s


def differs(col, a, b, mod):
    """a boolean Series: where the values of column `col` differ (numbers within 1e-6, dates in any of the usual formats, text after trimming)"""
    if col in mod.NUMERIC_COLUMNS or col == "user_id":
        x, y = pd.to_numeric(a, errors="coerce"), pd.to_numeric(b, errors="coerce")
        both_text = x.isna() & y.isna()
        return ((x - y).abs() > 1e-6) | (x.isna() ^ y.isna()) | (both_text & (a.astype(str).str.strip() != b.astype(str).str.strip()))
    if col in ("from_date", "to_date"):
        return a.map(_date) != b.map(_date)
    return a.astype(str).str.strip() != b.astype(str).str.strip()


def compared_columns(g, v, mod):
    """the columns whose VALUES are compared for rows with the same key (as diff_against_reference does: the non-numeric key columns are equal by construction)"""
    return [c for c in mod.OUTPUT_COLUMNS if c not in IGNORED and c in g.columns and c in v.columns and not (c in mod.KEY_COLUMNS and c not in mod.NUMERIC_COLUMNS)]


def legacy_counts(G, V, mod):
    """new / removed / changed exactly as the converters' own --ref comparison (diff_against_reference) counts them: the reference is de-duplicated by key, a NaN never counts as a change"""
    merged = G.merge(V.drop_duplicates("_k"), on="_k", how="outer", suffixes=("", "_ref"), indicator=True)
    both = merged[merged["_merge"] == "both"]
    changed = pd.Series(False, index=both.index)
    for c in [c for c in mod.OUTPUT_COLUMNS if c not in ("id", "remarks") and c in V.columns and c + "_ref" in both.columns]:
        if c in mod.KEY_COLUMNS and c not in mod.NUMERIC_COLUMNS:
            continue
        if c in mod.NUMERIC_COLUMNS + ["user_id"]:
            d = (pd.to_numeric(both[c], errors="coerce") - pd.to_numeric(both[c + "_ref"], errors="coerce")).abs() > 1e-6
        elif c in ("from_date", "to_date"):
            d = both[c].astype(str).str.replace("-", "/") != both[c + "_ref"].astype(str).str.replace("-", "/")
        else:
            d = both[c].astype(str) != both[c + "_ref"].astype(str)
        changed |= d
    return dict(new=int((merged["_merge"] == "left_only").sum()), removed=int((merged["_merge"] == "right_only").sum()), changed=int(changed.sum()))


def _sig(*parts):
    return "|".join(str(p) for p in parts)


def edit_pattern(col, a, b):
    """how a key column was edited, said so that a SYSTEMATIC edit (a prefix added to every region name, a change of case) is one cluster and not one per value -> (pattern, True when it is a pattern)"""
    if col in NUMERIC_KEY:
        return f"{a}->{b}", False
    la, lb = a.lower(), b.lower()
    if la == lb:
        return "case only", True
    if a and lb.endswith(la):
        return f"prefix {b[:len(b) - len(a)]!r} added", True
    if a and lb.startswith(la):
        return f"suffix {b[len(a):]!r} added", True
    if b and la.endswith(lb):
        return f"prefix {a[:len(a) - len(b)]!r} removed", True
    if b and la.startswith(lb):
        return f"suffix {a[len(b):]!r} removed", True
    return f"{a}->{b}", False


def cluster_id(signature):
    return hashlib.sha1(signature.encode("utf-8")).hexdigest()[:8]


def _relax(PG, PV, ug, uv, cols_out, unique_only, state):
    """pair the still unpaired rows (labels ug / uv) whose key is equal once the columns `cols_out` are left out: only groups with equal counts are paired (in file order), the others are counted as ambiguous"""
    if not len(ug) or not len(uv):
        return ug, uv
    keep = [c for c in PG.columns if c not in cols_out]
    rg, rv = join_parts(PG.loc[ug], keep), join_parts(PV.loc[uv], keep)
    t = pd.concat([rg.value_counts().rename("g"), rv.value_counts().rename("v")], axis=1, join="inner")
    good = t.index[(t["g"] == t["v"]) & (t["g"] == 1 if unique_only else True)]
    state["ambiguous"] += len(t) - len(good)
    if not len(good):
        return ug, uv
    g = pd.DataFrame({"r": rg.values, "gi": ug})
    v = pd.DataFrame({"r": rv.values, "vi": uv})
    g, v = g[g["r"].isin(good)].sort_values(["r", "gi"]), v[v["r"].isin(good)].sort_values(["r", "vi"])
    g["i"], v["i"] = g.groupby("r").cumcount(), v.groupby("r").cumcount()
    m = g.merge(v, on=["r", "i"])
    ordered = (m["r"].map(t["g"]) > 1).tolist()                                                # more than one row under the same relaxed key: paired by file order only - a guess to verify
    state["pairs"].extend(zip(m["gi"].tolist(), m["vi"].tolist(), [tuple(cols_out)] * len(m), ordered))
    return ug[~np.isin(ug, m["gi"].values)], uv[~np.isin(uv, m["vi"].values)]


def diff(generated, verified, mod=None, products=None, two_column=False, max_examples=5):
    """generated, verified: DataFrames of strings (read_csv).  -> dict(summary, clusters, fate, rows): `rows` is the list behind the clusters (one record per difference)"""
    mod = mod or shared()
    missing = [c for c in mod.KEY_COLUMNS if c not in generated.columns or c not in verified.columns]
    if missing:
        raise ValueError(f"not an upload file: column(s) {missing} missing in the generated or the verified CSV")
    G, V = generated.copy().reset_index(drop=True), verified.copy().reset_index(drop=True)
    if products:
        keep = {p.strip().lower() for p in products}
        G, V = G[G["product"].str.lower().isin(keep)].reset_index(drop=True), V[V["product"].str.lower().isin(keep)].reset_index(drop=True)
    G["_line"], V["_line"] = G.index + 2, V.index + 2                               # the line of the CSV file (line 1 = the header) - only for looking a row up
    PG, PV = key_parts(G, mod), key_parts(V, mod)
    G["_k"], V["_k"] = join_parts(PG, list(mod.KEY_COLUMNS)), join_parts(PV, list(mod.KEY_COLUMNS))
    legacy = legacy_counts(G, V, mod)
    G["_kk"] = G["_k"] + "#" + G.groupby("_k").cumcount().astype(str)
    V["_kk"] = V["_k"] + "#" + V.groupby("_k").cumcount().astype(str)
    dup_g, dup_v = int(G["_k"].duplicated().sum()), int(V["_k"].duplicated().sum())
    in_v, in_g = set(V["_kk"]), set(G["_kk"])
    rows, clusters = [], {}

    def add(kind, column, sig, g_line, v_line, g_val, v_val, ctx, label):
        cid = cluster_id(sig)
        c = clusters.get(cid)
        if c is None:
            c = clusters[cid] = dict(id=cid, kind=kind, column=column, signature=sig, label=label, count=0, ordered_pairs=0, examples=[], rto_lists=Counter(), makes=Counter())
        c["count"] += 1
        c["rto_lists"][ctx.get("new_rto_list", "")] += 1
        c["makes"][ctx.get("new_vehicle_makes", "")] += 1
        if len(c["examples"]) < max_examples:
            c["examples"].append(dict(generated_line=g_line, verified_line=v_line, generated=g_val, verified=v_val, **ctx))
        rows.append(dict(cluster=cid, kind=kind, column=column, generated_line=g_line, verified_line=v_line, generated_value=g_val, verified_value=v_val, **ctx))

    cols = compared_columns(G, V, mod)
    numeric = set(mod.NUMERIC_COLUMNS) | {"user_id"}

    def record_value(c, a, b, ctx, g_line, v_line, suffix=""):
        if c in numeric:
            try:
                delta = round(float(b) - float(a), 4)
                add("value_change", c, _sig("value", ctx.get("product", ""), ctx.get("sub_product", ""), c, f"{delta:+g}"), g_line, v_line, a, b, ctx, f"{c} differs by {delta:+g} ({ctx.get('product', '')} {ctx.get('sub_product', '')}){suffix}")
                return
            except ValueError:
                pass
        add("value_change", c, _sig("value", c, a, b), g_line, v_line, a, b, ctx, f"{c}: '{a}' -> '{b}'{suffix}")

    # 1. the same key: compare the values
    ge = G[G["_kk"].isin(in_v)].sort_values("_kk").reset_index(drop=True)
    ve = V[V["_kk"].isin(in_g)].sort_values("_kk").reset_index(drop=True)
    changed_lines, found = set(), []
    for c in cols:
        d = differs(c, ge[c], ve[c], mod)
        found.extend((c, int(i)) for i in np.flatnonzero(d.values))
    idx = sorted({i for _, i in found})
    gctx = ge.loc[idx, CONTEXT].to_dict("index") if idx else {}                    # the context of the rows that differ, not of all 134,000
    for c, i in found:
        record_value(c, ge.at[i, c], ve.at[i, c], gctx[i], int(ge.at[i, "_line"]), int(ve.at[i, "_line"]))
        changed_lines.add(int(ge.at[i, "_line"]))

    # 2. the rest: relax ONE key column at a time (a hand edit of one column pairs up), then optionally two
    ug = G.index[~G["_kk"].isin(in_v)].values
    uv = V.index[~V["_kk"].isin(in_g)].values
    n_start = (len(ug), len(uv))
    state = dict(ambiguous=0, pairs=[])
    for c in RELAX_ORDER:
        ug, uv = _relax(PG, PV, ug, uv, (c,), False, state)
    if two_column:
        for pair in itertools.combinations(RELAX_ORDER[:12], 2):
            ug, uv = _relax(PG, PV, ug, uv, pair, True, state)
    pairs = state["pairs"]
    key_edited_lines = set()
    if pairs:
        gi, vi, outs, ordered = zip(*pairs)
        pg, pv = G.loc[list(gi)].reset_index(drop=True), V.loc[list(vi)].reset_index(drop=True)
        vctx = pv[CONTEXT].to_dict("records")
        for i, cols_out in enumerate(outs):
            for c in cols_out:
                a, b = str(pg.at[i, c]), str(pv.at[i, c])
                pattern, systematic = edit_pattern(c, a, b)
                label = f"{c}: {pattern} ({vctx[i].get('product', '')})" if systematic else f"{c}: '{a}' -> '{b}' ({vctx[i].get('product', '')})"
                add("key_edit", c, _sig("key", c, pattern, vctx[i].get("product", "")), int(pg.at[i, "_line"]), int(pv.at[i, "_line"]), a, b, vctx[i], label)
                clusters[cluster_id(_sig("key", c, pattern, vctx[i].get("product", "")))]["ordered_pairs"] += int(ordered[i])
            key_edited_lines.add(int(pg.at[i, "_line"]))
        for c in cols:
            d = differs(c, pg[c], pv[c], mod)
            for i in np.flatnonzero(d.values):
                if c in outs[i]:
                    continue
                record_value(c, pg.at[i, c], pv.at[i, c], vctx[i], int(pg.at[i, "_line"]), int(pv.at[i, "_line"]), " (on a row with an edited key)")

    # 3. one side only
    removed_lines = set()
    for kind, frame, side in (("only_generated", G.loc[ug], "g"), ("only_verified", V.loc[uv], "v")):
        for ctx, line in zip(frame[CONTEXT].to_dict("records"), frame["_line"].tolist()):
            sig = _sig(kind, ctx["product"], ctx["sub_product"], ctx["policy_type"], ctx["new_vehicle_makes"])
            add(kind, "", sig, line if side == "g" else "", line if side == "v" else "", "", "", ctx, f"{kind.replace('_', ' ')}: {ctx['product']} {ctx['sub_product']} {ctx['policy_type']} / {ctx['new_vehicle_makes']}")
            if side == "g":
                removed_lines.add(int(line))

    # 4. what happened to the flagged notes of the generated file
    fate = defaultdict(lambda: dict(rows=0, same=0, changed=0, key_edited=0, removed=0))
    flagged = G[G["remarks"].str.contains("manual review required", case=False, regex=False)] if "remarks" in G.columns else G.iloc[0:0]
    for rem, line in zip(flagged["remarks"].tolist(), flagged["_line"].tolist()):
        st = "removed" if line in removed_lines else "key_edited" if line in key_edited_lines else "changed" if line in changed_lines else "same"
        notes = {mod.fold_note(NOTE_PREFIX.sub("", p).strip()) for p in rem.split(" | ") if NOTE_PREFIX.match(p) or "manual review required" in p.lower()} or {"(flag without a note text)"}
        for note in notes:
            f = fate[note]
            f["rows"] += 1
            f[st] += 1

    for c in clusters.values():
        c["rto_lists"] = dict(c["rto_lists"].most_common(6))
        c["makes"] = dict(c["makes"].most_common(6))
    cl = sorted(clusters.values(), key=lambda c: (-c["count"], c["signature"]))
    kinds = Counter(r["kind"] for r in rows)
    identical = len(ge) - len(changed_lines)
    summary = dict(generated_rows=len(G), verified_rows=len(V), identical_rows=identical, same_key_changed_rows=len(changed_lines), key_edited_pairs=len(pairs), only_generated=len(ug), only_verified=len(uv),
                   ambiguous_relaxed_groups=state["ambiguous"], duplicate_keys=dict(generated=dup_g, verified=dup_v), difference_records=dict(kinds), clusters=len(cl), flagged_rows=len(flagged),
                   unpaired_before_relaxing=dict(generated=n_start[0], verified=n_start[1]), legacy_equivalent=legacy)       # legacy_equivalent: what diff_against_reference counts
    return dict(summary=summary, clusters=cl, fate={k: v for k, v in sorted(fate.items(), key=lambda kv: -kv[1]["rows"])}, rows=rows)


def same_files(a, b, mod=None):
    """STRICT equality of two CSVs, row order aside (the rebuild check: is the generated file the user was given what the script gives now?) -> dict(equal, ...)"""
    A, B = read_csv(a), read_csv(b)
    out = dict(equal=False, rows=(len(A), len(B)), columns_equal=list(A.columns) == list(B.columns))
    if not out["columns_equal"]:
        out["only_in_a"], out["only_in_b"] = [c for c in A.columns if c not in B.columns], [c for c in B.columns if c not in A.columns]
        return out
    ra, rb = Counter(map(tuple, A.values.tolist())), Counter(map(tuple, B.values.tolist()))
    extra_a, extra_b = ra - rb, rb - ra
    out["equal"] = not extra_a and not extra_b
    out["rows_only_in_a"], out["rows_only_in_b"] = sum(extra_a.values()), sum(extra_b.values())
    out["examples_only_in_a"] = [dict(zip(A.columns, r)) for r in list(extra_a)[:3]]
    out["examples_only_in_b"] = [dict(zip(B.columns, r)) for r in list(extra_b)[:3]]
    return out


def after_fix(rebuilt, verified, accepted, mod=None, products=None):
    """the gate after a fix: diff the REBUILT output against the verified file; every cluster left must be in `accepted` (a list of dicts with `id` or `signature` and a `why`) - anything else is unexplained.
    -> dict(ok, unexplained, explained, report)"""
    rep = diff(rebuilt, verified, mod, products)
    ok_ids = {a.get("id") for a in accepted if a.get("id")} | {cluster_id(a["signature"]) for a in accepted if a.get("signature")}
    left = [c for c in rep["clusters"] if c["id"] not in ok_ids]
    explained = [c for c in rep["clusters"] if c["id"] in ok_ids]
    return dict(ok=not left, unexplained=left, explained=explained, report=rep)


PROFILES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "profiles")
DECISION_DOCS = ("AGENT_CONTEXT.md", "lessons_learned.md")      # next to the insurer's skill and playbook: the places where the user's decisions are written down
_FILLER_TERMS = {"yes", "no", "na", "nil", "none", "true", "false", "null", "nan", "and", "the", "other", "others", "all"}
_QUOTED = re.compile(r"""(['"])(.{1,120}?)\1""")           # short values pair up as well ('NA'), so that a later quote is never paired with the wrong one


def load_profile(insurer):
    with open(os.path.join(PROFILES, insurer + ".json"), encoding="utf-8") as fh:
        return json.load(fh)


def label_terms(cluster, limit=8):
    """the distinctive texts a cluster is about, found by RULE in what the diff recorded: what sits between quotes in its label (split at commas, so a suffix ',Garbage Carrier,Garbage Compactor'
    is two terms) and the group-like names (letters, an underscore, more letters) in the make and RTO cells of its rows.  Short, numeric and filler terms are dropped: a number says nothing about
    which decision made a difference."""
    terms = []

    def add(t):
        t = t.strip().strip(",;:|").rstrip(".").strip()
        if len(t) >= 4 and not re.fullmatch(r"[\d.\s+\-]+", t) and t.lower() not in _FILLER_TERMS and t.lower() not in {x.lower() for x in terms}:
            terms.append(t)

    for _, q in _QUOTED.findall(cluster.get("label", "")):
        add(q)
        for part in re.split(r"\s*,\s*", q):
            add(part)
    if cluster.get("column") not in NUMERIC_KEY:                                         # the texts one side has and the other lacks (a quote inside a value would confuse the label, the values do not)
        for ex in cluster.get("examples", [])[:3]:
            g, v = (set(re.split(r"\s*,\s*", str(ex.get(k, "")))) for k in ("generated", "verified"))
            for t in sorted(g ^ v):
                add(t)
    for cell in list(cluster.get("makes", {})) + list(cluster.get("rto_lists", {})):
        for part in re.split(r"\s*,\s*", str(cell)):
            if len(part) >= 8 and re.search(r"[A-Za-z]_[A-Za-z0-9]", part):
                add(part)
    return terms[:limit]


def _doc_lines(path):
    """(nearest heading, line) of every non-empty line of a markdown file; a missing file gives nothing"""
    try:
        with open(path, encoding="utf-8") as fh:
            lines = fh.read().splitlines()
    except OSError:
        return []
    out, heading = [], ""
    for ln in lines:
        s = ln.strip()
        if s.startswith("#"):
            heading = s.lstrip("# ").strip()[:80]
        elif s:
            out.append((heading, s))
    return out


def decision_hits(rep, profile, top=40, per_cluster=4, width=240, root=ROOT):
    """annotate the `top` biggest clusters of a diff report with `decision_hits`: the lines of the insurer's skill, its playbook, AGENT_CONTEXT.md and lessons_learned.md that name the same distinctive
    texts as the cluster (`label_terms`), best match first (the longer the matched texts, the better; the skill before the playbook before the decision log), each as
    {file, heading, matched, text}: a snippet around the first matched text.  Why: the user's own export is made BEFORE the decisions they take while reviewing it, so a difference the user already
    decided looks like a mistake of the converter; an analyst that is shown where the decision is written does not ask the user a second time.  A hint, never a verdict: the analyst reads the place.
    -> the number of clusters that got a hit"""
    paths = [profile.get("skill"), profile.get("playbook_md"), *DECISION_DOCS]
    docs = [(rank, rel, heading, text, text.lower()) for rank, rel in enumerate(p for p in paths if p) for heading, text in _doc_lines(os.path.join(root, rel))]
    n = 0
    for c in rep["clusters"][:top]:
        terms = label_terms(c)
        c["decision_terms"], c["decision_hits"] = terms, []
        if not terms or not docs:
            continue
        low = [t.lower() for t in terms]
        scored = []
        for rank, rel, heading, text, tl in docs:
            got = [t for t, lw in zip(terms, low) if lw in tl]
            if got:
                scored.append((-sum(len(t) for t in got), rank, rel, heading, text, tl, got))
        scored.sort(key=lambda x: x[:2])
        seen = set()
        for _, _, rel, heading, text, tl, got in scored:
            if (rel, text) in seen:
                continue
            seen.add((rel, text))
            at = max(0, tl.find(max(got, key=len).lower()) - width // 3)                 # centre the snippet on the longest (most distinctive) matched text
            if at:                                                                       # start the snippet at a word, not in the middle of one
                sp = text.find(" ", at, at + 24)
                at = sp + 1 if sp != -1 else at
            snippet = ("..." if at else "") + text[at:at + width] + ("..." if at + width < len(text) else "")
            c["decision_hits"].append(dict(file=rel, heading=heading, matched=got[:3], text=snippet))
            if len(c["decision_hits"]) >= per_cluster:
                break
        n += bool(c["decision_hits"])
    return n


def hit_line(h):
    """one hit as the short string an agent or a person reads"""
    return f"{h['file']} > {h['heading']}: {h['text']}" if h.get("heading") else f"{h['file']}: {h['text']}"


def write_report(rep, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    body = {k: v for k, v in rep.items() if k != "rows"}
    with open(os.path.join(out_dir, "report.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(body, fh, indent=1, ensure_ascii=False, default=str)
    pd.DataFrame(rep["rows"]).to_csv(os.path.join(out_dir, "diff_rows.csv"), index=False, encoding="utf-8")
    return os.path.join(out_dir, "report.json")


def describe(rep, limit=12):
    """a short text for a person or an agent"""
    s = rep["summary"]
    lines = [f"generated {s['generated_rows']:,} rows, verified {s['verified_rows']:,} rows: {s['identical_rows']:,} identical, {s['same_key_changed_rows']:,} with the same key but other values, "
             f"{s['key_edited_pairs']:,} pair up once one key column is relaxed, {s['only_generated']:,} only in the generated file, {s['only_verified']:,} only in the verified file "
             f"({s['ambiguous_relaxed_groups']} relaxed groups with unequal counts left unpaired)",
             f"as the converters' own comparison counts them: {s['legacy_equivalent']['new']:,} new, {s['legacy_equivalent']['removed']:,} removed, {s['legacy_equivalent']['changed']:,} changed",
             f"{s['clusters']} clusters; the biggest:"]
    for c in rep["clusters"][:limit]:
        lines.append(f"  [{c['id']}] {c['count']:>6,} x {c['label']}" + (f"   ({c['ordered_pairs']:,} of them paired by file order inside a group of identical keys: verify)" if c.get("ordered_pairs") else ""))
        if c.get("decision_hits"):
            lines.append(f"           recorded decision? {hit_line(c['decision_hits'][0])[:150]}")
    if rep["fate"]:
        lines.append(f"{s['flagged_rows']:,} flagged rows; the notes and what became of their rows (same / changed / key edited / removed):")
        for note, f in list(rep["fate"].items())[:limit]:
            lines.append(f"  {f['rows']:>6,} rows: {f['same']}/{f['changed']}/{f['key_edited']}/{f['removed']}  {note[:110]}")
    return "\n".join(lines)
