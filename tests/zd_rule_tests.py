"""The zero-depreciation rule of the user (2 Dec 2026, EVERY insurer): ZD, Zero Dep, Zero Depth, Zero Depreciation, Nil Dep and Nil Depth are one thing; 'with ...' is_zd YES, 'without ...' / NZD is_zd NO,
'with and without ...' one row of each (STP rows carry NA).  The vocabulary is in the shared block (zd_plain, ZD_BOTH_RX, split_zd_both, SHORT_RULE_WORDS) - checked against all eleven scripts - and every reader
that already reads zero dep uses it: Shriram (UW remarks), IndusInd (segment titles), ICICI (cell words), Go Digit (the PCV2 segment), SBI (header patterns) and Royal Sundaram (the Nil Dep note).
Run:  .venv\\Scripts\\python.exe tests\\zd_rule_tests.py"""
import datetime as dt
import glob
import os
import re
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import helpers  # noqa: E402

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + ("" if cond else f"  -> {detail}"))


FILES = sorted(os.path.basename(p) for p in glob.glob(os.path.join(helpers.ROOT, "*_to_config.py")))
check("eleven converters", len(FILES) == 11, FILES)
M = {f: helpers.load_script(f) for f in FILES}

# ---------------------------------------------------------------- the shared vocabulary, in every script
PLAIN = {"ZD": "nil dep", "zd": "nil dep", "Z.D.": "nil dep", "Zero Dep": "nil dep", "zero-dep": "nil dep", "Zero Depth": "nil dep", "Zero Depreciation": "nil dep", "Nil Dep": "nil dep", "NIL DEPTH": "nil dep",
         "nill dep": "nil dep", "NZD": "without nil dep", "n.z.d": "without nil dep", "w/o ZD": "without nil dep", "w/o Zero Dep": "without nil dep", "Without Zero Depth": "Without nil dep",
         "With ZD": "With nil dep", "Zero dep, Except New Mahindra": "nil dep, Except New Mahindra", "SMP add-on compulsory with ZD": "SMP add-on compulsory with nil dep"}
UNTOUCHED = ["W/o Trailer", "Agricultural Tractor W/o Trailer", "L15ZD1104852", "07LAHPK7347E1ZD", "NZDX", "ZDX", "dependent", "Nil dependent", "WITHZD"]
BOTH = ["with and without ZD", "With & Without Zero Dep", "with/without Nil Dep", "With + Without Nil Depth", "without and with nil dep cases", "with or without ZD", "WITH AND WITHOUT NIL DEP"]
NOT_BOTH = ["with ZD", "without ZD", "without nil dep", "with nil dep and without NCB", "ZD"]
for f, m in M.items():
    bad = {k: m.zd_plain(k) for k, v in PLAIN.items() if m.zd_plain(k) != v}
    check(f"{f}: zd_plain writes every spelling of zero dep as 'nil dep' (NZD / w/o = without)", not bad, bad)
    bad = [k for k in UNTOUCHED if m.zd_plain(k) != k]
    check(f"{f}: zd_plain leaves 'W/o Trailer', policy numbers and longer words alone", not bad, bad)
    bad = [k for k in BOTH if not m.ZD_BOTH_RX.fullmatch(m.zd_plain(k))] + [k for k in NOT_BOTH if m.ZD_BOTH_RX.search(m.zd_plain(k))]
    check(f"{f}: 'with and without' (and / & / / / + / or) is both, nothing else is", not bad, bad)
    left = {t: m.unknown_notes([t], []) for t in ("With ZD", "Without ZD", "Without Zero Dep", "Nil Depth cases only", "ZD only")}
    check(f"{f}: a short note about zero dep is never dropped as a label", all(v == [t] for t, v in left.items()), left)
    frame = pd.DataFrame({"sub_product": ["1+1", "STP", "SAOD", "1+1"], "is_zd": ["BOTH", "BOTH", "YES", "NO"], "pi_net_rate": [10, 20, 30, 40]})
    out = m.split_zd_both(frame)
    got = list(zip(out.sub_product, out.is_zd, out.pi_net_rate))
    check(f"{f}: split_zd_both - a BOTH package row becomes a YES row and a NO row, a BOTH STP row is NA, the others stay, the order holds",
          got == [("1+1", "YES", 10), ("1+1", "NO", 10), ("STP", "NA", 20), ("SAOD", "YES", 30), ("1+1", "NO", 40)] and list(out.index) == list(range(5)), got)
    check(f"{f}: split_zd_both gives a frame without BOTH back untouched", m.split_zd_both(frame.assign(is_zd=["YES", "NO", "NA", "YES"])).equals(frame.assign(is_zd=["YES", "NO", "NA", "YES"])))

# ---------------------------------------------------------------- Shriram broker: the UW remarks
B = M["shriram_broker_grid_to_config.py"]
quiet = lambda *a, **k: None


def spec_of(text, rem1=""):
    row = dict(r=1, state="GOA", product="PCCV 4W Upto 6+1", uw=text, rem1=rem1, eff="", po=1, ptype="P", age="", dis=80)
    return B.read_remarks("taxi06", row)


SHRIRAM = {"With ZD": "YES", "with zero dep": "YES", "With Nil Depth": "YES", "Zero Dep": "YES", "Zero dep, Except New Mahindra": "YES", "Nil Dep": "YES",
           "Without ZD": "NO", "without zero dep": "NO", "Without Zero Depth": "NO", "Without Zero Depreciation": "NO", "NZD": "NO", "w/o ZD": "NO", "Except NIL dep cases": "NO", "non nil dep": "NO",
           "with and without ZD": "BOTH", "With and Without Nil Dep": "BOTH", "with & without Zero Dep": "BOTH", "with/without nil dep": "BOTH", "with and without ZD cases": "BOTH"}
bad = {t: (spec_of(t).zd, spec_of(t).flags) for t, v in SHRIRAM.items() if spec_of(t).zd != v or spec_of(t).flags}
check("Shriram: every wording of the user's table is read, none is flagged or dropped", not bad, bad)
s = spec_of("for NIL dep cases payout is 40%")
check("Shriram: 'for NIL dep cases payout is 40%' still splits the payout (zero-dep rows at 40)", s.zd_pay == 40.0 and s.zd == "NO" and not s.flags, vars(s))
s = spec_of("SMP add-on compulsory with and without ZD")
check("Shriram: 'SMP add-on compulsory with and without ZD' (the user's example) = the SMP T&C and both zero-dep values, nothing flagged", s.zd == "BOTH" and s.tnc == ["SMP Addon Compulsory"] and not s.flags, vars(s))
s = spec_of("Without SMP Add-on")
check("Shriram: 'Without SMP Add-on' (with a hyphen) is the T&C 'Without SMP Addon Compulsory'", s.tnc == ["Without SMP Addon Compulsory"] and not s.flags, vars(s))
HDR = ["STATE", "PRODUCTS", "DIS %", "% PO", "POLICY TYPE", "AGE", "UW REMARKS", "REMARKS 1", "EFFECTIVE DATE"]
rows = [["GOA", "PCCV 4W Upto 6+1", 75, 42.5, "P & L", "upto 15 years & upto 20 Years for STP", "SMP add-on compulsory with and without ZD"],
        ["GOA", "PRIVATE CAR PETROL", 80, "20 OD", "P", "upto 15 years.", "With ZD"]]
wb = helpers.FakeWB({"GRID NOV' 26": [HDR] + [r + [None] * (9 - len(r)) for r in rows]})
df, w = B.build(None, dt.date(2026, 11, 1), dt.date(2030, 3, 31), quiet, B.Asker(interactive=False), wb=wb)
tx = df[df["product"] == "PCV 4W"]
pk, stp = tx[tx.sub_product == "1+1"], tx[tx.sub_product == "STP"]
check("Shriram build: the P & L taxi row 'SMP add-on compulsory with and without ZD' is a zero-dep row and a without row for every fuel, both with the SMP T&C; its STP rows are NA and not doubled",
      sorted(set(pk.is_zd)) == ["NO", "YES"] and len(pk) == 2 * len(pk[pk.is_zd == "YES"]) and pk.add_tnc.str.startswith("SMP Addon Compulsory").all() and set(stp.is_zd) == {"NA"} and len(stp) == len(pk) // 2 and (df.remarks == "").all(),
      (sorted(set(pk.is_zd)), len(pk), len(stp), df.remarks.unique()))
car = df[df["product"] == "Private Car"]
check("Shriram build: a car row that only says 'With ZD' is a zero-dep row (it used to be dropped without a word)", set(car.is_zd) == {"YES"} and len(car) > 0 and (car.remarks == "").all(), (set(car.is_zd), car.remarks.unique()))

# ---------------------------------------------------------------- IndusInd: segment titles
I = M["indusind_grid_to_config.py"]
INDUS = {"With ZD": "YES", "Zero Dep": "YES", "Nil Depth": "YES", "Nil Dep": "YES", "Without ZD": "NO", "Without Zero Depth": "NO", "Without Nil Dep": "NO", "NZD": "NO", "NND": "NO", "ND": "YES",
         "with and without ZD": "BOTH", "With & Without Nil Dep": "BOTH", "with/without zero dep": "BOTH"}
got = {}
for w_, v in INDUS.items():
    try:
        got[w_] = I.parse_clause(f"PCV TAXI < 6Str {w_}")["zd"]
    except Exception as e:                                                   # a refusal is a failure here
        got[w_] = f"REFUSED {str(e)[:60]}"
check("IndusInd: a segment title in every spelling of the zero-dep wording is read (with / without / both)", got == INDUS, {k: v for k, v in got.items() if INDUS[k] != v})
got = {}
for w_, v in {"Without ZD": "NO", "Nil Dep": "YES", "with and without ZD": "BOTH", "Zero Dep": "YES"}.items():
    seg = dict(zd=None, text=w_)
    try:
        ok = I.eat_paren(w_, seg)
    except Exception as e:
        ok = f"REFUSED {e}"
    got[w_] = (ok, seg["zd"])
check("IndusInd: the same words in brackets", got == {"Without ZD": (True, "NO"), "Nil Dep": (True, "YES"), "with and without ZD": (True, "BOTH"), "Zero Dep": (True, "YES")}, got)
try:
    I.parse_clause("PCV TAXI < 6Str With Nil Dep Without Nil Dep")
    refused = False
except Exception:
    refused = True
check("IndusInd: two headers that disagree (with AND without in two places) are still refused, never picked", refused)

# ---------------------------------------------------------------- ICICI: the words of a cell
C = M["icici_grid_to_config.py"]
ICICI = {"ZD": "YES", "NZD": "NO", "With ZD": "YES", "Without ZD": "NO", "Zero Dep": "YES", "Without Zero Depth": "NO", "Nil Depth": "YES", "with and without ZD": "BOTH", "with & without Nil Dep": "BOTH"}
got = {w_: C.classify_word(w_, {}) for w_ in ICICI}
check("ICICI: every spelling of the zero-dep wording in a cell is a zero-dep word (YES / NO / BOTH)", all(got[w_] == ("zd", v) for w_, v in ICICI.items()), {k: v for k, v in got.items() if v != ("zd", ICICI[k])})
check("ICICI: other words are still not zero dep", all(C.classify_word(w_, {})[0] != "zd" for w_ in ("COMP", "NEW", "TATA", "OLD", "AOTP", "OTHERS")))

# ---------------------------------------------------------------- Go Digit: the PCV2 segment
G = M["godigit_agency_to_config.py"]
GD = {"pcv2 - without zd": "NO", "pcv2 - without zero dep": "NO", "pcv2 - with zd": "YES", "pcv2 - nil dep": "YES", "pcv2 - with and without zd": "BOTH", "pcv2w": None, "pcv3w diesel": None, "pcv2 - others": None}
check("Go Digit: the PCV2 segment label in every spelling of the zero-dep wording", all(G.pcv2_zd(k) == v for k, v in GD.items()), {k: G.pcv2_zd(k) for k in GD if G.pcv2_zd(k) != GD[k]})
check("Go Digit: a PCV2 label of any spelling is a two-wheeler segment, PCV2W stays, PCV3W is not", G.is_pcv2("pcv2 - without zero dep") and G.is_pcv2("pcv2w") and G.is_pcv2("pcv2 - with and without zd") and not G.is_pcv2("pcv3w diesel"))

# ---------------------------------------------------------------- SBI: header patterns (read from the script itself)
src = open(os.path.join(helpers.ROOT, "sbi_grid_to_config.py"), encoding="utf-8").read()
pats = re.findall(r'leaf=r"([^"]+)"\)', src)
nil_rx = next((p for p in pats if p.startswith("^comp") and "dep" in p), None)
non_rx = next((p for p in pats if p.startswith("(?:non") and "dep" in p), None)
check("SBI: the two header patterns of the taxi comprehensive columns exist", bool(nil_rx and non_rx), pats)
if nil_rx and non_rx:
    yes = ["COMP NIL DEP", "Comp Zero Dep", "Comp. ZD", "comp nill dep", "COMP - Zero Depth"]
    no = ["COMP NON NIL DEP", "Comp Non Zero Dep", "Comp Without ZD", "Comp NZD", "Comp w/o nil dep".replace("w/o", "without")]
    check("SBI: 'nil dep' headers in every spelling of the wording", all(re.search(nil_rx, h, re.I) and not re.search(non_rx, h, re.I) for h in yes), [h for h in yes if not re.search(nil_rx, h, re.I) or re.search(non_rx, h, re.I)])
    check("SBI: 'non nil dep' headers in every spelling of the wording, and never taken for the nil-dep column", all(re.search(non_rx, h, re.I) and not re.search(nil_rx, h, re.I) for h in no), [h for h in no if not re.search(non_rx, h, re.I) or re.search(nil_rx, h, re.I)])

# ---------------------------------------------------------------- Royal Sundaram GCV 4W: the Nil Dep note
R = M["rsa_gcv4w_comp_to_config.py"]
YES = ["Business sourced with Nil Dep - payout will be 2% lower", "Business sourced with ZD - payout will be 2% lower", "Business sourced with Zero Dep - payout will be 2% lower",
       "Business sourced with Nil Depth - payout will be 2% lower"]
NO = ["Business sourced without Nil Dep - payout will be 2% lower", "Business sourced with and without ZD - payout will be 2% lower"]
check("Royal Sundaram: 'with Nil Dep / ZD / Zero Dep / Nil Depth - payout will be 2% lower' is the Nil Dep cut", all(R.P_ZD.search(t) for t in YES), [t for t in YES if not R.P_ZD.search(t)])
check("Royal Sundaram: 'without ...' and 'with and without ...' are not the cut", not any(R.P_ZD.search(t) for t in NO), [t for t in NO if R.P_ZD.search(t)])

passed = sum(1 for _, ok, _ in results if ok)
print(f"\n{passed} passed, {len(results) - passed} failed")
sys.exit(0 if passed == len(results) else 1)
