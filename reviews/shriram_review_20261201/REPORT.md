# Shriram November 2026 - converter output against your corrected export

Reviewed 1 Dec 2026, updated 2 Dec 2026 with your answers. Inputs: the raw broker grid, `SHRIRAM_UPLOAD_2026-11 (3).csv` (generated), `SHRIRAM_REVIEW_2026-11 (2).xlsx` (flags), `rates_export (69).csv` (your corrected export).

## 1. How it was checked

* The generated file is the web app's run of 28 Nov, made from **your working copy** of the grid (with your `RTO` column), not from the raw grid. Rebuilt from that job's grid and standing notes it is **byte for byte identical**, so every comparison is against what the converter really did.
* Every output row was traced back to its grid row and every difference given one cause. Everything ran locally; the make / model master came from the exported workbooks, never the portal API.
* The raw grid differs from your working copy: 22 more rate rows (the Pan India school / corporate bus rows and the Assam / Tripura block) and no `RTO` column. Your export holds none of those 22 rows.

## 2. Every difference, by cause (generated 6,397 rows, your export 6,394; 6,041 identical before 2 Dec)

| Rows | Cause | Who is right | Already so on 4 Nov |
|---:|---|---|---|
| 214 | You renamed RTO groups from `JUNE26` to November names (UP, Haryana) | your RTO column; not in the grid | no |
| 10 | STP rows with NCB `YES` (their RTO groups also renamed) | rule: STP is always `NA` | the `YES` yes, the names no |
| 70 | `Garbage Carrier, Garbage Compactor` missing from your exclusion T&C | your 4 Nov decision: write it | yes |
| 14 | Make-group warning cells that you filled with portal groups | the Excel master is old; a live run reads the portal | yes |
| 13 | Delhi NCR car RTO group renamed or merged | your RTO column | yes |
| 10 | `Mahindra` typed for `Mahindra_ex_Bolero` (Delhi goods) | grid (confirmed 4 Nov) | yes |
| 6 | Your merged 1+3 RTO list (the HP and JK rows) | your consolidation; not built | yes |
| 6 | Discount floors you set by hand (5 Punjab goods, 1 Gujarat petrol) | **now set by your rule of 2 Dec** | no |
| 3 | West Bengal taxi STP at 42.5 | rule: the lower of two payins, 40 | yes |
| 3 + 3 only generated | Gujarat petrol STP kept as one cc band | grid excludes 1001-1500 cc: **confirmed 2 Dec** (UW REMARKS) | yes |
| 4 only generated | West Bengal taxi without nil dep, 42.5 | grid (confirmed 4 Nov) | yes |
| 4 only in yours | Diesel goods 3W for MP / RJ | grid says other than diesel (confirmed 4 Nov) | yes |

**No difference is a payin or payout the converter read wrongly.** All 15 flagged rows of the old review file you filled with portal make groups.

Since your 4 November export you changed exactly 230 rows: 224 RTO group names and 6 discount floors.

## 3. What changed in the converter (your answers of 2 Dec)

1. **A misspelt state no longer drops rows** (1 Dec). `HIMANCHAL PRADESH` and a lone `ASSAM` were left out of a raw-grid run with only a warning; they are converted now and the run says so.
2. **Colliding discount slabs start at the highest lower limit** (your rule). `GCCV LCV up to 3500` at 90% over sub-slabs of 80, 80 and 75 is **80 to 90**. Rows are compared per RTO name (your own column), never per state alone, and only within the same make group (or a group that prices every make, for an `Additional Slab`); NCB / zero-dep values that differ keep rows apart. 27 rows in 6 segments, listed in the new review sheet `Discount floors set`:

| Segment | Floor now | Your 1 Dec export |
|---|---:|---|
| Delhi NCR taxi add-on (80%) | 70.01 | 0 |
| Gujarat petrol `NCB =>20%` | 70.01 | 70.01 on petrol, 0 on CNG / LPG |
| Himachal goods add-on (90%), both make groups | 75.01 | 0 |
| Punjab / Chandigarh goods add-on (90%), both make groups | 80.01 | 80.01 on one make group, 0 on Mahindra |

   **19 rows that matched your 1 Dec export now differ** (Delhi taxi 4, Himachal goods 10, Punjab Mahindra 5): your export has floor 0 there, your rule says otherwise, so those portal rows need the floor. 5 Punjab rows now match.
3. **Zero depreciation, every insurer** (your global rule). `ZD`, `Zero Dep`, `Zero Depth`, `Zero Depreciation`, `Nil Dep`, `Nil Depth` are one thing: *with* = `is_zd` YES, *without* / `NZD` = NO, *with and without* = one YES row and one NO row, STP always `NA`. The vocabulary is written once, in the block shared by all eleven converters; Shriram, IndusInd, ICICI, Go Digit, SBI and Royal Sundaram read it, and a short note about zero dep is never dropped as a label. In Shriram this fixed two silent misreads: `With ZD` lost its two-letter word without a flag, and `with and without nil dep` was read as *without* only. Your example `SMP add-on compulsory with and without ZD` is now the SMP T&C on a YES row and a NO row, nothing flagged.
4. **No code change needed** for the rest of your answers: the RTO column is already used exactly as typed (no reuse-last-month workflow for Shriram, no question about the names in it), and the 1001-1500 cc split under UW REMARKS stays.

| Run | Before 2 Dec | After |
|---|---|---|
| Your working copy | 6,041 rows identical to your export | 6,027 (19 now differ by your floor rule, 5 now match); nothing but `tariff_min` of the 27 rows moved |
| Raw grid | 5,681 | 5,667 (the same 14); 5,651 before 1 Dec |
| 22 other regression outputs (every other insurer, the 2W) | - | **byte for byte the same** as before the change |

## 4. Not converted, or still flagged on the raw grid

* `PCCV 4W 11 to 15` and `PCCV 4W others` are not converted (your October and November exports hold no rows for them); the sheet `PCV 6+1 Short-term policy` is not converted (no portal sub-product).
* Assam / Tripura remarks (make lists, `Upto 1500 CC`, break-in conditions, TR-only wording) stay flagged. You book no cases there (26 Oct): delete those rows before uploading a raw-grid run.
* A blank RTO cell still falls back to the master lookup (your 31 Oct decision); without an `RTO` column the raw grid looks every name up (313 rows say a new group or make mapping is needed).

## 5. Verification

* Before any change, the old converter rebuilt your generated file byte for byte.
* `tests/shriram_tests.py` **223 of 223**; new `tests/zd_rule_tests.py` **85 of 85** (the vocabulary against all eleven scripts and each reader). 19 deliberate breakages of the new rules were each caught.
* All 26 regression cases in a disposable copy: 22 byte-identical to before; the four Shriram broker cases moved on `tariff_min` of the 27 floor rows only and were re-blessed on 2 Dec 2026 on your yes (nothing else in `baseline.json` changed); `godigit_oct26` and `godigit_nov26` differ as they did before this review (unblessed November work).
* Full suites (`--all`, because the shared block changed) in the copy: 39 of 45 suites pass. The six that do not were already red on 26 Nov and 1 Dec and none loads a file this review changed: a Royal Sundaram date-wording check, the Magma interactive suite (stale, crashes in its own file read), one Liberty check, five Liberty interactive checks, the Royal Sundaram Private Car header-noise shift, and a review-tool rebuild that reads the portal's live list (the copy has no `.env`).
* Nothing under `output\` changed; no converter run used the portal API.

## 6. Files in this folder

* `SHRIRAM_UPLOAD_2026-11_new.csv` and `SHRIRAM_REVIEW_2026-11_new.xlsx` - the updated converter on your working copy (nothing in `output\` was touched); the workbook has the new sheet `Discount floors set`.
* `differences_vs_your_export.csv` - every difference, grouped, with both values.
