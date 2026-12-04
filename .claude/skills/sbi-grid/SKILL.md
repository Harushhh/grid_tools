---
name: sbi-grid
description: SBI General knowledge for grid_tools - the "Agent, C & D Cat. Broker Grid" workbook (ONE wide rate sheet of 54 RTO clusters x ~111 labelled columns under merged headers, plus 'PV SAOD- HIGHEND Enabler', 'RTO Cluster Mapping' and the declined make / model lists) converted to SBI_UPLOAD_<yyyy-mm>.csv by sbi_grid_to_config.py. Load it with grid-converter whenever the user sends an SBI grid, an SBI rates_export to review, or asks about the premium slab (Pvt Car Slab / CV Slab), High-End models, declined clusters, the DL +2% note, EV declines, or what the SBI script got wrong.
---

# SBI General - broker grid (Agency, C & D)

Dedicated reference: `SBI_GRID.md` (this insurer's whole grid and script in one rule-based file - read it when you need more than this short memory; keep it true in the same job, then `learn.py skill`).

Detail: `AGENT_CONTEXT.md` section 7.9, `SBI_GRID.md` (section "Current-state reference"), P-46..P-50, F-39, F-41, `lessons_learned.md` (2026-11 sbi entries).

## Status
First build 2 Nov 2026; the **November 2026 output was ACCEPTED by the user on 3 Nov 2026** (cases `sbi_nov26` - 106,428 rows, answer key `rates_export (74).csv` - and `sbi_oct26`, layout snapshot `sbi_nov26`, tests in `tests/sbi_tests.py`).
- (11 Nov 2026) Structure shifts (11 Nov 2026): audited with 17 operators (renamed / reordered / extra / hidden sheets, rows and columns inserted, blank rows, header noise ...): identical output for all; a banner above the table is flagged in remarks. `Ctx.one` already stops when two columns match one header chain. No change was needed.
- (28 Nov 2026) December review (the November grid uploaded from 01/12/2026): the user's corrected export differed in three ways; two became rules (the Mahindra Supro make groups, the tractor 'Decline Rto's' group), the third (MB Class rows deleted) stays written and flagged by their confirmation. The converter now equals their file except those 340 rows. tests/sbi_tests.py 125 checks. The baselines sbi_nov26 / sbi_oct26 were re-blessed the same day with the user's yes.

## Run it
```
.venv/Scripts/python.exe sbi_grid_to_config.py --grid "<grid>.xlsx" --from-date DD/MM/YYYY --to-date DD/MM/YYYY --ref "<their last export>.csv" [--pc-slab "1L-3L"|none] [--cv-slab "3L-4.99L"|none] --no-prompt
```
Output `output\sbi\SBI_UPLOAD_<yyyy-mm>.csv` + `SBI_REVIEW_<yyyy-mm>.xlsx`. The premium slabs are ASKED every month on the command line (the user's rule, 1 Nov): without `--pc-slab` / `--cv-slab` the run stops with the question. In the web app the saved answers are applied (the user, 28 Nov 2026).

## How it reads the grid - NOTHING BY CELL ADDRESS (the user, 1 Nov: SBI changes this layout all the time)
`RateTable` turns the merged header of every column into a chain of texts; every block is found by header regexes (`GCV_BLOCKS`, `find_cols`, `Ctx.pair` / `Ctx.one`). A block that is missing, a labelled column no rule reads (even an empty one) and a cluster only one sheet knows are WARNED about and listed in `Not written`. Rules come from the TEXT of the notes (`read_rules`, `RULE_TABLE`, `collect_notes`): ages per product, non-NCB cuts, High-End non-NCB = 0, taxi / car SATP cuts, TW cc 500, fuel declines (`read_fuel_declines`), the DL uplift (`read_uplifts`), a model a note adds to a weight band's Tata makes (`read_model_additions`), the RTOs a tractor / harvester note declines (`read_rto_declines`), the non-doable AP RTOs, the slab notes, the validity dates. `take()` uses up the words a rule understood; a number left over is flagged. A rule whose note has gone is ASKED about (last month's value first, `LAST_KNOWN`), never silently kept; a vanished fuel decline / uplift / added model / RTO decline only warns (`LAST_FUEL_DECLINES`, `LAST_UPLIFTS`, `LAST_MODEL_ADDS`, `LAST_RTO_DECLINES`).

## Rules the user has set (do not re-ask)
- Slab: 'Pvt Car Slab' (1L-3L -1 / 50K-1L -2 / 15K-50K -3) applies to **Private Car ONLY**; 'CV Slab' to everything else; **two-wheelers have NO slab** (3 Nov). An adjustment applies only to the family a note names - never by analogy (F-41). The `<15K` IRDA slab is not built. High-End rates are as printed (the enabler sheet's 20).
- Rows: Comp = 1+1 On Net, SATP = STP On TP, SAOD = On OD; blank / zero cell = a ZERO card; payout = payin - 7 floor 0; unchanged rows do NOT keep an old from_date.
- `In PCV 3W EV Decline` (any product, any fuel decline note) = no rows of that fuel. `additional 2% - DL Registration Vehical 2.5 to 3.5 Segment Only` is APPLIED: GCV 4W weight bands inside 2500.01-3500.01, Comp and SATP, the whole cluster `DL - NCR` (as the user did by hand).
- The 340 High-End 'MB Class' rows (no make group in the master) stay written and FLAGGED; two-wheeler rows ALWAYS carry `user_id` 2966; the School Bus 'Decline Cluster' list stays flagged only (no cross-check entry); STP rows have NCB / ZD `NA`.
- The `Declined cluster` notes are CROSS-CHECKED with the grid (P-48): a declined cluster must pay nothing and a cluster that pays nothing must be named; each gap is flagged on its rows only.
- (28 Nov 2026) 'Mahindra Supro is added and considered under the Grid of Upto 2.0 T-All makes & 2.0-2.5T Tata makes' is a RULE (it was a standing note): GCV 4W 2.0-2.5 t Tata rows = TATA,Mahindra_Supro, other-makes rows = SBI_Below_3.5T_GCV4W_MAKES_EX_TATA_SUPRO; up to 2.0 t keeps the all-makes group, 2.5-3.5 t unchanged. Another model or wording stays flagged (ADDED_MODELS); a vanished note warns.
- (28 Nov 2026) 'Decline Rto's :- MH20,...' under the label 'Tractor & Harvester' is APPLIED to the MISCD tractor and harvester rows of the cluster that holds those RTOs: the portal group of the cluster without them (SBI_OCT26_MH_-_Rest_MISD_EX_20_22_23_24_25_26_38_44_55_21; a master group with exactly the remaining RTOs wins); cluster mode writes the condition in plain English, as for AP. GCV Tractor is not touched; other labels are not read.
- (28 Nov 2026) Confirmed by the user: use those two new group names although master (dated 25 Oct) lacks them (their rows are flagged until a fresh portal export is in master); the MB Class rows stay written and flagged (asked again because their export had deleted them).
- (28 Nov 2026) Standard RTO workflow (all insurers): an unchanged RTO cluster reuses last month's portal group name; a changed or new one is flagged for the user to create, upload and name. Not built yet - see docs/names-and-masters.md; do not switch the naming mode without their go-ahead.
- (28 Nov 2026) Web app memory: premium slabs applied from the saved answers; every card left flagged (unapplied notes; the MB Class and ..._EX_TATA_SUPRO names) is a 'kept' rule - it closes itself, the upload keeps the warning, a changed text or number asks again.
- (2 Dec 2026) Zero-dep wording is the global rule (grid-converter section 6): ZD, Zero Dep, Zero Depth, Nil Dep and Nil Depth are one thing; with = is_zd YES, without / NZD = NO, with and without = one row each; STP is always NA. The reader here calls the shared vocabulary (zd_plain, ZD_BOTH_RX, split_zd_both).

## Monthly procedure (on top of grid-converter section 2)
1. `grid_doctor.py check`; read each changed note. 2. Run; answer the two slab questions from the grid's own notes (October = -1 / -1). 3. **Print every note of the sheet with its fate** (rule / standing / flagged) - a note with no fate was dropped (F-39). 4. Compare with their export (`--ref`); explain every number: differences from their upload are listed in the case note (document wins, 25 Oct). 5. Spot-check 3-5 cells against the workbook (cell minus slab, payout - 7). 6. Review against their corrections if they send an export (grid-converter Job E).
- **Their corrected export (Job E):** run the flow `sbi-review` (`/review-insurer sbi <verified.csv> <generated.csv> <grid>`; the profile is `tools/insurer_review/profiles/sbi.json`). It rebuilds your output the tested way, diffs it against their file by key with one key column relaxed at a time, clusters the differences, traces each cluster to the grid by labels, proposes rules in words, asks only for the decisions a person can make (where their file contradicts the document, the document wins and they are asked once), fixes the script by rules, syncs this skill and the playbook, and verifies it (`tools/insurer_review/README.md`).

## Traps seen
F-39 (a 20-character decline note dropped by the shared 25-char floor; SBI flags a whole unread note from 8 chars, `MIN_NOTE_CHARS`, and keeps 25 for the leftover of a read note), F-41 (slab extended by analogy), P-47 (text scanner), P-48 (declined clusters), P-49 (fuel declines), P-50 (uplift note, read as a WHOLE sentence). Scratch scripts: `df["product"]`, not `df.product` (pandas 3).
- (28 Nov 2026) A STANDING_NOTES entry (Mahindra Supro) hid a condition the user applied by hand: test the standing list against every corrected export. A note shorter than its product label used to be read as the label (fixed in collect_notes).
- (28 Nov 2026) The web app's AI advisor (auto-apply on) mapped the new ..._EX_TATA_SUPRO group to ..._EX_TATA in a real run, undoing the Supro rule: its name rule compared only numbers. Fixed the same day (it applies only the same name written differently; a later run drops a saved swap and asks), loaded when the app restarts. Still check any card marked 'Auto-applied by AI' before an upload.

## Open items
The November PCV 3W block HEADER also says "(EV Decline)" - the script reads only the note (idea: read the header too). Their portal data oddity (TW row id 7, payin 30 / payout 0, in the November export) is theirs, not the script's.
- (28 Nov 2026) Waiting for the user: a fresh master export with the two new groups; the December upload starts after the grid's own November validity (flagged to them, not answered).
- (28 Nov 2026) Closed 'Leave flagged' on the user's choice: TN27 (cluster TN - Rest) is paid 6-22 points below the Chennai (TN - C) grid its note names, and the seven Kolkata taxi RTOs sit in WB - Rest 1 / 2, about 7 points below WB - K. Build these two as rules only if the user asks. The web app's three SBI jobs were re-run with the 28 Nov rules and are Done.
