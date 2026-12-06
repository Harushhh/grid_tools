---
name: liberty-grid
description: Liberty General knowledge for grid_tools - the Liberty "Branch Grid" workbook (.xlsx: PC TW_Comp and SAOD, TW SATP, PC SATP, CV <7.5T and CV >7.5T sheets with a Volume Slab column) converted to LIBERTY_UPLOAD_<yyyy-mm>.csv by liberty_grid_to_config.py. Load it with grid-converter whenever the user sends a Liberty grid or a Liberty rates_export to review, or asks about volume slabs, the fixed Pan India Private Car 27 / 25 rows, the EV column question, or what the Liberty script does.
---

# Liberty - Branch Grid

Dedicated reference: `LIBERTY_GRID.md` (this insurer's whole grid and script in one rule-based file - read it when you need more than this short memory; keep it true in the same job, then `learn.py skill`).

Detail: `AGENT_CONTEXT.md` section 7.1, `LIBERTY_GRID.md` (section "Current-state reference"), `lessons_learned.md` (2026-07 liberty entries).

## Status and checks
Regression cases `liberty_sep26` (23,690 rows) and `liberty_jul26` (23,154 rows); tests `tests/liberty_tests.py`, `tests/liberty_interactive_tests.py` (run in `--all`). Master flags on the CV >7.5T sheet: ASSAM and TELANGANA (the master's spelling differs) - flagged by `check_names`, never mapped.
- (5 Dec 2026) The shared block (question layer, cell readers, ManualReview, CSV writer, masters) is no longer pasted into liberty_grid_to_config.py: it lives once in grid_core/engine.py and the script installs it where the block used to be (grid_core.install(globals(), insurer, script), after a path bootstrap because python -I leaves the folder of the script off the module path). Names, run state and the script's own overrides behave as before; edit shared code in the engine (sync_shared.py is retired; check_regressions.py fails on a private copy). Every regression output stayed byte-identical (PLAN_90_AUTOMATION.md, Phase 2).

## Run it
```
.venv/Scripts/python.exe liberty_grid_to_config.py --grid "<Branch Grid>.xlsx" --from-date DD/MM/YYYY --to-date DD/MM/YYYY --ref "<their last export>.csv" [--no-prompt]
```
Output `output\liberty\LIBERTY_UPLOAD_<yyyy-mm>.csv` (+ review workbook).

## How the grid becomes rows
- Sheets: `PC TW_Comp and SAOD` (TW 1+1 and SAOD, slab `50k-1.5L`; the PC columns on it are NOT used), `TW SATP`, `PC SATP`, `CV <7.5T Comp & SATP`, `CV >7.5T Comp & SATP` (comprehensive and SATP tables side by side, slab `< 1.5L`). Geo rows carry a volume-slab column found by the header `Volume Slab`; slab names are compared with `slab_key` (ignoring spaces and capitals: GOA and the MAHARASHTRA geos write `<1.5L`).
- **Cells are fractions (0.25 = 25%): the output is x100.** TW comp 1+1 (Bike / Scooter, On Net) + SAOD (On OD), TW STP by cc, PC STP by cc and fuel (LPG uses the CNG column; Electric from the EV column), CV comp (On Net) and STP (On TP) by age (NEW 0-1.01, 1-5, 5-10, 10+) x column (Upto 2.5T ... 20-40T), PCV 3W, GCV 3W, Tractor, MISCD.
- `new_rto_list`: the cluster / geo name by default; with `GRID_RTO_NAMES=group` it is the master's group `RTO_PREFIX[sheet]` + geo (`LIBERTY_PC_TW_APR26_`, `LIBERTY_GCV_4W_<7.5T_APR26_`, `LIBERTY_GCV_4W>7.5T_APR26_`; the `APR26` stays whatever the grid's month - change `RTO_PREFIX` only when the master gets new Liberty groups). The Pan India Private Car rows stay `ALLINDIA`.

## Rules the user has set (do not re-ask)
- **Pan India Private Car comprehensive / SAOD = 27 / 25 on `ALLINDIA`** (a setting, 10 rows, not in the grid; must never be dropped). Liberty `id` = 1 on every row. Liberty slabs: `50k-1.5L` for PC / TW, `< 1.5L` for CV.
- A missing column is a question, never a guess and never a silent 0: when the PC SATP sheet has no EV column the person chooses ("Electric same as Petrol" = the three Petrol cc columns, each keeping its cc band).
- Text above the tables that is not in `STANDING_NOTES` is flagged on that sheet's rows (e.g. "HCV3 upto 43.5T for the GEOs highlighted in green" - a colour rule - on the CV >7.5T rows).
- (28 Nov 2026) Standard RTO workflow (all insurers): an unchanged RTO cluster reuses last month's portal group name; a changed or new one is flagged for the user to create, upload and name. Not built yet - see docs/names-and-masters.md; do not switch the naming mode without their go-ahead.
- (30 Nov 2026) Keep HCV3 up to 43.5T on every GEO although the note names the green-highlighted GEOs; do not build a colour rule. The flag stays until a converter change removes it. The oldest age bands keep today's upper limits (15.01 comprehensive; 20.01 or 25.01 SATP), not 99, although the playbook's '>' example ends at 99 (the user, 30 Nov 2026).
- (2 Dec 2026) Zero-dep wording is the global rule (grid-converter section 6): ZD, Zero Dep, Zero Depth, Nil Dep and Nil Depth are one thing; with = is_zd YES, without / NZD = NO, with and without = one row each; STP is always NA. This script reads no zero-dep wording yet: such a note is flagged, never dropped (the shared short-note check); build the reader on the shared vocabulary (zd_plain, ZD_BOTH_RX, split_zd_both) when one appears.

## Monthly procedure (on top of grid-converter section 2)
`grid_doctor.py check` first (columns move: the slab column moved in July). Run with `--ref`. Spot-check 3-5 cells **x100** (e.g. GOA 7.5-12T bands). Read the geos the master lacks.
- **Their corrected export (Job E):** run the flow `liberty-review` (`/review-insurer liberty <verified.csv> <generated.csv> <grid>`; the profile is `tools/insurer_review/profiles/liberty.json`). It rebuilds your output the tested way, diffs it against their file by key with one key column relaxed at a time, clusters the differences, traces each cluster to the grid by labels, proposes rules in words, asks only for the decisions a person can make (where their file contradicts the document, the document wins and they are asked once), fixes the script by rules, syncs this skill and the playbook, and verifies it (`tools/insurer_review/README.md`).

## Traps seen
Slab column moved when SPOC / ZH columns were added (find columns by header, never by position); `<1.5L` vs `< 1.5L`; no Electric column in PC SATP. Liberty cells are fractions - the only converter where the output is x100.
- (11 Nov 2026) Structure shifts (11 Nov 2026): the 'Geo Segment' header is found in any column (not only the leftmost column), a sheet that is not called 'PC TW_Comp and SAOD' / 'TW SATP' / 'PC SATP' / 'CV <7.5T ...' is found by its COLUMNS (`sheet_by_columns`: at least 80% of the role's columns and clearly more than any other sheet; the run says which sheet it used), a twin header is asked about (`Block.dups`). Harness: `tests/structure_shift_tests.py` (every operator IDENTICAL, a banner in title_rows only adds a remark).

## Open items
None recorded in `AGENT_CONTEXT.md` 7.1. The acceptance of the July / September uploads is not written down there: ask the user for their upload as the answer key each month.
