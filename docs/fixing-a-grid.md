# Fixing a converter: the self-healing job, the rules for any fix, token use

> Moved from `CLAUDE.md` on 26 Nov 2026 (that file is now a lean index). **Read this when** you are about to edit any converter (`/fix-grid` and the review flows included).

## When a grid's format changes (the "self-healing" job)

Use `/fix-grid <grid path(s)>`. In short: read `lessons_learned.md`, reproduce the stop with `--no-prompt`, look at the
layout with `grid_doctor.py`, make the smallest fix, prove it with `check_regressions.py`, show the user the evidence,
then record what was learned. A fix is only done when `python check_regressions.py` prints `ALL OK`.

## Rules for any fix
1. **Read `lessons_learned.md` first.** The standing user rules at the bottom of it are not up for debate
   (DD/MM/YYYY dates, rates only from the grid, PO = PI - 7 floor 0, IRDA handling, fixed Pan India Private Car 27/25, ids, units).
2. **Never invent a rate and never ask the user for one.** If a number cannot be read from the grid, the script asks which
   column to use (or to write 0 / leave rows out) - it never guesses, and it never drops rows silently. A rule that only a NOTE
   states and the script cannot read is flagged in `remarks` (see `docs/remarks-and-notes.md`), not asked about.
3. **Turn ambiguity into a question, not a hard-coded guess.** Use the existing `Asker` (`ask.choose`, `ask.confirm`, `ask.decide`)
   with `short=`/`memo` so the same question is asked once per run. Find columns by header text (ignoring spaces and
   capitals via `label_key` / `slab_key`), never by position.
4. **Smallest change.** Edit the function that failed, not the whole file. Do not restructure or rename.
5. **All scripts share one block, and it lives once in `grid_core/engine.py`.** A converter that calls `grid_core.install(globals(), ...)` carries no copy of it; edit the engine there and run `python sync_shared.py grid_core/engine.py`, which refreshes any converter that still carries the copy (between the `# %% ---- QUESTIONS` and `# %% ---- READING THE ...` headings). `check_regressions.py` fails when a copy differs from the engine
   (and run `tests/service_tests.py`: the web app depends on the service mode in that block). A script's own lines after the install (`RTO_NAMES`, `MAKE_DEFINITIONS`, a `global` write) stay in the script: the engine runs in the script's own namespace and sees them.
6. **Back up before editing**: copy the script to `backups\<name>.<yyyymmdd-hhmm>.py` (this folder is not under git).
7. **Spot-check against the Excel itself**, independently of the script: pick 3-5 cells in the new grid with openpyxl and
   confirm the matching output rows carry the same rate (remember Liberty x100 and PO = PI - 7). Pick each cell BY LABELS - the row's label cell and the column's header chain, found by searching the sheet for those texts - never by a typed address: the next grid moves every address.
8. **Stop and ask the user** when a column's meaning is unclear, a sheet looks like a different product, row counts move by
   more than ~5% with no explanation in the layout diff, or the only way forward is a guess. A column that keeps a
   plausible name and number range but changes *meaning* cannot be detected by any script - say so when it is possible.
9. Never overwrite a file in `output\` the user may have uploaded already; write to `output\` with the script's own naming. Test suites must not write there either (F-58: the Colab-flow tests of the slow suites did, under the names of a real September / October run; they use a temp folder now): after running any suite check `find output -newermt <today>`.
10. After the user accepts: `grid_doctor.py snapshot`, add an entry to `lessons_learned.md`, and (with the user's OK) add the
    new grid to `regression\cases.json` (copy it into `regression\inputs\`) and `--bless`.

## Keeping token use low (this runs on a Pro plan)
Do not read a 1,400-line script top to bottom. `grep` for the function named in the error, read just that function.
Do not dump whole sheets; use `grid_doctor.py dump`, and read specific cells with openpyxl when needed.
Run `check_regressions.py` once at the end (about a minute), not after every edit; use `--only <case>` while iterating.
Before you call a change done: `check_regressions.py` says ALL OK and `tests/run_tests.py` passes (add `--all` if you touched the shared block).
