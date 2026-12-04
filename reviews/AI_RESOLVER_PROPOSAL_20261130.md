# AI edge-case resolver: audit and proposal (30 Nov 2026, revision 3)

**Status: Stage 0 approved and built** (results in section 10). No converter was changed. This revision adds your second answers to your [master playbook](MASTER_PLAYBOOK.md) and the decisions.

## 0. The hosted advisor: switched off

- Switched off on 30 Nov: `ADVISOR=0` and `ADVISOR_AUTO_APPLY=0` in `webapp\.env`, and the app restarted through the project's preview configuration. Its start-up log shows no advisor, and it had no outbound connection when checked. `tools\preflight\local_only_check.py` checks this from now on.
- Interactive Claude Code sessions, `/review-insurer` and `/fix-grid` included, are permitted (your answer). The 30 Nov audit had already read flagged note texts in this session.

## 1. Your decisions (30 Nov)

1. Local and offline model only (the 25 Nov rule stays); no insurer notes or labels to hosted Claude.
2. Testing-team feedback loop: diff their corrected CSV, check it against the raw grid, your approval, then rules, local correction memory and regression tests.
3. Skip the Royal Sundaram pilot; build the shared architecture and pilot Shriram.
4. Re-open the 28 Nov "keep flagged" notes for the resolver; every AI proposal goes to the "AI readings" sheet first, never straight into the upload.
5. Do not touch the ICICI converter; never run `run_tests.py --all`; include the Liberty green highlight and the SBI list as standalone code fixes.

Second round (30 Nov):

6. "Local only" covers automated scripts, batch runs and the web app; interactive Claude Code sessions are permitted.
7. Two playbook rules added: an IRDA payout is On OD at 15; the `>` symbol shifts each age boundary by .01.
8. Liberty stays as it is: 43.5T on every GEO.
9. Skill observations 3 and 9 to 18 applied; 2 and 4 parked; 1, 5, 6, 7 and 8 left open.
10. Stage 0 approved: commit the non-ICICI work, build the tools and tests, change no converter, bless nothing.

Third round (30 Nov, evening):

11. Magma two-wheelers with CPA stay at 13: the IRDA base is always 15 on OD, and the grid's note deducts 2 when CPA = Yes (a note modifier, not an exception).
12. Liberty's oldest age bands keep 15.01, 20.01 and 25.01.
13. Stage 0 committed separately (`0e48b0b`); Stage 1 starts: the feedback loop, then playbook alignment insurer by insurer.

## 2. Audit, refreshed on today's outputs

**434,333 upload rows, 63,998 flagged (14.7%).** ICICI commercial vehicle changed after the first audit (its session's work). One current upload per insurer and product, regression outputs of about 12:15 today.

| Upload | Rows | Flagged | Share |
|---|---:|---:|---:|
| Liberty (September) | 23,690 | 5,880 | 24.8% |
| Magma (October) | 39,102 | 0 | 0% |
| Royal Sundaram GCV (grid of 22 Oct) | 67,392 | 21,168 | 31.4% |
| Royal Sundaram Private Car (October) | 19,620 | 0 | 0% |
| United India (October) | 496 | 168 | 33.9% |
| Shriram broker (November) | 6,397 | 15 | 0.2% |
| Shriram two-wheeler (October) | 543 | 229 | 42.2% |
| Go Digit (November) | 134,310 | 828 | 0.6% |
| SBI (November) | 106,428 | 15,428 | 14.5% |
| ICICI commercial vehicle (November) | 21,552 | 8,821 | 40.9% |
| ICICI car and two-wheeler (November) | 3,342 | 0 | 0% |
| IndusInd (November) | 11,461 | 11,461 | 100% |

What holds the notes back (the first audit's grouping; a row with two kinds counts twice):

| Blocker | Notes | Flagged rows |
|---|---:|---:|
| A portal group or master name is missing | 22 | 19,774 |
| No upload column can express it | 25 | 16,509 |
| Not in the document, or grid and note disagree | 27 | 1,251 |
| Royal Sundaram discounts need an encoding rule | 6 | 21,168 |
| Row written, flag asks you to confirm | 50 | 1,339 |
| Fixable in code | 2 | 6,480 |

**The 95% target.** 85.3% of rows are clean today. 37,677 rows (8.7%) carry a note that needs a new portal field or the Royal Sundaram rule, so across all uploads clean cannot pass 91.3% until those exist. Uploads already above 95% clean: Magma, Royal Sundaram Private Car, Shriram broker, Go Digit, ICICI car and two-wheeler, and Liberty after its fix.

**Re-opened notes (decision 4).** 23,286 flagged rows are held only by earlier web-app answers (28 Nov; three rows by older ones): missing group 16,881; no upload column 4,666; not in the document 1,059; code fix 600; mixed 80. The resolver cannot create a group or a column, so for most of these its useful output is "what the rows become once group X exists". Playbook rule "All except X" (a comma-separated list of names) may unblock some missing-group rows without a new group, where the base list is in the master; Stage 0 counts them. IndusInd's 11,461 rows were decided 20 to 26 Nov, not 28 Nov (question 10).

## 3. The playbook against today's behaviour

| Rule | Today | Result |
|---|---|---|
| Month-over-month diff | `grid_doctor.py check` compares with a stored layout summary: capped rows, words and notes per sheet; no PDF; no mapping or make-condition diff; reports positions, not labels | new tool |
| Ignore hidden content | no converter skips hidden rows or columns; IndusInd reads them on purpose and warns. Hidden content holding data: Go Digit (14 columns on 5 sheets), ICICI Private Car (28 rows), Magma and SBI (1 column each), IndusInd (1 row). Magma and Shriram do not check for hidden sheets | change needed; effect on rows not yet measured |
| Ignore colours | no converter reads colours | already true; Liberty becomes the one approved colour rule |
| Footnote scope from the note's words | not measured (Royal Sundaram takes scope from the sheet a note sits under) | checked per insurer in Stage 0 |
| Blank and declined cells as 0% rows | most converters write many 0% rows; the Shriram broker converter writes none (nor does your accepted November upload) and omits declined RTOs and car or taxi EV rows; United omits rows that exist only through a missing annexure | **question 5** |
| Special text to the review sheet | the ICICI converter writes Council Call entries into the upload (decided in today's ICICI session) | **question 6** |
| Rate column routing | no difference: Liberty, both Royal Sundaram, SBI, both ICICI, IndusInd. Differences: Magma 13,049 rows (your upload has the same; all at payin 15, or 13 for two-wheelers with CPA, which is your "IRDA = On OD 15" rule), Go Digit 564, United 62, Shriram broker 67 (your accepted upload has the same; 50 are "OD + TP" cells), Shriram two-wheeler 11 | **question 4** |
| Lower rate, floor 0 | in force | no change |
| Exact decimals | at most 2 decimals written, except 53 ICICI rows (as in your upload). Of the percentage-fraction cells in the grids checked, only Royal Sundaram Private Car has more than 2 decimals (7 cells) | **question 8** |
| "All except X"; split combined values | the master check already reads comma lists name by name; no upload row carries a combined product, policy, fuel or class value | list building is new; splitting already holds |
| Age defaults and `.01` bands | Liberty writes 0-1.01 and 1.01-5.01 (10,640 rows), as your September upload does; others follow grid limits | **question 7** |
| `min < max` | no violation in any of the 12 uploads | can be switched on at once |
| Make group verbatim in the master | flagged today, not blocking. Rows with a name the 25 Oct master lacks: SBI 6,820 (a make group you confirmed on 28 Nov, and the High-End MB rows), IndusInd 730, Shriram two-wheeler 214 and broker 15 (they hold the "new mapping" warning), Go Digit 192, ICICI 10 | **question 9** |
| Review-sheet audit columns | new | in the resolver |

## 4. The two code fixes

**SBI school-bus decline list (600 rows).** The note names 25 clusters. All 25 match grid clusters, and all already pay 0, in our output and in your accepted November upload. The fix adds the list to the existing declined-cluster cross-check and removes the flag from all 600 rows. **No rate changes.** If a named cluster pays in a later month, or the list cannot be matched, the rows are flagged again. It replaces your earlier rule that this list stays flagged.

**Liberty 43.5T note (5,880 rows): decided.** The note names the GEOs highlighted in green (17 of 42); you decided to keep 43.5T on every GEO, as the converter and your September upload write it. No colour rule is built. What remains is removing the note's flag from the 5,880 rows (a small converter change, no rate changes), checked on the July grid too before any bless.

## 5. Architecture (local only)

```
raw grid -> month-over-month diff (new tool, labels only)
raw grid -> converter (parsing unchanged) -> upload CSV -> pre-upload checks (new tool, report only)
            converter run through a wrapper -> case file (flag, rows, grid row)
case file -> triage, no model -> local model on this machine + context pack -> typed rule proposal
proposal -> code validators -> "AI readings" sheet -> your approval -> (Stage 3) typed rules applied by code
```

- **Context pack and system prompt:** the master playbook, the insurer skill's rules, the matching part of its reference file, allowed column values, related master names, and local correction examples.
- **Proposal, not rows:** the model names an action, the filters and numbers, each number with a quote, and any words it did not understand. Code builds the rows, splits combined values and computes payout.
- **Validators** (any failure keeps the flag with a one-line reason): shape; every number and condition quoted from the source; no meaningful word left unexplained; names verbatim in the master; may only narrow the flagged rows; rate bounds; the playbook's range, split and age checks; two independent readings agree.
- **"AI readings" sheet:** the upload columns plus `raw_note_text`, `confidence_and_reason`, `exact_rule_applied`, the validator results and your decision. Confidence is computed by code from the validators and agreement; the model supplies only the reason, because a small model's own confidence is not evidence.
- **Model:** `Qwen3-4B-Instruct`, already on this machine with its offline server (`tools\wording_proposer`). On 25 Nov it read 40 of 44 Go Digit wordings against 43 for the rules, at 6 to 10 seconds each. Free-text remarks are harder and untested: the Shriram backtest decides. This machine has 15.6 GB of memory (about 2 GB free at my check) and no separate graphics card; the model server needs 4 to 5 GB.
- Accuracy will come mostly from the feedback loop's rules, not from the model.

## 6. Testing-team feedback loop

1. **Diff** their corrected CSV against the generated one (the existing deterministic key diff in `review_tool.py`).
2. **Raw-grid conflict check:** each changed row is traced to its grid row (the review profile names the hook) and the corrected value compared with that row's numbers, words and notes: supported by the grid, contradicts the grid (likely a slip), or not in the grid (a choice).
3. **Your approval**, one decision per group of changes. Nothing applies by itself.
4. **Three stores:** a typed rule file (code changes only for new structure), a local correction memory used as examples for the model, and a regression case from the approved rows (blessed only on your yes).

No Claude agents run in this automated loop. The `/review-insurer` flows use Claude agents in interactive sessions, which you permit.

## 7. Stages

**Before any code (done)**

- The non-ICICI work is committed as `9b72187` on the new local branch `stage0-foundations` (not pushed). The ICICI session's work stays uncommitted.
- The regression is not green: 2 of 26 cases differ, Go Digit October (flagged 10, now 90) and November (rows 134,179, now 134,310; flagged 436, now 828 - the 18 Nov work you never approved). An earlier version of this line also named United April; that was my counting mistake.

**Stage 0: foundations, no model, no existing converter edited (built; section 10)**

| New file | Does |
|---|---|
| `docs\master-playbook.md` | the playbook; `reviews\MASTER_PLAYBOOK.md` keeps the same rules |
| `tools\preflight\local_only_check.py` | is any automated part sending data to a hosted model |
| `tools\preflight\standing_notes.py`, `standing_reviewed.json` | a "no action" note that holds a number needs a reason |
| `tools\edge_cases\capture.py` | runs a converter through a wrapper that records each flag, its rows and grid row; the upload must be byte-identical to a plain run |
| `tools\edge_cases\triage.py`, `blockers.json` | blocker and earlier decision per note; re-opened ones marked |
| `tools\preflight\preflight_check.py` | range, verbatim-name, combined-value, routing and age report on any upload; never edits a file |
| `tools\preflight\mom_diff.py` | this month's raw grid against last month's: sheets, headings, row labels, notes, make conditions, RTO cluster mappings; hidden content ignored; labels only; Excel first, PDF later |
| `tools\edge_cases\README.md`, `tests\edge_cases_tests.py`, `tests\preflight_tests.py` | usage and tests, including refusal cases |

Existing files touched: `tests\run_tests.py` (two suites), `docs\tools.md`, `CLAUDE.md` (an index line and the local-only guardrail); your decisions in the decision log, the Liberty and Magma skills and references; the approved observations (review tooling, skill and documents). Not touched: converters, the shared block (the regression check requires it identical in every script, so a change there would change ICICI), baselines, `output\`, `master\`, web app code.

**Stage 0b: small code changes, each on its own** (backup, smallest change, test, row diff shown to you, the insurer's regression cases, an earlier month checked, bless only on your yes): the SBI school-bus list (600 flags, no rate change) and removing the Liberty 43.5T flag (5,880 flags, no rate change). Not started.

**Stage 1: feedback loop, then playbook rules.** The loop is built (section 11) and the alignment is measured ([PLAYBOOK_ALIGNMENT_20261201.md](PLAYBOOK_ALIGNMENT_20261201.md)). Rules are switched on insurer by insurer as you answer questions 4 to 9, each with its row diff first. Converter changes wait until the ICICI and make / model master API work is committed.

**Stage 2: Shriram pilot, shadow only.** Backtest on your accepted November export: flags re-created with the 4 Nov backup (first confirmed to predate the learned rules), those rules left out of the context, and only rows that differ from "do nothing" counted. Exit: no wrong row among accepted proposals; refusals listed.

**Stage 3:** approved readings apply by code (Shriram). **Stage 4:** other insurers one at a time; Royal Sundaram when you say.

## 8. Non-destructive testing

- Tests run in a disposable copy of the project without `output\`, so nothing can reach your files.
- `output\` is listed with sizes and checksums before and after, as proof.
- Never `run_tests.py --all`; single suites by name; `check_regressions.py --only <case>`; never `--bless` without your yes.
- No web app job, master file or portal action.

## 9. Questions for you

| # | Needed before | Question | My recommendation |
|---|---|---|---|
| 1 | now | Switch the hosted web advisor and auto-apply off? | **done** |
| 2 | now | Does "local only" also cover development sessions and the review flows? | **answered:** no, interactive sessions are permitted |
| 3 | Stage 0b | Liberty: 43.5T only on green GEOs, or everywhere? | **answered:** everywhere; removing its flag needs a small converter change |
| 4 | Stage 1 | Routing table or the grid's own basis when they differ? | **half answered:** IRDA is On OD 15. Still open: "OD + TP" cells and other stated bases (recommended: the grid's basis) |
| 5 | Stage 1 | Add 0% rows for declined and blank cells to Shriram too, unlike your accepted upload? | yes from the next month, after you see the added rows |
| 6 | Stage 1 | ICICI Council Call rows: stay in the upload or move to the review sheet? | keep rows code can write; review sheet for those it cannot |
| 7 | Stage 1 | Liberty ages: keep 0-1.01 or move to 0-1? | **answered** by the `>` rule: 0-1.01 stays |
| 8 | Stage 1 | Exact decimals for Royal Sundaram Private Car too? | yes, your newer rule |
| 9 | Stage 1 | "Hard" name check: block the file or flag the rows? Please also export a fresh make/model master. | flag and list loudly; never upload a flagged row |
| 10 | Stage 2 | Re-open IndusInd's 20 to 26 Nov decisions too? | no: they need portal fields or groups |
| 11 | Stage 2 | Measure the 95% as rows unflagged and left unchanged by the testing team, per upload? | yes |
| 12 | Stage 1 | Oldest age band: the `>` example ends at 99; Liberty ends at 15.01 (comprehensive) and 20.01 or 25.01 (SATP), as your upload does. Change? | **answered:** keep 15.01, 20.01, 25.01 |
| 13 | Stage 1 | IRDA "always 15%": should Magma's two-wheeler rows with CPA stay 13 (15 less the CPA cut, 1,970 rows)? | **answered:** keep 13; the grid's CPA note deducts 2 on top of the IRDA base of 15 |

## 10. Stage 0 as built: results (30 Nov)

- Verified in a disposable copy without the output folder. Your uploads in `output` are identical before and after (23 files, same checksums). No `--all`; nothing blessed.
- Regression: 24 of 26 cases match their baselines; the two Go Digit cases differ as above.
- Quick test suites: 34 of 36 pass, the two new ones included (23 and 40 checks). `rsa_tests_notes.py` fails the same way on the commit made before Stage 0 (the "valid till" date wording). `llm_proposer_tests.py` needed git, which the copy lacked, and passes with it.
- Capture: all 12 current uploads are byte-identical to plain runs; grid rows are traced in the Shriram broker, Shriram two-wheeler and Go Digit converters.
- Triage: 132 notes, none unsorted; 36 re-opened for the resolver.
- Upload checks on today's outputs: hard findings only about make names (the master export is dated 25 Oct; some Shriram cells hold the "new mapping" warning). Worth a look: age bands of one card with gaps or overlaps (Go Digit, ICICI commercial vehicle, Shriram), and Magma's 1,970 two-wheeler rows on OD 13.
- Standing notes holding a number: 27; 11 have no checked reason yet.

## 11. Stage 1 so far: the feedback loop (1 Dec)

- `tools/feedback/loop.py`: review (the testers' file against ours, each change checked against the grid), your decision per group, then rename rules, a correction memory and regression cases; replay and verify. Rates are never stored as rules.
- Dry run on your accepted November Shriram upload against ours: 17 groups of changes; it found the 10 STP rows typed with NCB, a make group that drops "Bolero" although the grid row says it, and the 40 versus 42.5 question. Workbook: [corrections.xlsx](feedback/2026-11_shriram_dryrun/corrections.xlsx). Nothing is stored until you decide.
- A rehearsal in a disposable copy ran capture, review, apply and verify end to end: the rename rule held; the rate change correctly waits for a converter rule.
- Tests: the loop 29 checks, the upload check 43, capture and triage 22, in a disposable copy.
