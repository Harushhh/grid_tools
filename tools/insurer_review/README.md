# insurer_review - one review and self-correction flow per insurer

You give, for ONE insurer and ONE month: **(1)** your manually verified CSV (your corrected portal export: the target), **(2)** the generated CSV the script gave, **(3)** the raw grid.
The flow finds where the conversion logic fell short, fixes that insurer's script by rules, syncs the insurer's skill and playbook, and proves the result. It is Job E of the `grid-converter`
skill (AGENT_CONTEXT.md 5.4) made repeatable. Start it with `/review-insurer <insurer> <verified.csv> <generated.csv> <grid>` or with the Workflow tool: `Workflow({name: "<insurer>-review", args: {...}})`.

## The stages

| Stage | Who | What |
|---|---|---|
| Intake | tool + one small agent | both files are upload files; the generated file is REBUILT from your grid the tested way (the profile's recipe, a clean environment, the same dates / answers / earlier upload) and must equal the file you were given: until it does, the audit would compare against a guess |
| Audit | tool (`review_tool.py diff --insurer <x>`) | identical rows; rows with the same key but other values; rows that pair up once ONE key column is relaxed ("N rows changed the RTO list"), systematic renames as one cluster; one-sided rows; the fate of every flagged note (kept as written / changed / key edited / removed); for each big cluster the places where YOUR recorded decisions (the insurer skill, its playbook, the decision log, the lessons) name the same texts. The tool writes its own text of the report to `summary.txt`: a report to you is quoted from there |
| Analyse | one agent per cluster (three at a time) | first reads those recorded decisions (your export is made BEFORE the decisions you take while reviewing it, so a difference you already decided looks like a converter mistake); then traces the cluster to its grid row BY LABELS, reads the note beside it, classifies the cause, proposes a rule in words and where it goes |
| Decide | you | only what a person can decide: where your file contradicts the document (the document wins: ask once), a name that is not in the master, a difference that cannot be derived from the grid. NEVER what a recorded decision already settles: the engine drops such a question whatever the analyst says |
| Fix | one agent per rule, one after the other | backup, the smallest edit, a test that fails without it, the insurer's tests, the code lint |
| Docs | one agent | the insurer skill (`learn.py skill`), the playbook, the decision log, lessons - all rule-based, no cell references |
| Verify | tools + agents, at most two repair rounds | the accuracy gate (nothing differs from your file except accepted differences), the regression cases, code and docs lints, an adversarial review |

`mode: "audit"` stops after Decide and changes nothing. `mode: "fix"` applies the rules once every decision is answered. `mode: "full"` does both and lists, without applying, whatever needs a person.
An audit with few clusters costs little; the fix and verify stages use many agents, so start with an audit and a small `max_clusters`.

## What it costs, and how to run the fix without paying for the audit twice

The allowance of the plan is the real limit (the first attempt at this feature, many agents in parallel, used a whole 5-hour allowance in minutes). Every agent starts by loading the project rules, so one agent
costs about a hundred thousand tokens before it does anything. Measured once, on the Shriram November pair: an audit with ONE cluster analysed (three agents: Intake, Audit, one Analyse) took about a minute
and about 5-7 % of a Pro 5-hour window, the main session included. A fix adds one agent per rule, Docs, four Verify agents and at most two repair rounds. Check the allowance first (`get_usage`).

**Fix after an audit for free:** launch the fix with `resumeFromRunId` = the audit run's id and the SAME args except `mode` and `decisions` (the same `max_clusters`, `effort` and `skip_clusters` too): Intake, Audit and Analyse
are replayed from the run's cache - no agent runs again (tested: three cached agents, no tokens, a fraction of a second) - and only Fix, Docs and Verify cost anything. It works in the same session only.

## The files

| File | What it is |
|---|---|
| `profiles/<insurer>.json` | what the flow needs to know about one insurer: how its script is run (taken from the regression cases), the inputs by name, the dates, where the logic lives, how a row is traced to its grid row, the tests and documents to keep true, the historical pair it can rehearse on. Written by `make_profiles.py` from the repository plus `profile_facts.py`; checked by `profile_schema.py` |
| `review_lib.py`, `review_tool.py` | the deterministic steps: `intake`, `rebuild`, `same`, `diff`, `after`, `lint-code`, `lint-docs`; `diff --insurer` also searches the recorded decisions (`label_terms`, `decision_hits`) |
| `code_lint.py` | on the lines a change ADDS: no grid read by address or fixed position, no month in a rule |
| `make_flows.py` | writes `.claude/workflows/<insurer>-review.js`, thin wrappers around `insurer-review-engine.js` |
| `engine_harness.js` | runs the engine with FAKE agents (`node engine_harness.js <engine.js> <scenario.json>`): the stages, the guards, the repair rounds and what each agent is told are tested without a model |

Tests: `tests/insurer_review_tests.py` (quick suite: the deterministic core, the profiles, the flows, the recorded-decision search and the engine's control flow through the harness) and
`tests/insurer_review_dry_runs.py` (slow: every insurer's real pair, the diff against the converters' own comparison).

## Changing the engine or a flow

A session loads the saved workflows once: an edit of a file in `.claude/workflows` is NOT seen by `Workflow({name: "<insurer>-review"})` until a new session (found when the second real run still used the old
prompts - checked in the agents' own transcripts). To try a changed engine at once, run it by path: `Workflow({scriptPath: ".claude/workflows/insurer-review-engine.js", args: {insurer: "<x>", ...}})` (the
per-insurer flow only adds `insurer`). After any change run `tests/insurer_review_tests.py` (the harness) and `make_flows.py --check`; edit `make_flows.py`, never a generated flow.

## What has been verified, and what has not

- Verified without a model: the diff counts equal the converters' own comparison on all nine insurers' real pairs; a rebuild through a profile reproduces a regression output byte for byte; the engine's
  decisions (what is asked of you, what stops a fix, how many repair rounds, which prompt each agent gets) in the harness, each guard with a put-back check.
- Verified with real agents once: the audit stages (Intake, Audit, Analyse) on the Shriram November pair. That run found two defects of the flow, both fixed since: the analyst put to the user a question
  that a decision of theirs from 4 Nov already answered (now: the recorded-decision search, a rule in every prompt and a guard in the engine), and the audit agent re-worded labels (now: told to copy verbatim,
  and the report is quoted from the tool's own `summary.txt`).
- NOT verified: the Fix, Docs and Verify stages have never run with a real model on a real correction. Run the first real fix on a small, supervised discrepancy.

## Rules the flows keep

- Your verified CSV is the target, but a rate that is in no cell or note of the grid is never invented: where your file contradicts the document the document wins, the difference is listed and you are asked once.
- No cell address, row number, column letter, fixed index or month in code or documents. Places are found by labels and by a rule that finds them.
- Nothing is written under `output\`, nothing is pushed, no baseline is blessed by a flow.
- A check that was already red before the change (for example the two Go Digit cases whose baselines hold the 11 Nov state) is not blamed on the change: bytes are compared with the committed script.
- A new rule is proved on data it did not come from: the old and the new converter on the most recent EARLIER answer key, with the cards gained and lost and each loss explained, before it is reported.
- A verified export can judge a reading only where it differs from the do-nothing output on the disputed rows; where it is equal, you say what is right.
