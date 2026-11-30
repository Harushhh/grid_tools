# tools\edge_cases: capture and sort the flagged notes

Stage 0 of the AI edge-case plan (`reviews\AI_RESOLVER_PROPOSAL_20261130.md`). No model, no converter changed, nothing written under `output\`.

## 1. Capture one run

```powershell
.venv\Scripts\python.exe tools\edge_cases\capture.py --case shriram_nov26 --out-dir "$env:TEMP\edge\shriram_nov26"
```

`--case` takes a case of `regression\cases.json` (its converter, options and answers). For any other run: `--script <converter>.py --out-dir <folder> -- <the converter's own options, without --out>`; answers go in as `--answers`, one each.

The converter runs twice, plain and wrapped, and the two uploads must be byte-identical or the tool stops. Results in the folder:

| File | What it holds |
|---|---|
| `upload.csv`, `plain\upload.csv` | the two uploads |
| `cases.jsonl` | one line per flagged note: the note and its full text before shortening, where the converter flagged it and the grid labels it held there, the upload rows it marks, what they are about, and the grid rows they came from |
| `records.json` | everything the hooks saw |

The hooks watch `ManualReview.flag`, the note shortener and, in converters that keep the grid row on each upload row (the Shriram ones), the de-duplication step. A recording problem is reported and never touches the upload. Grid rows are written only when the upload matches the traced frame row by row.

## 2. Sort the notes

```powershell
.venv\Scripts\python.exe tools\edge_cases\triage.py --cases "$env:TEMP\edge\shriram_nov26" --out reviews\edge_cases\triage.xlsx
```

or straight from upload files with `--upload <csv>` (repeat; `insurer:<csv>` when the name does not say). Each note gets its blocker (`blockers.json`), your earlier answers (web app memory, read only, and the decisions in `blockers.json`), whether it is re-opened for the resolver, and the next action. A note no rule sorts is listed as "Not sorted yet": add a rule to `blockers.json`, never guess.

Tests: `tests\edge_cases_tests.py`.
