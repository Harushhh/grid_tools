# The monthly run and the approval queue

`run_month.py` takes one insurer's grid to a checked upload. `tools\approval\` is the queue where every decision it needs is made by a person (Phase 4 of `PLAN_90_AUTOMATION.md`).

## One month

```powershell
.venv\Scripts\python run_month.py shriram "BROKER GRID.xlsx" --script shriram_broker --from-date 01/12/2026 --to-date 31/12/2026
```

1. **Preflight.** `local_only_check.py` and the input files can stop the run. The layout check (`grid_doctor.py check`) and, with `--previous <last month's grid>`, the month-over-month report are information.
2. **Conversion.** The converter runs in service mode with every rule already approved (the registry and the web app's memory) and this month's own choices. Its questions go to a file, never to the keyboard.
3. **Items.** Wordings that differ only in their numbers are one item; a missing group name is one item for all its rows. The local triage adds a proposal to each (`--use-llm` also starts the local model `qwen3-4b-2507`). A proposal is shown, never applied.
4. **Pause.** While something waits for you the run stops with exit 3. Decide in the web app, then finish:

```powershell
npm start --prefix webapp
```

```powershell
.venv\Scripts\python run_month.py shriram --script shriram_broker --resume
```

The queue is at `http://localhost:3000/#/queue`. `--resume` reruns the converter and checks that nothing but your choices changed the draft (another row count that no answer explains, or a change in a column no choice touches, stops it). It then replays the converter's regression cases and writes `final\` in the run folder: the upload, the review workbook, `audit.json` and `audit.md`.

- `--final` finishes with decisions still open; their rows stay flagged.
- `output\` is written only with `--publish`, and never over an existing file.
- Options of the converter itself go after `--`.
- A password is never accepted on the command line: set `GRID_PASSWORD` for the command, or type it when asked.

| Exit | Meaning |
|---|---|
| 0 | final files written (with `--ingest-qa`: nothing waits) |
| 1 | wrong command |
| 2 | stopped: preflight, the converter or a check |
| 3 | waiting for your decisions |
| 4 | final files written, but a regression case differs from its blessed baseline |

## The four choices

| Choice | What it writes | Lasts |
|---|---|---|
| Approve as permanent rule | the registry, approved by the user | every later run |
| Keep flagged | the registry: "keep flagged", or a testers' slip | every later run |
| This month only | `overrides.json` of the run | this run |
| Escalate to code | a ruling in the registry and a line in the run's `escalations.md` | until the converter changes |

Not every item takes every choice, and a button that is off says why: a converter's question must be answered, and a rate the testers changed can only be rejected or escalated, because rates come from the grid. Every choice is logged in the run's `decisions.jsonl` and can be undone from the page.

Only `decide.py` writes the registry. `run_month.py` has no option that approves anything, and nothing a model wrote is applied.

## The testing team's corrections

```powershell
.venv\Scripts\python run_month.py shriram --script shriram_broker --ingest-qa "corrected upload.csv"
```

The corrected CSV is compared with the run's upload by `tools\feedback\loop.py review`, which checks each change against the raw grid. A `corrections.xlsx` of a review already made can be given instead. The groups of changes join the same queue. Neither the registry nor the testers' store changes until you decide. A text or name rename you approve is applied to the final upload of later runs; a rate change can never become a rule.

## Past rulings and search (suggestions only)

- Each pending cluster shows up to three similar past rulings from the registry, and the page has a search box over every rule and standing note: **Hybrid**, **Word only** or **Meaning only**. On the command line: `.venv\Scripts\python tools\approval\search_rules.py "the text"`.
- Nothing searched is applied. The converters, `grid_core` and `decide.py` do not import the search, and a run silences or answers by the same folded wording as before.
- A suggestion whose numbers, `%`, comparisons, negations or scope words differ from the cluster says **DIFFERS** and quotes both sides.
- Word search is BM-25. Meaning search needs a small local embedding model, pinned in `tools\wording_proposer\runtime.lock.json` with `"role": "embedding"` and run by llama.cpp on 127.0.0.1. None is installed, so Hybrid and Meaning only answer by words and say so. `GRID_EMBED_MODEL=off` switches meaning search off.
- **The converters' own match ignores every number and sign** outside RTO codes and lists, so a rule for `<10 age` also silences `>10 age`. A card warns before such a rule is made, and a run warns when it silenced a note whose condition differs from its rule.

## Where things live

A run is `runs\<yyyy-mm>\<script>\` (git-ignored), or `--run-dir`: `run.json`, `attempt-<n>\`, `items.json`, `overrides.json`, `decisions.jsonl`, `proposals.jsonl`, `qa\`, `final\`.

The queue holds the standing reasons no person has reviewed, the items of the newest run of each converter, and the testers' changes of every run. Settled and decided items are hidden until you ask for them.

A rule the web app switched off or deleted after it was imported into the registry is not applied. If the web app's database holds none of the imported rules (a new or another database), the registry's copy is used and the run says so.

| Module | Job |
|---|---|
| `config.py` | the stores' paths and the list of converters |
| `runstore.py` | the files of a run folder |
| `items.py` | what waits for a decision |
| `ledger.py` | what has already been decided (reads only) |
| `decide.py` | the person's choices (the only writer) |
| `board.py` | the queue as the page shows it |
| `api.py` | the web app's door: one JSON request in, one answer out |
| `masters.py` | the master group names, read by the converters' own code |
| `search_rules.py` | the search from the command line |
| `..\..\registry\search.py` | past rulings and the search (reads only; reaches no network) |
| `..\wording_proposer\embedder.py` | the local embedding model it is given, when one is installed |

## Tests and dry runs

`tests\run_month_tests.py` and `tests\search_tests.py` (in the quick suite), and `webapp\test\batch_approval.test.js`. For a dry run in a disposable copy set `GRID_RUNS_DIR`, `GRID_REGISTRY_FILE`, `GRID_FEEDBACK_STORE` and `GRID_WEB_DB` to places inside it.

## Not built

- An approved month does not become a regression case by itself. `check_regressions.py --bless` stays a separate step, only on your yes.
- The web app starts no monthly run: it only decides.
