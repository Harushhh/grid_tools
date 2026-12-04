# tools\feedback: the testing team's feedback loop (Stage 1)

Their corrected upload against ours, every change checked against the raw grid, **your** decision on each group of changes, and only what you approve is kept. No model, no network, nothing written under `output\`.

## 1. Review

```powershell
.venv\Scripts\python.exe tools\edge_cases\capture.py --script shriram_broker_grid_to_config.py --out-dir reviews\feedback\2026-12_capture -- --grid "<grid>.xlsx" --from-date 01/12/2026 --to-date 31/12/2026 --no-prompt
```

```powershell
.venv\Scripts\python.exe tools\feedback\loop.py review --corrected "<testers>.csv" --generated "<ours>.csv" --grid "<grid>.xlsx" --capture reviews\feedback\2026-12_capture --out reviews\feedback\2026-12_shriram
```

`--capture` (the first command) traces each of our rows to the grid row it came from; it works for the converters that keep that row (both Shriram ones and Go Digit) and only for the same upload. Without it the grid is searched by each row's labels, and such evidence never takes a side.

## 2. Decide

Open `corrections.xlsx`, sheet **Corrections**: one row per group of changes.

| grid check | meaning |
|---|---|
| breaks a rule | e.g. NCB on an STP row, a payout that is not payin - 7, a make name the master lacks |
| likely a tester slip | the grid row says what their change drops, or writes our value and not theirs |
| check | the grid does not settle it (both values written, a removed card, evidence found only by labels) |
| valid name, their choice | a name that exists; the grid cannot say which group you want |
| supported | the grid row writes what they changed to |
| not from the grid | a portal field, or a payout that follows its payin |

"earlier decision?" shows where a related decision is already written, so you are not asked twice. In **DECISION** choose `approve`, `slip` or `later`; a change that breaks a rule can be approved only with your note.

## 3. Apply

```powershell
.venv\Scripts\python.exe tools\feedback\loop.py apply --review reviews\feedback\2026-12_shriram\corrections.xlsx --dry-run
```

Without `--dry-run` it keeps, under `tools\feedback\store\`:

| Kept in | For | Holds |
|---|---|---|
| `rules\<insurer>.json` | one rename of a name or text in a group | applied to a later upload by `replay`; never a rate, never a range |
| `memory\corrections.jsonl` | every `approve` and `slip` | the change, its grid evidence and your note: local examples for the resolver |
| `cases\<insurer>\` | every `approve` | the corrected cards, a regression test |

Anything that is not a plain rename (a rate, an age or cc range, an added or removed card) waits as a test until a converter rule is built, with its row differences shown to you first. A rate is never stored as a rule: rates only come from the grid.

## 4. Replay and verify

```powershell
.venv\Scripts\python.exe tools\feedback\loop.py replay --insurer shriram --upload "<new upload>.csv" --out "<new file>.csv"
```

```powershell
.venv\Scripts\python.exe tools\feedback\loop.py verify --run
```

`replay` writes a new file (never over an existing one). `verify` fails when a rename rule no longer gives the approved cards; with `--run` it rebuilds each waiting case's grid (the way the capture recorded, else the review profile's tested way; the exported masters in `master\`) and says whether the converter now gives the tester's cards. It never touches `regression\cases.json` or a baseline.

Tests: `tests\feedback_tests.py`.
