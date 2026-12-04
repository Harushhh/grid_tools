# tools\preflight: checks before converting and before uploading

All four read files and change none. Rules: `docs\master-playbook.md`.

## Month-over-month diff (before converting)

```powershell
.venv\Scripts\python.exe tools\preflight\mom_diff.py "<last month grid>.xlsx" "<this month grid>.xlsx" --report reviews\diff.xlsx
```

Sheets, headings, row labels, notes (new, edited, removed; a change of dates alone is listed last), make / model conditions and RTO cluster mappings, all by labels. Hidden sheets, rows and columns are ignored and counted. Excel only; in `.xlsb` files the hidden state cannot be seen; PDF circulars are not read yet.

## Upload check (before uploading)

```powershell
.venv\Scripts\python.exe tools\preflight\preflight_check.py "<upload>.csv" --report reviews\check.xlsx
```

Exit code 2 on a hard finding: wrong columns, a range whose min is not below its max, a make group not verbatim in `master\make_model_master.xlsx` (or blank, or the new-mapping warning), a negative rate. Warnings (not blocking yet): combined values, rate-column routing (an IRDA row on OD 15, or 15 less an explicit grid note listed in `irda_modifiers.json`, is allowed), payout not payin - 7, overlapping or gapped age bands, STP rows without `NA`, dates, repeated cards. A stale master export shows as missing names: export a fresh one.

## Local-only check

```powershell
.venv\Scripts\python.exe tools\preflight\local_only_check.py
```

Exit code 2 when the web app's advisor or auto-apply points at a hosted service, or runtime code holds a hosted-model address or library. Keys are never printed. A change to `webapp\.env` applies after a restart of the app.

## Standing notes with numbers

```powershell
.venv\Scripts\python.exe tools\preflight\standing_notes.py
```

A converter's standing (no action) note that holds a number needs a reason: its `STANDING_WHY` entry or one in `standing_reviewed.json`. `tests\preflight_tests.py` fails on a new one. `--record-new` lists new ones as "not yet reviewed": read each note against the grid and the person's corrections before writing its reason.

Tests: `tests\preflight_tests.py`.
