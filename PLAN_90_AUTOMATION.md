# Plan: from about 65% to 90%+ automation (branch `automation-90-v1`)

Written 5 Dec 2026, before any work started; the status line of each phase is kept true as it is built. **Phases 0 and 1 are executed first. Work then stops for the user's GO before Phase 2.** *Checkpoint of 5 Dec 2026 passed: the user approved Phases 0 and 1, answered the four questions of section 10, and gave the GO for Phase 2 on the three pilot converters first (section 6); the other eight wait for a second GO.* *The pilot passed its own checkpoint the same day; the user approved it with six decisions (section 11, "Decisions at the pilot checkpoint"), the pilot was committed (`cca30fa`, not pushed) and `grid_core/` was rolled out to the other eight converters. Phase 2 was built and verified on all eleven (section 11, "Result of the rollout"), and on 6 Dec 2026 the user approved committing it: the rollout is commit `1e49c9c` (47 tracked files, staged by explicit path, not pushed). Phase 3 was built on the same branch in a fresh session and verified in disposable copies (section 7, "Result of Phase 3"); on 7 Dec 2026 the user approved committing it (not pushed), and Phase 4 is left to a fresh session.*

## 0. What this is, and the pilot

Monthly edge cases stop being Python edits and become **approved data**: one registry that every converter can read, a **local** model that proposes entries for flags nobody has seen, and **one place** where the person approves them in a batch. Nothing the model writes ever reaches an upload or a permanent rule without the person's approval.

**Pilot:** Go Digit (`godigit_agency_to_config.py`), ICICI Lombard (`icici_grid_to_config.py`), Shriram General (`shriram_broker_grid_to_config.py`, `shriram_2w_to_config.py`). The other six insurers (Liberty, Magma, Royal Sundaram with its two scripts, United India, SBI, IndusInd) follow only after the pilot passes the gate in section 9.

## 1. Guardrails and how each one is enforced

| Guardrail | Mechanism | Check |
|---|---|---|
| Branch safety | all work on `automation-90-v1`, branched from `main` (88f204b); `main` is never edited | `git branch --show-current` prints `automation-90-v1`; `git diff main --stat` lists only files named in this plan |
| Output safety | audits, migration dry runs, logs and the test copy live in `.tmp_automation90\` (git-ignored); `output\` is never a target | a manifest of `output\` (name, size, last write) taken before and after each phase is equal: `.tmp_automation90\logs\output_manifest_<when>.txt` |
| Token hygiene | converters are read with `smart_outline`, `smart_unfold` or a targeted `Grep` and a line range, never from top to bottom | review of the commands used |
| Security, local only | the hosted advisor and auto-apply stay off (`ADVISOR=0`); the model is the local `qwen3-4b-2507`; no commission data goes to an external API | `tools\preflight\local_only_check.py` exits 0; `cellref_lint.py` is clean on every new file, code and JSON included |
| Human in the loop | model output goes to `proposals\` only; `registry\rules_registry.json` accepts an entry only when `approved.by` is `user` or `repo`; no proposal is ever written into an upload | `Registry.validate()` (Phase 1), `tests\registry_tests.py` |
| No silent regressions | before and after: `tests\run_tests.py`, `check_regressions.py`, `npm test --prefix webapp` (with `PYTHON` set to the venv interpreter in a copy). Five results are red before this job, from three causes (section 4); by the user's decision of 5 Dec 2026 they are neither fixed nor blessed, so "no regression" means the output equals the baseline run line for line **and every file a converter writes is byte-identical** | logs in `.tmp_automation90\logs\`; the 11 converters are untouched in Phases 0 and 1: `git diff main --stat -- "*_to_config.py"` is empty |

The project's own rules stay in force: a rate is never invented (and a registry entry cannot hold one: `validate()` refuses rate keys), rates only come from the grid, names come from `master\`, no cell address, column range or row number in any `.md` or JSON file, `--bless` only after the user confirms.

## 2. How "automation" is measured (proposed; the user confirms)

- **Decision point** of a run = a distinct flag cluster (a flagged note with its numbers folded the way the converters fold them) + a name the master lacks + a question the converter asks.
- **Auto-resolved** = a decision point already answered by an approved entry (the registry, or the web app memory it came from), so nobody is asked.
- **Automation rate** = auto-resolved / decision points of the month. Row view beside it: the share of upload rows with no `Manual Review Required` in `remarks`.
- **Target:** 90%+ of the decision points auto-resolved on a month whose wordings the pilot has seen, and every new one reaching the person as one batch, never as a chat question.
- **Accepted by the user on 5 Dec 2026:** the core metric is `decision points auto-resolved / total decision points`, with two refinements.
- **Settled `B*` notes are not unresolved flags.** A decision point whose decision an approved entry has already settled, but whose note stays on the row only because the upload has no field for it (Bucket B "decision only", written `B*`), counts as auto-resolved and is marked `settled` in the flag-cluster export (`grid_core\flags.py`, Phase 2). The Phase 4 approval page lists unresolved flags only, so nobody re-reads a settled `B*` note. The row view still counts those rows (the note is on the row), and it is reported beside the rate, never mixed into it.
- **Secondary north-star: Python edits required per insurer per month.** The number of commits in a calendar month that touch that insurer's converter files (`git log --since --until -- <files>`), plus uncommitted edits at the time of the run, written next to the automation rate in the monthly report. Target: **0 for wording and alias drift** (everything the registry can express); only a genuinely new grid structure may need an edit. A data rule changes `registry\rules_registry.json`, which is not in git, so it never counts as an edit.

Phase 0 measures what is still open at the start for the pilot, with these definitions: how many decision points a month's flags hold, how many an earlier answer already covers, and which bucket would settle the rest. A decision point a converter already answers silently from an earlier decision (a resolved note, a name mapping) leaves no flag, so the starting automation rate itself cannot be read from flagged notes; question 4 in section 10 asks for the figure the person means by 65%.

## 3. Working conventions (all phases)

- Python: `.venv\Scripts\python.exe` (3.14, pandas 3.x). Standard library only for new code.
- Scratch: `.tmp_automation90\legacy` (snapshot of the web app memory), `logs`, `audit`, `migration`, `sandbox`.
- **Test suites run in a disposable copy, never in the working folder** (observation 19 of the task log: `tests\run_tests.py` deletes files in `tests\`, some suites have written the person's uploads, and a rule in a document binds no other session; where the files are binds all of them). Create or refresh the copy:

```powershell
$src = 'D:\harsh\grid_tools'; $dst = "$src\.tmp_automation90\sandbox"
robocopy $src $dst /MIR /NFL /NDL /NJH /NJS /NP /XJ `
  /XD "$src\.git" "$src\.venv" "$src\output" "$src\.tmp_automation90" "$src\backups" "$src\regression\out" "$src\webapp\data" "$src\tools\wording_proposer\models" "$src\tools\wording_proposer\runtime" "__pycache__" `
  /XF *.pyc .env .env.*
```

  (exit code below 8 is success; the copy holds no secret, no database and no model file). Run every suite from inside the copy with the real interpreter, `D:\harsh\grid_tools\.venv\Scripts\python.exe`.
- Environment of any converter run made for this work: `GRID_MASTER_SOURCE=excel` and `GRID_LEARNED_READINGS=off`, as `check_regressions.py` sets them, so no run reads the portal API or a learned-readings file.
- Every phase ends with the same four lines in its log: the branch, the `output\` manifest comparison, `check_regressions.py` result, `tests\run_tests.py` result.

## 4. Phase 0: baseline and blocker audit

**Status: executed 5 Dec 2026 (results in the checkpoint report).**

Files written (scratch only): `.tmp_automation90\logs\baseline_*.txt`, `.tmp_automation90\audit\capture\<case>\`, `.tmp_automation90\audit\triage.xlsx`, `.tmp_automation90\audit\pareto.md` and `pareto.json`, `.tmp_automation90\audit\pareto.py` (the throwaway aggregator; Phase 2 turns it into `grid_core\flags.py` with tests).

Steps and commands (from `.tmp_automation90\sandbox`):

```powershell
$py = 'D:\harsh\grid_tools\.venv\Scripts\python.exe'
& $py tests\run_tests.py                       # the behaviour suites (no --all: the environment suites are the ones that have written uploads)
& $py check_regressions.py                     # known-good grids, byte-identical; outputs go to regression\out inside the copy
npm test --prefix webapp                       # the web app suites (temp folders, ephemeral ports)
& $py tools\edge_cases\capture.py --case godigit_nov26 --out-dir D:\harsh\grid_tools\.tmp_automation90\audit\capture\godigit_nov26
& $py tools\edge_cases\triage.py --cases <capture folder> [--cases ...] --out D:\harsh\grid_tools\.tmp_automation90\audit\triage.xlsx
```

Pilot cases audited (the regression cases of the three pilot insurers): `godigit_oct26`, `godigit_nov26`, `icici_cv_oct26`, `icici_pc_tw_nov26`, `icici_cv_nov26`, `shriram_sep26`, `shriram_sep26_addendum`, `shriram_oct26`, `shriram_nov26`, `shriram_2w_sep26`, `shriram_2w_oct26`.

**The Pareto.** Two levels, both deterministic, so a rerun gives the same table. A *cluster* is one decision point: insurer + the note with its numbers folded (digits become `#`, lower case, spaces collapsed). A *pattern* folds clusters further, and only for what changes between places and months, never for what the note says: a parenthesised list becomes `(...)`, a quoted wording becomes `'...'`, an id made of folded numbers and underscores becomes `<id>`, and the negative RTO list note's place and segments become `<place>` and `<segments>`. The ranking is at pattern level; "recurring" means the pattern appears in two or more grids. Columns: rows carrying it (summed over the audited cases and for the latest month), the cases it appears in, how many clusters and raw wordings were folded into it (so a pattern that merges unlike notes is visible), the triage blocker (`tools\edge_cases\blockers.json`) and the bucket. Rows per pattern are the union of the upload rows carrying it in a case, summed over cases; a row that carries two notes counts once in each pattern and once in the distinct total, which the report prints next to the sum.

- **Bucket B (Data Rule):** settled by an approved data entry and no converter change: a name mapping or a name to keep (`aliases`), a decision on a note (`standing_notes`), a reading an existing reader already supports (`wording_rules`), an answer to a question (`qa_overrides`). Some flags stay on the row after the decision (a note no upload column can express); they are still Bucket B, marked "decision only".
- **Bucket C (Code Fix):** needs a converter change (a reader for a new wording or layout, a new column mapping), or nothing in the registry could express it.
- Mapping from triage blockers: `missing_group`, `no_column`, `not_in_document`, `confirm`, `needs_rule` are Bucket B (the entry is data once the person, the portal or the insurer has answered); `code_fix` is Bucket C; `unsorted` is judged one by one from its wording, in an explicit judgement table of the audit script with the reason next to each entry (the script stops when an unsorted pattern has no entry, so none is sorted by default). Those judgements are the agent's reading of the wording; the person may overrule any of them, and the table says which patterns it concerns.

**Checks on the Pareto itself** (observation 20 of the task log: a new check is its own first suspect): per case, the flagged rows summed over clusters reconcile with the converter's own "MANUAL REVIEW - N rows" line; each top cluster is re-counted with the numbers left unfolded and the difference is shown; the number of raw wordings folded into a cluster, and of clusters folded into a pattern, is printed, so a line that merges unlike notes is visible; the triage tool's own sorting is run over the same captured cases and its note count is compared with the audit's.

**Exit criteria:** the three baseline commands recorded with pass / fail counts (failures that exist before any change are listed as they are, with their cause, and are never "fixed" in this phase); the Pareto table; `output\` manifest equal before and after.

**Results (5 Dec 2026).**

- *Pareto:* 231 flagged notes over the 11 cases fold into 137 clusters (decision points) and 41 patterns (28 recur in two or more grids, 13 appear in one grid). Per case, the clusters' union of rows equals the converter's own flagged count and an independent count of the upload (all 11 reconcile). **Bucket B settles 122 of the 137 decision points (89.1%)**, in 26 patterns; **Bucket C holds 15 clusters** in 15 patterns. In rows (summed over the audited cases): B 32,336, of which 16,314 are "decision only"; C 1,379. The pattern-rows add up to 33,715 against 23,759 distinct flagged rows, because a row can carry several notes.
- *Triage input:* the triage tool left 69 of the 137 clusters (90 of the 231 notes) `unsorted`; they were judged one by one in the audit script's table (the agent's reading of each wording; the person may overrule any of them).
- *Already decided today:* of the 231 flagged notes, 25 carry an earlier ruling (web app answers and `blockers.json` decisions; 13 of the 137 clusters). 18 of them are "keep flagged" answers of 28 Nov that the person reopened for the resolver on 30 Nov, and 7 notes (3 clusters) are skipped because the person answered them in the web app. Decisions a converter applies silently leave no flag, so they are not in these numbers (see section 2).
- *The latest month of every pilot converter is all data rule:* Go Digit November (828 flagged rows), ICICI CV November (8,821), Shriram November (15) and Shriram 2W October (229) carry no Bucket C note. Code-fix notes sit in older Shriram months (September 65.7% data-rule-only, October 72.0%, the September addendum 72.0%) and in one ICICI October note ("No PO on MISD Others...", 1,035 rows; that grid is 91.7% data-rule-only).
- *Reading the 90%:* "settled by a data rule" is a statement about decision points. About half of the Bucket B rows keep their flag after the decision, because no upload column can express the note, so the share of rows without `Manual Review Required` will rise much less than the share of decision points. That is why section 2 proposes decision points as the measure.
- *Baseline, before any change* (run in a refreshed copy of the repository under `.tmp_automation90\sandbox`, with the venv interpreter; the real tree, `output\` and the live database were not used by the runs). `tests\run_tests.py`: 39 suites, 37 ok, 2 FAIL: `rsa_tests_notes.py` (1 check: the effective-date wording "valid till" is read, nothing asked or flagged) and `insurer_review_tests.py` (1 check: the Shriram profile under `tools\insurer_review\profiles` is stale). `check_regressions.py`: 42 structural checks ok and 24 of 26 cases identical to their baselines; 2 FAIL, both Go Digit: October (10 flagged rows recorded, 90 now, only the remarks column differs) and November (134,179 rows recorded, 134,310 now; 436 flagged recorded, 828 now; the file of 18 Nov that was never blessed). `npm test --prefix webapp`: 101 tests, 100 pass, 1 FAIL: the test that sends the password-protected Go Digit October workbook through the web app. It compares the download with the recorded October baseline hash; the web app's bytes equal the command-line run's bytes (same hash), and both differ from that stale baseline, so it is the same cause as the October regression case. (In a copy without `.venv` the same test stops earlier, because the bare `python` on the path lacks `msoffcrypto`; that is a property of the copy, which is why the runs of this job set `PYTHON` to the venv interpreter.) **Five results are red before this job, from three causes:** the RSA wording, the stale Shriram profile, and the unblessed Go Digit v3. None of them is touched by this job: nothing is fixed, nothing is blessed (`--bless` needs the person's yes).
- *Top 15 recurring patterns* (touch 19,318 of the 23,759 distinct flagged rows, 81.3%; 11 are Bucket B, 4 Bucket C; the full table with unfolded counts is in the scratch folder, `.tmp_automation90\audit\pareto_top15.md`):

| # | Insurer | Pattern | Rows, all grids | Rows, latest month | Triage blocker | Bucket |
|---:|---|---|---:|---:|---|---|
| 1 | ICICI | Garbage van under 3.5 Ton open pan India for Tata Ace and others (makes not in the master) | 5,690 | 2,840 | missing_group | B |
| 2 | ICICI | "Wherever it's mentioned Maruti in SCV, Maruti super carry only" (Ecco, Omni negative) | 5,690 | 2,840 | missing_group | B |
| 3 | ICICI | Cranes with SI above 1 Cr: PO applies wherever a PO% is mentioned | 4,300 | 2,130 | no_column | B, decision only |
| 4 | ICICI | Ola & Uber / tourist taxi / self-driven rental declined in PCV Taxi | 2,716 | 1,358 | no_column | B, decision only |
| 5 | ICICI | GCV 3W private carrier at N% commission | 2,376 | 1,188 | no_column | B, decision only |
| 6 | ICICI | "Written from the council call list: <entry> (...) - check the RTO group and the conditions" (41 clusters, 48 wordings) | 2,220 | 1,135 | confirm | B |
| 7 | Shriram | "a new mapping needs to be created": the RTO / make cell holds a plain-text warning (6 grids) | 1,222 | 244 | missing_group | B |
| 8 | ICICI | Council call: the grid cell says CC, the Council Call rows written for it are separate | 460 | 230 | confirm | B |
| 9 | Go Digit | Segment 'Tractor Electric and Low HP': the condition is not applied | 240 | 160 | no_column | B, decision only |
| 10 | Shriram | TP PO applicable after 3 yrs | 110 | 0 | unsorted, judged | C |
| 11 | Shriram | STP allowed for 9 to 25 years, except New Mahindra | 40 | 0 | unsorted, judged | C |
| 12 | Shriram | Without NCB cases and without CPA policy, except New Mahindra | 40 | 0 | unsorted, judged | C |
| 13 | Shriram | Fixed rupee payout written as a flat card (rates 0) | 28 | 14 | confirm | B |
| 14 | Shriram | Allowed for TATA MAGIC / MAHINDRA MAXXIMO / SUPRO / TOYOTA INNOVA and others | 24 | 0 | unsorted, judged | C |
| 15 | ICICI | new_vehicle_makes 'ICICI_CV_TATAACE' is not in the make / model master | 20 | 10 | missing_group | B |

  The biggest family outside the top 15 is one grid only: the ICICI October "Negative RTO list: N RTO(s) of <place> are still negative for <segments>" notes (6,586 rows, 50 clusters), judged Bucket B (one `ruling` entry per family settles the decision; the flag stays on the row).

## 5. Phase 1: the unified rule registry

**Status: executed 5 Dec 2026 (results in the checkpoint report).**

### Files

| Path | Status |
|---|---|
| `registry\__init__.py` | new: re-exports the public names |
| `registry\registry.py` | new: schema constants, key functions, `Registry` (load, validate, add, find, save), canonical writer |
| `registry\migrate_legacy.py` | new: the one-way import of the five legacy stores, with a report |
| `registry\rules_registry.json` | new, **local only and git-ignored** (the person's rulings and note texts; user decision of 5 Dec 2026): the canonical data, written by the migration |
| `registry\rules_registry.example.json` | new, committed: the template, one placeholder entry of every kind and status, nothing real |
| `registry\make_example.py` | new: writes the template from the loader's own `add()`; `--check` fails when the committed file is stale |
| `registry\README.md` | new: how to read and extend it |
| `tests\registry_tests.py` | new: the suite (the template, the `.gitignore` lines and "nothing of the real file in the template" included) |
| `tests\run_tests.py` | one name added to `QUICK` |
| `docs\tools.md` | one bullet for the registry (the import and the template) |
| `.gitignore` | `.tmp_automation90/` and `registry/rules_registry.json` |

Not touched: the 11 converters; the five legacy stores (they are read, never written or deleted); `output\`; `webapp\data\` (the live database is read through a snapshot taken with the SQLite backup call on a read-only connection).

### Schema of `registry\rules_registry.json`

Canonical bytes: one entry per line, sorted by `id`, keys sorted, no timestamps made at migration time (the file is a pure function of the legacy stores, so a second run is byte-identical).

```jsonc
{
 "schema": "rules_registry.v1",
 "taxonomy": { "blocker_categories": { "<id>": { "label": "", "next": "", "resolver": "" } } },
 "insurers": {
  "*":        { "aliases": [], "wording_rules": [], "standing_notes": [], "qa_overrides": [] },
  "godigit":  { ... the same four lists ... },
  "icici": {}, "indusind": {}, "liberty": {}, "magma": {}, "rsa": {}, "sbi": {}, "shriram": {}, "united": {}
 }
}
```

`"*"` holds what applies to every insurer. The nine insurer names are the file names under `tools\insurer_review\profiles\` (a test keeps the two in step).

Every entry, in every list:

```jsonc
{
 "id": "<al|wr|sn|qa>-<12 hex>",      // hex = first 12 of sha-256 over section, insurer and key: stable when the payload is edited
 "key": "<canonical identity: see the key column of the table below>",
 "status": "approved | unreviewed | disabled",
 "scope": { "script": "<converter id from webapp/src/registry.js, or null for the whole insurer>" },
 "data": { },                         // section and kind specific, below
 "explanation": "",                   // the person's own words, when there are any
 "approved": { "by": "user | repo", "on": "YYYY-MM-DD or empty" },
 "created": "YYYY-MM-DD or empty",    // the date the legacy store gives, never the migration date
 "sources": [ { "store": "webapp_memory | wording_proposer | feedback | preflight | blockers", "ref": "<stable reference inside that store>", "legacy_kind": "" } ]
}
```

- `approved`: `user` = the person decided it (a card answered in the web app, a ruling in `blockers.json`); `repo` = committed in a repository JSON file that records no approver per entry. **Nothing else is accepted, so a model can never approve.**
- `status`: `approved` may be applied by a consumer; `unreviewed` is a placeholder the legacy store holds ("not yet reviewed"), never applied; `disabled` is a rule the person switched off.
- Usage counters of the web app (`uses`, `last_used_at`) are runtime statistics and are not imported.

`data` by section:

| Section | `data` | Identity key (what a lookup compares) |
|---|---|---|
| `aliases` | `action` `map` or `keep`; `name_kind` `rto`, `makes` or `text`; `from`; `to` (map only); `template` (optional, a month written as `{P}`); `column`, `products`, `sub_products` (optional, for a tester's rename) | `action`, `name_kind`, the name as the master compares names (capitals, stray `_` and spaces ignored), plus `column` and the products when present |
| `standing_notes` | `action` `ignore`, `explain`, `keep_flagged`, `standing_reason` or `ruling`; `text` (all but `ruling`); `pattern`, `ruling`, `resolver`, `date` (`ruling`); `reason` (`standing_reason`) | `ignore`: the note with numbers folded; `explain` and `standing_reason`: the note without spaces, punctuation and capitals; `keep_flagged`: the note with only capitals and spaces ignored (a changed number is another note); `ruling`: the pattern |
| `wording_rules` | `kind` `cd1_reading` (the whole `learned_readings.v1` rule, verbatim) or `blocker_pattern` (`pattern`, `category`, `order`) | `cd1_reading`: the rule's shape; `blocker_pattern`: the pattern (`order` keeps "first matching rule wins") |
| `qa_overrides` | `kind` `answer` (`question`, `fp`, `answer`), `failure_note` (`error`) or `qa_correction` (`decision`, `what`, `column`, `rows`, `grid_check`, `note`) | `answer`: the question's fingerprint, else its normalised text; `failure_note`: the normalised error; `qa_correction`: the review id |

The key functions are ports of the web app's (`foldName`, `noteKey`, `keepKey`, `foldNote`, `foldKey` in `webapp\src\memory.js`); `tests\registry_tests.py` runs the same strings through Node and Python and demands equal results.

### Where each legacy store goes

| Legacy store (read only) | Where its rules live | Becomes | Counted as |
|---|---|---|---|
| `webapp\src\memory.js` | table `rules` in `webapp\data\app.db` (snapshot) | `alias` becomes `aliases` `map`; `kept_name` becomes `aliases` `keep`; `standing_note` becomes `standing_notes` `ignore`; `note_explanation` becomes `explain`; `kept_note` becomes `keep_flagged`; `answer` and `failure_note` become `qa_overrides`; `enabled = 0` becomes status `disabled` | one per `rules` row |
| `tools\wording_proposer\rules_store.py` | `rules\learned_readings.json` (Go Digit) | `wording_rules` `cd1_reading` under `godigit` | one per rule |
| `tools\feedback\store.py` | `tools\feedback\store\rules\<insurer>.json`, `memory\corrections.jsonl`, `cases\<insurer>\` | a rename rule becomes `aliases` `map` (with column and products); a correction becomes `qa_overrides` `qa_correction`; a case file is a regression fixture, listed in the report and not copied | one per rule or correction |
| `tools\preflight\standing_reviewed.json` | `notes`: converter, note, reason | `standing_notes` `standing_reason`; status `approved` when the reason is a real one, `unreviewed` when it says "not yet reviewed" | one per note |
| `tools\edge_cases\blockers.json` | `categories`, `rules`, `decisions` | `taxonomy.blocker_categories`; `wording_rules` `blocker_pattern`; `standing_notes` `ruling` | rules and decisions counted; categories counted apart |

Scope rule for the web app: `global` goes to `"*"`; `insurer:<name>` and `script:<id>` go to the insurer the converter list of `webapp\src\registry.js` names (the script id is kept in `scope.script`). A scope the list does not know is **rejected and reported**, never guessed.

### Behaviour

- `Registry.load(path)`, `.validate()` (a list of problems), `.add(insurer, section, data, ...)` returns `added` or `merged`, `.find(...)`, `.counts()`, `.save(path)` (validates first, writes a temporary file, then renames).
- Adding the same identity with the same data merges the `sources` lists (this is the deduplication); the same identity with different data raises `Conflict` and is reported, never silently replaced.
- `validate()` refuses: an unknown schema, insurer, section, status, kind or `approved.by`; a missing field; an `id` that does not match its key; two entries with one key; text longer than 5000 characters; any rate-like key in `data` (`payin`, `payout`, `rate`, `commission` and the like: rates only come from the grid); any cell address, column range or row number in any text (the `cellref_lint` rules, loaded by path).
- `migrate_legacy.py [--out FILE] [--dry-run] [--report FILE] [--snapshot-dir DIR] [--fresh]`: merges into the existing registry unless `--fresh`; opens no legacy file for writing; refuses an `--out` inside `output\`; exit 0 clean, exit 2 when anything was rejected, unmapped or in conflict (the report lists each).

### Verification (Phase 1)

```powershell
$py = '.venv\Scripts\python.exe'
& $py registry\migrate_legacy.py --dry-run --report .tmp_automation90\migration\dry_run.md --snapshot-dir .tmp_automation90\legacy
& $py registry\migrate_legacy.py --report .tmp_automation90\migration\report.md --snapshot-dir .tmp_automation90\legacy
& $py registry\migrate_legacy.py --report .tmp_automation90\migration\again.md --snapshot-dir .tmp_automation90\legacy   # must change nothing
& $py tests\registry_tests.py
& $py .claude\skills\grid-converter\scripts\cellref_lint.py registry\registry.py registry\migrate_legacy.py registry\rules_registry.json registry\README.md PLAN_90_AUTOMATION.md
& $py tools\preflight\local_only_check.py
```

then the three baseline commands again in a refreshed copy (section 3), with `registry_tests.py` now part of `tests\run_tests.py`, and an `output\` manifest comparison.

**Exit criteria:** every legacy rule is either in the registry or in the report with a reason; the counts per store are exact; the registry validates and is lint-clean; the suites match the Phase 0 baseline plus the new suite; legacy files are byte-identical to before.

**Results (5 Dec 2026).**

- *Registry:* `registry\rules_registry.json` holds 96 entries (77 approved, 19 `unreviewed`) and 7 blocker categories. Exact import per legacy store (each total re-counted independently with plain `json` and `sqlite3`, no registry code; a second and a third import changed nothing, byte for byte):

| Legacy store | Held | Imported | What it was | Rejected | Conflicts |
|---|---:|---:|---|---:|---:|
| Web app memory (table `rules`) | 54 | 54 | answer 5, failure_note 1, kept_name 3, kept_note 36, note_explanation 6, standing_note 3; all approved | 0 | 0 |
| Wording proposer (`rules\learned_readings.json`) | 0 | 0 | the file does not exist yet; the first approved reading creates it | 0 | 0 |
| Feedback loop (`tools\feedback\store`) | 0 | 0 | the folder does not exist yet; the first real `loop.py apply` creates it | 0 | 0 |
| Preflight (`standing_reviewed.json`) | 23 | 23 | 4 approved, 19 `unreviewed` ("not yet reviewed") | 0 | 0 |
| Blockers (`blockers.json`) | 19 | 19 | 16 rules and 3 decisions, all approved; plus 7 categories into the taxonomy | 0 | 0 |

- *The two empty stores:* the import and its tests were run against fixtures for them (a clean and a dirty set per store), so the first real approval or `loop.py apply` is read by code that has been exercised.
- *The new suite:* `tests\registry_tests.py`, 123 checks, 0 failed; it is in the quick tier of `tests\run_tests.py`. Mutation check in a disposable copy: 14 of 15 deliberate breakages are caught; the survivor removes one of two guards against `--out` inside `output\` and is an equivalent mutant, because the save guard behind it still refuses.
- *Lint and guardrails:* `cellref_lint.py` finds 0 cell references in the project-wide scan (37 files) and in the new files; `tools\preflight\local_only_check.py` exits 0; the 11 converters are byte-identical to `main`; the `output\` manifest is identical before and after (24 files); every legacy file that can be hashed is byte-identical before and after; the live database was read through a snapshot and none of its files carries a timestamp from this work.
- *After the change* (a second refreshed copy, `.tmp_automation90\sandbox_post`: every file this job added or edited is byte-identical to the real tree there, and the converters and `check_regressions.py` are byte-identical in the real tree and in both copies; `PYTHON` set to the venv interpreter for the web tests). `tests\run_tests.py`: 40 suites, 38 ok, 2 FAIL, the same two as in the baseline; the only difference from the baseline is the new `registry_tests.py` (123 passed, 0 failed). `check_regressions.py`: the output is identical to the baseline line for line (66 ok; the same two Go Digit cases fail with the same numbers). `npm test --prefix webapp`: 101 tests, 100 pass, 1 FAIL: the same password-protected workbook test, and its download has the same hash as before this job, so the web app's bytes did not move. In the real tree: `tests\registry_tests.py` 123 passed, 0 failed, and a dry run of the import adds nothing and leaves the registry file's hash unchanged. **Nothing that was green before is red now, and nothing that was red before has changed.**

## 6. Phase 2: `grid_core\` replaces the copied shared block

**Status: GO given 5 Dec 2026 for the three pilot converters first (`godigit_agency_to_config.py`, `icici_grid_to_config.py`, `shriram_broker_grid_to_config.py`); the pilot was verified, approved by the user and committed (`cca30fa`), and the other eight converters were migrated the same way. All eleven converters install `grid_core/` (the as-built design and the results of both steps are in section 11). The rollout is verified and committed as `1e49c9c` (6 Dec 2026, not pushed).**

Before this phase the question block, the table finder, the master loaders and `ManualReview` were copied into all 11 `*_to_config.py` files and kept equal by `sync_shared.py`, with `check_regressions.py` failing when they differed: every edit was an 11-file edit. Now there is one copy and `sync_shared.py` is a retired stub.

New files as first proposed: `grid_core\__init__.py`; `grid_core\tables.py` (`find_tables`, `pick_table`, `find_uw_header`, `sheet_by_columns`: tables found by what they say); `grid_core\masters.py` (the master workbook and portal-API loaders, the `GRID_MASTER_SOURCE` switch, name folding); `grid_core\review.py` (`ManualReview`, `notes_of`, `fold_note`); `grid_core\rules.py` (registry lookups: a resolved note, an alias, a kept name, answered by the registry and never asked again); `grid_core\flags.py` (the exporter of deduplicated flag clusters, the same shape the Pareto uses); `tests\grid_core_tests.py`. **As built for the pilot (section 11):** `__init__.py` (`install`), `engine.py` (the whole block, moved verbatim; the tables, masters and review parts stay inside it), `rules.py`, `flags.py` and `tests\grid_core_tests.py`. The topic modules (`tables`, `masters`, `review`) wait until all eleven converters are migrated.

Method as first proposed, one converter at a time, one helper at a time (the three pilot converters first, then, after a second GO, the other eight). **Superseded by section 11:** the block cannot be layered, so it moves at once and verbatim, and the proof is that the engine equals the block the other converters still carry, then `check_regressions.py` byte-identical for the migrated converter's cases.

Decisions the user takes at the GO (they change how the scripts ship; the GO of 5 Dec 2026 takes all four, and decision 1 was confirmed in words): (1) a converter becomes "a script plus the `grid_core\` folder" and no longer runs alone; (2) while some scripts still carry the block, `check_regressions.py` compares the block only among the scripts that carry it and demands that migrated scripts carry none (a change to a guard, so it needs approval); (3) `capture.py` keeps hooking `ManualReview` in each converter's own module (as built, nothing changed there: the engine runs in that namespace); (4) regression runs set `GRID_REGISTRY=off`, as they set `GRID_LEARNED_READINGS=off`, so approving an entry can never move a baseline.

Verification: `check_regressions.py` `ALL OK` (all 26 cases byte-identical); `tests\run_tests.py`; `SHIFT_QUICK=1` structure-shift suite; `tests\grid_core_tests.py`; `tools\preflight\local_only_check.py`; `cellref_lint.py` on `grid_core\`; `git diff main --stat` shows only the pilot scripts, `grid_core\`, the named guards and the tests.

## 7. Phase 3: local-model triage for any insurer

**Status: built 6-7 Dec 2026, verified in disposable copies and committed on the user's GO of 7 Dec 2026 (not pushed). The results and the points where the build differs from the text below are in "Result of Phase 3" at the end of this section.**

`tools\wording_proposer\` today proposes Go Digit CD1 readings only. It is split into a family-neutral core and one **family** per kind of proposal, each with its own deterministic verifier; the existing CD1 behaviour moves behind that interface unchanged (its tests stay as they are).

New and changed files: `tools\wording_proposer\core.py` (prompt builder, client of the local server, verifier protocol, proposal record); `tools\wording_proposer\families\cd1.py` (the current logic, moved); `...\families\note_decision.py` (ignore, explain or keep flagged, with a draft explanation; never a rate); `...\families\alias_candidate.py` (master candidates for a missing name; a name must exist in the master, checked by code, not by the model); `tools\wording_proposer\cluster_input.py` (reads `flag_clusters.jsonl` and the insurer's profile in `tools\insurer_review\profiles\<insurer>.json`); `tests\triage_llm_tests.py`. Proposals are written to `proposals\<insurer>\<yyyy-mm>.jsonl` (git-ignored) and nowhere else.

Gate for each family (the lesson of 25 Nov 2026, when no local model beat the rules): a frozen benchmark per family, **0 false accepts**, the rules stay the first reader and the model only sees clusters the rules and the registry could not settle. `runtime.lock.json` still pins the local runtime and model.

Verification: `& $py tools\wording_proposer\score_cd1.py` unchanged; the new benchmarks per family; `tests\triage_llm_tests.py`; `local_only_check.py`.

### Result of Phase 3 (6-7 Dec 2026)

Built: `core.py`, `guards.py`, `schema_ref.py`, `cluster_input.py`, `families\` (`note_decision.py`, `alias_candidate.py`, `cd1.py`, `guard.py`) and `triage.py` in `tools\wording_proposer\`, `approve.py proposals <file>`, `tests\triage_llm_tests.py` (in the quick suite). No converter, `grid_core\engine.py`, registry entry or master changed. How it works, and the figures below in full: `tools\wording_proposer\README.md`, "Phase 3".

Where the build differs from the text above:
- The input is the `flag_clusters.v1` export of `grid_core.flags`, or capture folders.
- The insurer profiles hold no column or value lists, so those come from `MASTER_SCHEMA.md`; a profile supplies the converter scripts, the person's own columns and how RTO names are written. The worked examples come from the approved registry entries.
- `families\cd1.py` reuses the reading checks of `approve.py` instead of moving them (the CD1 behaviour and its tests are unchanged); `families\guard.py` covers the categories the taxonomy says to skip.
- The command takes `--out`; `proposals\` is git-ignored. Naming `proposals\<insurer>\<yyyy-mm>.jsonl` is left to the orchestrator of Phase 4.
- **The gate above is not met: no frozen benchmark per family.** No real note reaches the model (every approved note carries a rate, limit, place or layout word, or is a CD1 text), so there is nothing real to freeze. It stays a condition of section 9.

Found while checking: the first name matcher ignored every mark, so it read `<7.5T` and `>7.5T` groups of the RTO master as one name. Fixed before anything was committed (comparison signs, `+`, `%` and a mark between two digits now tell names apart).

**The result to decide on:** all 116 pilot clusters escalate and the model is asked 0 times. With the locks of this phase the local model does not move the automation figure; the person's decisions (Phase 4) and the missing master groups do.

## 8. Phase 4: one monthly orchestrator and the approval loop

**Status: built 7 Dec 2026, verified in disposable copies and committed on the user's GO of 7 Dec 2026 (not pushed). The results and the points where the build differs from the text below are in "Result of Phase 4" at the end of this section.**

`run_month.py <insurer> <input_file>` chains, stopping and saying why at the first failed step: (1) preflight (`tools\preflight\mom_diff.py` against last month's grid, `grid_doctor.py check`, `local_only_check.py`); (2) the converter, the tested way from the insurer's profile; (3) registry lookup: every cluster already decided is applied or silenced; (4) local-model proposals for the clusters left; (5) the batch-approval page of the web app (`webapp\src\batch_approval.js`, one route and one page in `webapp\public\`, the same sign-in as the rest of the app, no call to a hosted service): the person approves, edits or rejects each proposal, one click per batch; (6) automatic rerun of the converter with the new entries; (7) the regression lock: the approved month becomes a case in `regression\cases.json` and a baseline, **only after the person confirms**; (8) the testers' `corrections.xlsx` through `tools\feedback\loop.py`, whose store becomes `qa_overrides` and `aliases` in the registry.

Drafts are written to `runs\<yyyy-mm>\<insurer>\` (git-ignored); a file reaches `output\` only on the person's confirmation, under the script's own naming, and never over an existing file. State of a run: `runs\<yyyy-mm>\<insurer>\run.json`.

Verification: `tests\run_month_tests.py` (a fixture month end to end, `output\` replaced by a temporary folder); `webapp\test\batch_approval.test.js`; the full set of section 3.

### Result of Phase 4 (7 Dec 2026)

Built: `run_month.py`; `tools\approval\` (the queue's items, status, choices and web door; its `README.md` says how it works); `webapp\src\batch_approval.js` and `webapp\public\queue.js` (the **Approvals** page) with small changes to the app's memory, server and shell; `--live-master` in the triage; `tests\run_month_tests.py` (in the quick suite) and `webapp\test\batch_approval.test.js`. No converter, no file of `grid_core\`, no registry entry, master or baseline changed.

Where the build differs from the text above (the user's Phase 4 direction of 7 Dec 2026):
- A run lives in `runs\<yyyy-mm>\<script>\` (two insurers have two converters each), and its proposals in that folder.
- The month-over-month report needs `--previous <last month's grid>`.
- Each cluster takes one of four choices; a proposal is shown beside it, never applied. Several at once only for the standing reasons.
- **The regression lock of step 7 is not built:** a run replays the converter's blessed cases, and `--bless` stays a separate step on the user's yes.
- Rules approved in the queue also apply to web app jobs, as read-only rules of its memory. On the day of the build no earlier registry entry changed what a web job does.

Found while building: an empty web app database read as "you deleted every imported rule", which would have brought their flags back. The registry's copy is now used when the database holds none of them, and the run says so.

Dry run (Shriram broker, the October 2026 regression grid, a disposable copy): 9 decisions on 303 flagged rows; one note approved on the Approvals page; 8 decisions on 283 flagged rows; the final upload written with the four Shriram regression cases ok.

Added the same day (the user's item 5, hybrid search, **suggest-only**): `registry\search.py` (BM-25 words, a local embedding model through llama.cpp when one is installed, reciprocal rank fusion, word-only fallback; the model's client is `tools\wording_proposer\embedder.py`, because the registry package reaches no network), up to three similar past rulings on each cluster, a search box on the Approvals page, a command line, and a DIFFERS mark where numbers, comparisons or scope words differ. No embedding model is installed: meaning search needs one small download, which the user decides at the checkpoint. Tried with a chat model as a stand-in embedder (`GRID_EMBED_MODEL`), the path works but did no better than words on six paraphrases, so only a real embedding model is worth installing. Tests: `tests\search_tests.py`.

Not exercised against the real portal: the live make / model branch (`--live-master` and the queue's name checks) was run against a stand-in on this computer, its fall-back to the exported workbook included.

**Found while building it:** the converters' match of a standing note ignores every number and sign outside RTO codes, so a rule for `<10 age` also silences `>10 age` (confirmed on the engine; four of the nine silencing rules carry such a condition, two of them for every insurer). Phase 4 only warns, on the card and in a run; changing the match is a change of the shared block and the user's decision.

Verification (7 Dec, a disposable copy of the finished tree, against a run of the commit before): `tests\run_tests.py` gives the same results suite by suite plus the two new suites (42 ok, the same 2 red; 3,569 to 3,722 checks); `check_regressions.py` prints exactly the same, the same 2 Go Digit cases red; web tests 103 of 104, the same one red; `local_only_check.py` clean; no new cell-reference finding. `output\` and the registry file are byte-identical to the start. `webapp\data` changed only through the user's own use of the app, which was running meanwhile.

## 9. Gate to roll out to the other six insurers

All of: pilot automation rate at or above target on the months audited; zero regression-baseline differences caused by this work; zero false accepts in every family benchmark; the person has run `run_month.py` on one real month for each pilot insurer and confirmed the upload. Then each remaining insurer needs its profile entry, its case in `regression\cases.json` and its skill and `.md` updated in the same job (project rule), one insurer at a time.

## 10. Decisions at the checkpoint (the user, 5 Dec 2026)

The four questions asked at the end of Phase 1, and the answers:

1. **The registry is not tracked in git.** `registry\rules_registry.json` is git-ignored; only `registry\rules_registry.example.json` (dummy values, written by `registry\make_example.py`) is committed.
2. **The 19 `unreviewed` standing reasons stay inert** as `unreviewed`. They are reviewed through the Phase 4 approval page, which makes them its first real test.
3. **The `grid_core\` dependency is accepted.** A converter always runs from inside the repository and never as a single standalone file (section 6, decision 1).
4. **The metric is accepted:** `decision points auto-resolved / total decision points` (section 2), with the settled-`B*` distinction and "Python edits required per insurer per month" as the secondary north-star.

Also decided: the three causes that are red before this job (the RSA "valid till" wording, the stale Shriram profile, the unblessed Go Digit file of 18 Nov) are **not fixed and not blessed yet**. The baseline stays unchanged, so every Phase 2 comparison is against the same baseline, line for line.

## 11. Phase 2 design, from the coupling scan (5 Dec 2026)

**Status:** design approved by the user on 5 Dec 2026 (engine file plus `install`, real modules `rules.py` and `flags.py`, `GRID_REGISTRY=off` as the escape hatch, neutral on an empty registry, the engine compiled under its real file path, no topic split before all eleven are migrated) and built for the three pilot converters; the results are in "Result of the pilot" at the end of this section. The scan scripts are kept in `.tmp_automation90/phase2_scan/` (git-ignored).

**What the read-only scan found (AST and symbol-table based, by names and rules, no cell references):**
1. The shared block (identical in all 11 converters, 139 top-level statements, 136 names) is five parts that call each other and share module state: the question service and the CSV writer use the run lists and the notes state, the notes code calls the run-list reset, the masters code uses the cluster-name state and `add_sheet`. The calls run in both directions, so it cannot be layered into topic modules without changing how the state is held.
2. Four block functions rebind module state with `global`: `reset_run_lists` (EXTRA_SHEETS, LAST_NOTES, RUN_WARNINGS, _RESOLVED), `ManualReview` (LAST_NOTES), `resolve_duplicates` (LAST_LOWEST), `resolved_keys` (_RESOLVED). Each pilot script also resets LAST_LOWEST with a `global` statement in one of its own functions.
3. Scripts override block names after the block: Shriram broker re-assigns RTO_NAMES (default "master"), Go Digit re-assigns MAKE_DEFINITIONS.
4. Tests assign attributes on converter modules for nine block names: API_ENV, API_TIMEOUT, MASTER_DIR, MASTER_SHEET, RTO_NAMES (32 places), LAST_NOTES, _RESOLVED, load_masters and `default_output` (the guard that keeps suites out of `output\`). Many more files read EXTRA_SHEETS, LAST_LOWEST and RUN_WARNINGS from converter modules.
5. Each converter module holds its own run state today, and tests load several converters in one process.
6. The web app and the review tools start converters with `python -I`, which drops the script folder from the module search path: a converter must add its own folder before it imports `grid_core`.
7. Text readers to adapt: `check_regressions.py` (block identity check and block markers), `sync_shared.py`, `tools/preflight/local_only_check.py` (its runtime file list must include `grid_core/`), `tools/insurer_review/profile_schema.py` and `make_profiles.py --check` (read converter text), `tools/insurer_review/code_lint.py` (also point it at the engine file).

**Consequence.** Importing the block as an ordinary module gives its functions their own globals: the test patches, the script overrides and the per-converter state would silently stop reaching them, the `default_output` guard included. Making that safe means rewriting nine test patch targets and the converters' overrides, which weakens the proof "existing tests unchanged and green".

**Design chosen for the pilot (approved by the user, 5 Dec 2026):**
- `grid_core/engine.py` holds the block moved verbatim: the one copy. `grid_core.install(globals())` executes it inside the converter's own module namespace, at the place where the block was; the converter keeps its header, imports and own code. One namespace means the same behavior by construction, and the tests, `capture.py` and `review_lib.shared()` work unchanged.
- Proof of a verbatim move: a test requires the engine text to equal the block the not-yet-migrated converters still carry. `check_regressions.py` keeps its identity check among the scripts that still carry a block, and demands that a migrated script carries none and calls `install`.
- New code goes into real modules: `grid_core/rules.py` (registry lookup hook: off with `GRID_REGISTRY=off`, neutral with an empty or missing registry) and `grid_core/flags.py` (flag-cluster exporter: settled `B*` notes kept apart from unresolved flags, one dedupe key). Decided: the hook is attached from outside. `rules.attach` wraps the converter's `_env_json` after the install and fills the two legacy channels only when a command-line run leaves them unset (the web app's own files always win), so the engine text stays equal to the legacy block until the other eight converters move.
- `grid_core.bare_engine()` (a converter-less namespace for the tools) was proposed and is **not built**: the host names the engine needs (the Excel extensions, the key columns, the output folder, the Colab helper) differ per converter, so a converter-less namespace would have to invent them. The review tools keep loading a converter, which works unchanged.
- Splitting `engine.py` into topic modules (tables, masters, review) is a later, separate step: the state must first be held in an explicit run object and the nine test patch targets moved. Propose it after all eleven converters use `grid_core`.

**Acceptance (unchanged):** `check_regressions.py` text identical to the baseline line for line; every regression CSV byte-identical to the baseline copies (the two red Go Digit cases included); flag-cluster captures identical; `dir()` of each migrated converter equal to the old module's; `tests/run_tests.py` with the same 2 red results plus the new suite green; web app tests with the same 1 red; both lints clean; `output\` untouched.

**Method:** back up each converter to `backups\<name>.<yyyymmdd-hhmm>.py`; migrate one at a time (Go Digit, ICICI, Shriram broker); `--only <case>` while iterating; the full run once at the end; then stop and ask for the GO for the other eight.

### Result of the pilot (5 Dec 2026)

**Status:** built and verified on the three pilots only. **Nothing is committed, blessed or pushed**, and the other eight converters are untouched. The converters as they were are kept in `.tmp_automation90/backups/` (not in `backups\`, which did not move).

**Lines removed per converter.** Each pilot lost the whole 1,747-line shared block and gained an 11-line stanza (a comment, the `sys.path` bootstrap for `python -I`, `import grid_core`, the `install` call):

| Converter | Lines before | Lines after | Block removed | Stanza added | Net |
|---|---|---|---|---|---|
| `godigit_agency_to_config.py` | 5,212 | 3,476 | 1,747 | 11 | -1,736 |
| `icici_grid_to_config.py` | 4,319 | 2,583 | 1,747 | 11 | -1,736 |
| `shriram_broker_grid_to_config.py` | 4,030 | 2,294 | 1,747 | 11 | -1,736 |

`git diff --numstat` reads +9 / -1,745 for each file (two of the 11 stanza lines equal two lines of the old block). The block now exists once, in `grid_core/engine.py` (1,758 lines: the block verbatim under a comment header); `__init__.py`, `rules.py` and `flags.py` hold 76, 179 and 184 lines. The eight converters that still carry a copy (8 x 1,747 lines) are the rollout.

**Verification against the baseline** (disposable copies under `.tmp_automation90/`, the venv interpreter, `GRID_REGISTRY=off`, `GRID_MASTER_SOURCE=excel`, `GRID_LEARNED_READINGS=off`):
- `check_regressions.py`: the output equals the baseline line for line except the four structural lines that replace "shared question block identical in all 11 scripts" (three "installs grid_core and carries no copy of the block" lines and one "identical in all 8 scripts that still carry it and equal to grid_core/engine.py"). 24 cases identical to their baselines; the same two Go Digit cases fail with the same numbers. All 26 regression CSVs are byte-identical to the baseline copies, the two red ones included.
- `tests/run_tests.py`: 41 suites, 39 ok, 2 FAIL, the same two as before this job (`rsa_tests_notes.py`, `insurer_review_tests.py`); the only difference from the baseline is the two new suites (`registry_tests.py` from Phase 1, `grid_core_tests.py`).
- `tests/grid_core_tests.py` (94 checks, 0 FAIL; the one check that compares with the Phase 0 audit needs its scratch folder, so a bare copy of the tree runs 93 and skips it): the engine equals the block the other eight carry; `install` puts every function the engine defines into the converter's namespace with the converter as its globals; overrides, test patches and per-converter run state reach the engine as before; tracebacks show `grid_core/engine.py` lines; the registry hook is off with `GRID_REGISTRY=off` and neutral with a missing, empty or unreadable registry; the exporter keeps settled `B*` notes apart from unresolved flags; no cell reference in the new code.
- `npm test --prefix webapp`: 101 tests, 100 pass, 1 FAIL, the password-protected workbook test, with the same download hash as before this job.
- Structure-shift matrix on the pilots' six grids (Shriram broker, the four ICICI workbooks, Go Digit; each base grid plus every operator that applies to it): 105 checks, 0 FAIL.
- Flag captures of the nine pilot cases: the uploads are byte-identical and the cluster export has the same 137 decision points.
- Guard mutations, each caught by `check_regressions.py` and restored byte for byte: the engine drifts from the copies, a migrated converter loses its `install` call, a converter that still carries the block drifts from the others, a migrated converter gets a private copy back.
- Lints: `cellref_lint.py` finds 0 cell references in the 37 docs and skills and in the new code; `local_only_check.py` searched 59 runtime files (`grid_core/` included) and found no hosted channel. The insurer-review checks (profile schema, flows, profiles) give the baseline result (only the stale Shriram profile, as before); no symbol a pilot profile names lives only in the engine.
- `output\` (24 files) and `webapp\data` (95 files, the live database and its write-ahead log included): size, time stamp and SHA-256 identical before and after; nothing in `output\`, `backups\` or `regression\out` is dated today. **Nothing that was green before is red now, and nothing that was red before has changed.**

**What the pilot found (each is a decision or a follow-up for the rollout):**
1. **One existing web test read converter text.** `webapp/test/runner.test.js` asserted that every converter's own text contains the service-mode marker; for a converter that installs `grid_core` the marker lives in `grid_core/engine.py`, so the test now accepts either place. It is the only existing test that changed.
2. **The Dockerfile copied the converters by pattern only**, so a migrated converter would stop at "No module named grid_core" in the image. It now also copies `grid_core/`. Checked in a Docker-like folder layout; there is no Docker here, so the image itself was not built.
3. **The registry hook is on by default for command-line runs.** With the real registry, the pilots' command-line output differs from the baseline only in `remarks` (Go Digit 3 rows per case, Shriram broker 40 / 40 / 30 rows in its three cases, ICICI none), because approved entries now apply where only the web app applied them. `GRID_REGISTRY=off` gives the old output exactly; the web app sets both legacy channels itself and is unaffected; the regression and test runners set it off. This is the one change that can move an accepted upload, so the user decides whether command-line runs consult the registry by default.
4. **The review flows lint a converter, not the engine.** `review_tool.py lint-code` takes any `--file`, but each insurer's profile names only its own scripts; a fix to shared logic now lands in `grid_core/engine.py`. At rollout, add the engine to the profiles' lint line through `profile_facts.py` (regenerating profiles would also rewrite the stale Shriram profile, a pre-existing red that is not to be fixed unasked, so it was left alone for the pilot).
5. **`grid_core.bare_engine()` is not built** (see above): the review tools keep loading a converter, which works unchanged.
6. **The running web app uses the working tree.** Its next job on a pilot insurer runs the migrated converter (byte-identical on every regression grid and in the end-to-end tests); it was idle, and its database was not touched.
7. **Proposed, not edited: guardrail 8 of `CLAUDE.md`.** While any converter still carries a copy: "edit the shared block in `grid_core/engine.py`, then `python sync_shared.py grid_core/engine.py`"; once all eleven are migrated `sync_shared.py` is retired and the sentence shrinks to "edit `grid_core/engine.py`". **Applied:** the interim wording went into the pilot commit and, after the rollout, `CLAUDE.md` guardrail 8 reads "edit the shared block ONCE, in `grid_core/engine.py` (all 11 converters install it and carry no copy; `sync_shared.py` is retired, `check_regressions.py` fails on a private copy)".
8. **Committing:** the tree holds 42 untracked leftovers under `tests/` from older runs, next to the new `tests/grid_core_tests.py` (which belongs to the pilot); stage the pilot by path, never by `git add -A`.

**Next, after the user's GO (done 5 Dec 2026, see the result of the rollout below):** commit the pilot by path; migrate the other eight one at a time with the same stanza, a backup first and `--only <case>` while iterating (`check_regressions.py` already accepts any mix of migrated and carrying converters); one full verification at the end; retire `sync_shared.py` and the block-identity check when the last converter has moved; then the topic split of `engine.py`.


### Decisions at the pilot checkpoint (the user, 5 Dec 2026)

"GO - Pilot is approved." Six decisions on the six points of the pilot report:

1. **`GRID_REGISTRY` stays ON by default for command-line runs**, with `GRID_REGISTRY=off` as the escape hatch; regression runs stay isolated from the local registry file.
2. **The live web app is fine as it is** (it sets both legacy channels itself).
3. **`webapp/test/runner.test.js` and the `Dockerfile` changes are approved.**
4. **The insurer-review profiles stay untouched for now**: no regeneration and no clearing of the stale Shriram red during Phase 2.
5. **`CLAUDE.md` guardrail 8**: the proposed interim wording for the pilot commit, simplified once all eleven converters are migrated; `sync_shared.py` is retired at the end of Phase 2.
6. **Commit hygiene**: commit strictly by explicit file paths, never `git add -A`; the 42 untracked leftovers under `tests/` stay untouched.

Then the order of work: commit the pilot, migrate the other eight one at a time (backup first, `--only <case>` while iterating), one full verification, and stop for the next GO (commit the rollout, start Phase 3).


### Result of the rollout (5-6 Dec 2026)

**Status:** all eleven converters install `grid_core`, verified in disposable copies on the very files that were then committed. **Committed on 6 Dec 2026 as `1e49c9c` (47 tracked files, staged by explicit path); nothing is blessed or pushed.** Phase 3 was left to a fresh session by the user's decision. The converters as they were before the last fix of this step are kept in `.tmp_automation90/backups/` (not in `backups\`, which did not move).

**Lines removed per converter** (`wc -l` of the file at the Phase 1 commit `0f2ee23` and of the file now; each converter lost the whole 1,747-line shared block and carries the same 11-line stanza):

| Converter | Lines before | Lines after | Net |
|---|---|---|---|
| `godigit_agency_to_config.py` | 5,212 | 3,476 | -1,736 |
| `icici_grid_to_config.py` | 4,319 | 2,583 | -1,736 |
| `indusind_grid_to_config.py` | 3,393 | 1,657 | -1,736 |
| `liberty_grid_to_config.py` | 2,744 | 1,008 | -1,736 |
| `magma_grid_to_config.py` | 2,871 | 1,135 | -1,736 |
| `rsa_gcv4w_comp_to_config.py` | 2,882 | 1,146 | -1,736 |
| `rsa_pvtcar_to_config.py` | 2,825 | 1,089 | -1,736 |
| `sbi_grid_to_config.py` | 3,543 | 1,807 | -1,736 |
| `shriram_2w_to_config.py` | 3,181 | 1,445 | -1,736 |
| `shriram_broker_grid_to_config.py` | 4,030 | 2,294 | -1,736 |
| `united_commission_to_config.py` | 3,302 | 1,566 | -1,736 |
| **Eleven converters** | **38,302** | **19,206** | **-19,096** |

`git diff --numstat 0f2ee23` over the eleven converters reads 100 lines added and 19,196 deleted (+9 / -1,745 per file, Magma +10 / -1,746). 19,217 lines of copies (11 x 1,747) became one engine of 1,758 lines.

**Proof that the move is mechanical** (`.tmp_automation90/phase2_scan/verify_block_equality.py`, read-only): the block in `grid_core/engine.py` is character-identical to the block each of the eleven converters carried at the Phase 1 commit (1,745 lines once the trailing blank lines are dropped; 0 differing lines in all eleven). With the engine block put back in place of the stanza, ten converters equal their Phase 1 file byte for byte, and Magma differs by the one moved `EXCEL_EXTS` line (finding 3).

**Verification against the baseline** (disposable copies under `.tmp_automation90/`, the venv interpreter; the baseline is a copy made before this job and never touched; each run uses the environment the runners set, and `check_regressions.py` is never given `GRID_RTO_NAMES`):
- `check_regressions.py`, clean environment: 26 cases, 24 ok and identical to their baselines; `godigit_oct26` and `godigit_nov26` fail exactly as before (the unblessed Go Digit v3), so the run ends with "2 case(s) need attention", as the baseline did. The text equals the baseline text line for line except that the one line "shared question block identical in all 11 scripts" became eleven "installs grid_core/engine.py and carries no copy of the block" lines. All 26 regression CSVs are byte-identical to the baseline copies, the two red ones included.
- `tests/run_tests.py` (quick set): 41 suites, 39 ok, 2 FAIL: the same two as the baseline (`rsa_tests_notes.py`, 1 check, the "valid till" wording; `insurer_review_tests.py`, 1 check, the stale Shriram profile). Every suite the baseline ran gives the same result; the only differences are the two new suites, `registry_tests.py` (132 checks with the person's registry file in the copy; Phase 1) and `grid_core_tests.py` (174). Checks passed: 3,143 on the baseline, 3,449 now (3,143 + 132 + 174); failed: 2 both times.
- `tests/grid_core_tests.py`: 174 checks, 0 FAIL: all eleven converters (no private block, one install call with the right names, the web app's id for the very file, `python -I` start from another folder, own namespace, master folder), the eleven stanzas equal apart from two names, a stanza that needs no `__file__`, `check_structure` on a fake folder (ok, copy, both, neither), the stub, the registry hook and the exporter.
- `npm test --prefix webapp` (with `PYTHON` set to the venv interpreter): 101 tests, 100 pass, 1 FAIL, as on the baseline: the password-protected workbook test, with the same download hash (`d98eb262...`) and the same expected hash.
- Structure-shift matrix (quick set, every subject): 120 passed, 1 failed; the 121 result lines are the same set as on the baseline copy. The one failure, `rsa_pvtcar / header_noise` (19,620 rows, DIFFERENT), is red on the baseline too and is on record from 2 Dec.
- Slow suites (`liberty_tests`, `liberty_interactive_tests`, `magma_interactive_tests`, `env_tests`, `insurer_review_dry_runs`): exit codes 0, 0, 1, 0, 0, as on the baseline, with the same result lines. `liberty_tests`: 21 lines with its one known FAIL ("PC columns in grid ignored"). `liberty_interactive_tests`: 47 lines with its five known FAIL lines (the EV column and the slab names); the one difference is the wording of the check that was adapted, which passes. `magma_interactive_tests`: 61 PASS lines, then the crash in the suite's own file read (it reads a downloaded review workbook as text). `env_tests`: 77 result lines identical, 0 failures. `insurer_review_dry_runs`: 18 passed, 0 failed, run in the copy that holds the regression outputs it reads (a fresh copy has none and skips every insurer).
- Insurer-review profiles: the hash of each of the nine profiles equals the baseline and only the Shriram profile is STALE, as before; no profile was regenerated (decision 4).
- The registry hook (on by default for command-line runs, decision 1) with the person's real registry file, all 26 cases rerun with `GRID_REGISTRY` unset and compared cell for cell with the hook-off output (`.tmp_automation90/phase2_scan/registry_effect.py`): only the `remarks` column ever moves, in 5 cases and the same two insurers the pilot report named (Shriram broker 40 / 40 / 30 rows, with the flagged count falling from 343 to 303, from 367 to 327 and from 432 to 402; Go Digit 3 rows in each of its two cases, flagged from 90 to 87 and from 828 to 825). The other 21 cases, which cover every other converter, do not move in any cell, although the real registry holds 96 entries for all nine insurers and the global section (77 approved, 19 unreviewed and inert): no approved entry changes those grids.
- Lints: `cellref_lint.py` finds 0 cell references in 37 files; `local_only_check.py` searched 59 runtime files and found no hosted channel.
- `output\` (24 files) and `webapp\data` (95 files, the live database and its write-ahead log included): size, UTC time stamp and SHA-256 identical to the start of Phase 2 (`.tmp_automation90/phase2_scan/manifest.ps1`, taken again at the end); nothing in `output\`, `backups\` or `regression\out` is dated today.

**What the rollout found (each is a decision or a follow-up):**
1. **The stanza's first line read `__file__` bare**, while the engine and `install()` guard every use of it: a converter pasted into a notebook cell would have died with a `NameError` before it reached `install`. It was found while reading the stanza against the engine's idioms during verification (every test starts a converter as a file, so none could see it) and fixed in all eleven the same evening (`globals().get("__file__", "scripts")`, one line each; the converters before the fix are in `.tmp_automation90/backups/`, stamp 20261206-2007). A new check runs the stanza under `python -I -c`, which has no `__file__` and puts no folder on `sys.path`; putting the bare line back into one converter fails it and the stanza-equality check. Every result below the proof of the move was taken on the fixed text.
2. **The pilot stanzas had a typo in their heading** (`# %` for `# %%`; the `%` operator ate one): fixed in the three pilots, and `tests/grid_core_tests.py` now requires all eleven stanzas to be the same text apart from their two names.
3. **Magma defined `EXCEL_EXTS` below the stanza.** `install` refuses a converter that lacks a name the engine needs above the call, so that one literal moved into the settings above it (apart from the stanza, the only text difference between Magma and its Phase 1 file).
4. **A second existing test changed** (after `webapp/test/runner.test.js`): `tests/liberty_interactive_tests.py` compared the pasted question layer of the Liberty and Magma scripts and crashed once there was none to compare; it now checks that both scripts install the engine and carry no block of their own.
5. **`check_regressions.py`** replaced the block-identity check by `check_structure` (every converter installs `grid_core` and carries no copy), tested on a fake folder; `sync_shared.py` is a retired stub that changes nothing; `CLAUDE.md` guardrail 8 now says "edit the shared block ONCE, in `grid_core/engine.py`".
6. **Docs and skills say the same everywhere** (`AGENT_CONTEXT.md`, `docs/`, the README with the Colab note, `lessons_learned.md`, ten skills, nine insurer references, the fix-grid command, the review-engine workflow); historical entries stay as they were.
7. **Pre-existing and left alone:** Liberty and Magma print a `SyntaxWarning` for an invalid escape in their header docstring (it is in the Phase 1 files); Go Digit's own code reads `__file__` bare once (its learned-readings lookup).
8. **Open, by the user's decisions:** the profiles' lint line does not include `grid_core/engine.py` yet, so a fix to shared logic lands outside every profile's lint scope; the Docker image was never built (no Docker here); the topic split of `engine.py` waits.
9. **Committing (done 6 Dec 2026):** the 47 modified tracked files were staged by explicit path and committed as `1e49c9c`, never with `git add -A`; the 42 untracked leftovers under `tests/` stayed out. Not pushed.

**Red before, red now, none new** (do not bless or fix unasked): `rsa_tests_notes.py` (1 check, the "valid till" wording); `insurer_review_tests.py` (1 check, the stale Shriram profile); `check_regressions.py` cases `godigit_oct26` and `godigit_nov26` (the unblessed Go Digit v3 of 18 Nov: 90 flagged where 10 were expected; 134,310 rows and 828 flagged where 134,179 and 436 were expected); the web test of the password-protected workbook (download hash `d98eb262...`); the shift check `rsa_pvtcar / header_noise`; in the slow suites the Liberty EV-column and slab-name checks and the Magma interactive suite's own file read. **Nothing that was green before is red now, and nothing that was red before has changed.**

**Done 6 Dec 2026:** the rollout was committed by path as `1e49c9c` (47 tracked files, not pushed). **Next:** Phase 3, the generalised local-model triage (section 7), built in a fresh session on this branch and committed on 7 Dec 2026 (18 files by explicit path, not pushed). Phase 4 starts in a fresh session.
