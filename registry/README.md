# registry - the unified rule registry

Phase 1 of `PLAN_90_AUTOMATION.md`. One file, `rules_registry.json`, holds the rules the person has approved, namespaced by insurer, in one schema. Today
the same kind of knowledge sits in five stores with five formats; this folder is the loader, the schema and the one-way import of those stores.

**Nothing reads the registry yet.** No converter, no web app route and no test of an insurer depends on it; the five older stores stay where they are and
stay in charge. Phase 2 and later decide when a reader moves over.

| File | What it is |
|---|---|
| `registry.py` | The loader: schema, validation, identity keys, deduplication, the canonical file. Local only, no network, no grid library. |
| `migrate_legacy.py` | The import of the five older stores into the registry. Additive, repeatable, read-only on the old stores. |
| `rules_registry.json` | The registry itself, written by the import. Canonical bytes: one entry per line, sorted by id, no clock. **Local only: git-ignored.** |
| `rules_registry.example.json` | The committed template: one placeholder entry of every kind and status, nothing real in it. |
| `make_example.py` | Writes the template from the loader's own `add()` (valid by construction); `--check` fails when the committed file is stale. |
| `tests/registry_tests.py` | Its tests: fixtures for every store, the guardrails, the identity keys against the web app's own JavaScript, the template. |

**In git.** The real `rules_registry.json` holds the person's own rulings and the wording of insurer grid notes, and the repository is public, so it is never
tracked (the person's decision of 5 Dec 2026): `.gitignore` hides it, and the tests check that line and that the template carries nothing of the real file.
A fresh clone has no registry: code that reads it treats a missing file as an empty one, and `python registry\migrate_legacy.py` builds it from the
person's own legacy stores. After a schema change run `python registry\make_example.py` and commit the new template.

## The file

Schema `rules_registry.v1`. Top level: `schema`, `taxonomy` (the blocker categories) and `insurers`.

- **Namespaces:** `*` (every insurer) and the nine insurers named like the files under `tools/insurer_review/profiles` (godigit, icici, indusind, liberty,
  magma, rsa, sbi, shriram, united). A namespace holds exactly four lists:
  - `aliases` - a name mapped to another name (`map`), or a name the person said to leave as it is (`keep`);
  - `wording_rules` - a reading of a wording the converter could not read (a Go Digit discount reading), and the patterns that sort a flagged note;
  - `standing_notes` - a note the person ignored, explained or asked to keep flagged, a reason a standing note stays, a ruling on a family of notes;
  - `qa_overrides` - an answer to a web app question, a remembered failure, a correction the testing team decided.
- **An entry:** `id`, `key`, `status`, `scope.script`, `data`, `explanation`, `approved`, `created`, `sources`.
  - `status` is `approved`, `unreviewed` (listed, nobody has decided yet: no approver) or `disabled` (kept, never applied).
  - `approved` is `null` or `{by, on}`: `by` is `user` or `repo`, never a model; `on` is a date or empty.
  - `sources` says where the entry came from (store, reference, the old kind), so nothing is anonymous.
  - `id` is a short prefix (`al`, `wr`, `sn`, `qa`) and a hash of the section, the insurer, the converter and the key, so it does not change when the
    wording of the rule is touched. `key` is the identity: the same key means the same rule.

## What the loader refuses

Enforced in code and tested, for every write and every load (an invalid file is never repaired, it is reported):

1. **No rates.** A field named like a rate (payin, payout, rate, commission and the like) is refused; the schema allows no free-form fields. Rates only
   ever come from the grid.
2. **No cell references.** Every text of an entry is read by the project's cell-reference lint; an address, a column letter or a row number is refused.
   If the lint is missing the registry refuses to work (it fails closed).
3. **No model as approver.** `approved.by` is `user` or `repo`. A proposal that has not been approved by the person is an `unreviewed` entry.
4. **Nothing under `output\`.** Saving into the uploads folder is refused.
5. **No guessing a scope.** A rule whose scope names no known converter or insurer is not imported; it is listed with its reason.
6. **A conflict is never settled silently.** The same identity with another decision or status raises a `Conflict`; another spelling of the same text merges.

The identity keys (what counts as the same name or the same note) are ports of the web app's own functions in `webapp/src/memory.js`, so a rule means the
same thing on both sides. The tests compare them with the real JavaScript under Node and against recorded values.

## The import

```powershell
.venv\Scripts\python.exe registry\migrate_legacy.py --dry-run --report .tmp_automation90\migration\dry_run.md
.venv\Scripts\python.exe registry\migrate_legacy.py
```

| Older store | What it holds | Becomes |
|---|---|---|
| Web app memory (`webapp\data\app.db`, table `rules`) | `alias`, `kept_name` | `aliases` (`map`, `keep`) |
| | `standing_note`, `note_explanation`, `kept_note` | `standing_notes` (`ignore`, `explain`, `keep_flagged`) |
| | `answer`, `failure_note` | `qa_overrides` |
| Wording proposer (`rules\learned_readings.json`) | the Go Digit readings the person approved | `wording_rules` (`cd1_reading`) of godigit |
| Feedback loop (`tools\feedback\store\`) | rename rules | `aliases` (`map`) |
| | the correction memory | `qa_overrides` (`qa_correction`; the examples are dropped, they may hold rates) |
| Preflight (`tools\preflight\standing_reviewed.json`) | the reason a standing note stays | `standing_notes` (`standing_reason`); `unreviewed` when the reason says it was not reviewed yet |
| Blockers (`tools\edge_cases\blockers.json`) | sorting rules, the person's decisions, the categories | `wording_rules` (`blocker_pattern`), `standing_notes` (`ruling`), `taxonomy` |

- **Scope.** `global` goes to `*`; `insurer:<name>` and `script:<id>` go to the insurer's namespace (the converter's id is kept as `scope.script`),
  found through `webapp/src/registry.js`.
- **The switch.** A web app rule switched off (`enabled` 0) is imported as `disabled`; a retired feedback rule too.
- **Not copied.** The feedback case files (corrected cards, regression fixtures) are only counted in the report.
- **The live database** is read through a snapshot (SQLite's backup call on a read-only connection) because the web app may be running; it is the only
  legacy file not hashed before and after, the rest are.
- **Repeatable.** The import adds to the file and holds no clock: a second run merges every entry into itself and changes nothing (`unchanged`).
  `--fresh` starts from an empty registry instead of merging; `--dry-run` writes only the report.
- **Exit codes.** 0 = every legacy entry is in the registry; 2 = something was rejected or conflicts (the report lists each with its reason, nothing is
  dropped silently); 3 = the registry file cannot be used, a legacy file changed during the run, or `--out` points into `output\`.
- **Options.** `--out`, `--report`, `--snapshot-dir`, `--fresh`, `--dry-run`, and one option per legacy store (`--webapp-db`, `--webapp-scripts`,
  `--learned`, `--feedback`, `--standing`, `--blockers`) so a test can point it at fixtures.

Run it again whenever a legacy store has changed and the registry should catch up. Until a reader moves over, the legacy stores are the live ones.

## Search

`search.py` reads the file for **suggestions only** (similar past rulings in the approval queue, and its search box): BM-25 word search, local-model meaning search when one is installed, merged by reciprocal rank fusion. It writes nothing and the converters never import it. This package reaches no network: the model's client is `../tools/wording_proposer/embedder.py`, which the caller passes in. See `../tools/approval/README.md`.

## Tests

```powershell
.venv\Scripts\python.exe tests\registry_tests.py
```

It is in the quick tier of `tests\run_tests.py`. It writes only to a temporary folder and checks that `output\` was not touched.
