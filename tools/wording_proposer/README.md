# wording_proposer - rules for CD1 texts the grammar does not read (Go Digit)

The last section, "Phase 3", is the wider tool of the 90% automation plan: the triage of the unresolved flags of every insurer. Everything above it is about CD1 readings.

Phase A of the local-model plan the user approved on 25 Nov 2026. **Phase A uses no model.** These tools work with the checks that live inside `godigit_agency_to_config.py`
(`cd1_prove` and the functions under it) and with a deterministic baseline, which is the ceiling any proposer - a model included - has to stay under. The local-model tools of phase B are described at
the end of this file; **no conversion run uses them** (a test checks that the Go Digit script does not even name them).

## The idea in four lines

1. A conversion run never calls a model. When the grammar refuses a CD1 text, the run looks the text's **shape** (the text with its numbers blanked) up in `rules\learned_readings.json`.
2. A rule is a sentence pattern a person approved: where the age phrases and the cap phrases of the example lie (token spans), grouped. It holds no number and no meaning.
3. What a phrase means - its kind and every number - is read out of the phrase by the grammar's own patterns, run on the whole text so their look-aheads see what follows.
4. The phrases are written back as one clean text, and the grammar must read that text to the very slots the phrases give by themselves. Anything outside the phrases must be a separator or one
   of the filler words `for`, `age`, `and`, so nothing is skipped and nothing is invented. A failed check leaves the text flagged exactly as today.

`GRID_LEARNED_READINGS=off` switches the layer off; `GRID_LEARNED_READINGS_FILE` names another rules file. Every rule is re-checked against its own example each time the file is loaded.

## Files

| File | What it does |
|---|---|
| `common.py` | loads the script as a module, shared paths |
| `build_benchmark.py` | freezes `benchmark\cd1_benchmark.json` from the tests' hand-checked tables: the gold wordings (with the split into dev and a sealed test, cut by shape), the texts that must be refused. `--check` compares with a rebuild; `--force` only with the user's OK |
| `baseline_cd1.py` | every way to cut a text into known phrases; a text is read only when all valid ways give one reading, two readings = ambiguous = refused |
| `score_cd1.py` | scores any proposer (a function from a text to a proposal) against the benchmark, through the script's own checks; a false accept must be 0 |
| `rules_store.py` | the rules file: make a rule (only from a proposal that passes the checks), add, load, canonical bytes with one rule per line |

Run `python tools\wording_proposer\score_cd1.py` (add `--split test` for the sealed part). The tests are `python tests\wording_proposer_tests.py` (in the quick suite): the sabotage suite makes thousands of
wrong proposals from the correct ones and none may be read as a different reading, and each check is switched off in turn to prove it matters.

## What it cannot do

- It reads new **arrangements** of phrases the grammar already knows. A new meaning - a make, a state, a condition such as `only Tata`, a relation word - is refused by design and stays flagged for a person.
- The baseline's vocabulary was written with the real wordings in view, so its coverage on them is a ceiling, not a forecast for the next month's new wordings.
- Texts with one cap for every age (no age group) are read by the grammar itself and are not what a rule is for.

## Phase B - a small local model as an OPTIONAL proposer (25 Nov 2026)

Approved by the user on 25 Nov 2026, **each download asked for separately**. A model is only ever a PROPOSER. It is asked about a CD1 text the grammar already refused; its answer goes through
exactly the same four checks (`cd1_prove`) as every other proposal; "not sure" leaves the text flagged as today. Nothing here is imported by a conversion script.

### How a text goes to the model and back

1. `llm_proposer.candidates` lists every token-aligned piece of the text (at most 18 tokens, never starting or ending on a separator mark).
2. `llm_proposer.grammar` turns those pieces into a GBNF grammar: the ONLY replies the server can produce are `{"groups":[{"ages":[piece,...],"cap":piece},...]}` where every piece is one of them.
   The model can neither write a number that is not in the text nor invent a phrase; `{"groups":[]}` is its way to say "not sure".
3. The prompt is one fixed instruction, six worked examples (`examples_cd1.json`: wordings the grammar already reads, from the dev split only, written down by a rule from the baseline's proposals,
   so an example can never teach a reading the checks would refuse; never the text being read, never a wording of the sealed test) and the text.
4. `llm_server.py` starts `llama-server` on the loopback address only, offline, one slot, temperature 0, a fixed seed, and checks the SHA-256 of the build and of the model file at every start.
5. `to_proposal` turns the pieces into token spans, left to right; the four checks decide. A model can therefore only choose HOW to cut a text into phrases the grammar knows.

| File | What it does |
|---|---|
| `runtime.lock.json` | the user's approval in writing: the llama.cpp build and each model with the exact URL (a revision, never a branch), size in bytes, SHA-256 and licence |
| `fetch.py` | `status` / `get <id>`: downloads only what the lock names, only by name, resumes a broken download, deletes a file that is not the pinned one, never overwrites, refuses a host other than github.com / huggingface.co. Folders `runtime\` and `models\` are not in git |
| `llm_server.py` | starts / stops the server, one chat request at a time; the reply is read from `content`, or from `reasoning_content` when a chat template files the whole reply there (see the trap below) |
| `llm_proposer.py` | the pieces, the grammar, the prompt, the reading of the reply, the spans; every call is kept as a record (reply, seconds, tokens, why a text was not proposed) |
| `build_examples.py` | writes `examples_cd1.json`; `--check` says whether the file is what a rebuild gives |
| `bake_off.py` | `run <model> --split dev` / `run <model> --split test --sealed` / `table`: scores a model on the frozen benchmark through the script's own checks and writes `results\<model>_<split>.json` (model hash, build, benchmark and prompt hashes, every reply). The sealed test is refused without `--sealed` and a second time for the same model |

Only the wordings the grammar does NOT already read are scored (a proposer is never asked about the others), together with every text that must be refused. A **false accept** - a wrong reading, or a
must-refuse text read at all - is the number that has to be 0. The column "with the rules as referee" counts a model's reading only where the rules (`baseline_cd1`) find exactly one valid reading and it is the same.

### Results (25 Nov 2026)

Same prompt, same frozen benchmark, same llama.cpp build, 8 threads, temperature 0. "New wordings" are the wordings the grammar does not read by itself (dev: 44, sealed test: 23); "must-refuse" are texts nobody may read (dev: 183, sealed test: 79).

| Proposer | New wordings read right (dev) | Read wrong | Refused | Must-refuse texts read | Median per text |
|---|---|---|---|---|---|
| the rules (`baseline_cd1`), no model | 43 of 44 | 0 | 1 (two valid readings) | 0 of 183 | instant |
| Qwen3-4B-Instruct-2507 | 40 | 0 | 4 | 0 | 9.7 s |
| Granite 4.2 3B | 36 | 0 | 8 | 0 | 4.0 s |
| Qwen2.5-1.5B-Instruct | 33 | 0 | 11 | 0 | 3.9 s |

The dev winner, Qwen3-4B-2507, had its ONE look at the sealed test: **20 of 23 read right, 0 wrong, 3 refused, 0 of 79 must-refuse texts read** (the rules: 23 of 23, 0 of 79), median 5.9 s per text. With the rules as referee the
counts are 39 / 35 / 32 on dev and 20 on the sealed split. A model server held 4 to 5 GiB of RAM while it ran (the machine had about 2 GiB free of 15.6 GiB with other programs open). Sizes: the runtime 24 MiB, the models
1.04 / 2.09 / 2.33 GiB. Every reply of every run is in `results/<model>_<split>.json`, with the model's SHA-256, the server build and the hashes of the benchmark and the prompt.

**How to read these numbers** (two independent read-only reviewers went over them; every figure above was re-derived from the stored replies by code of their own):

- The rules are the ceiling **by construction**: `baseline_cd1` enumerates every cut the four checks can accept (a brute-force test of every span of 209 dev texts found no phrase missed and none extra). A bake-off can therefore only
  show how close a model comes; it can not show a model winning. No model read a text the rules did not, except the one dev wording with two valid readings: all three picked the hand-checked reading, which is a coin flip no check
  can judge (a wrong pick would have passed every check) - that text stays with a person, and the "referee" column leaves it out.
- "0 false accepts" is real but weaker than it sounds. 101 of the 183 dev must-refuse items are real wordings with one cap kind taken out of the grammar (their natural reading is refused only because of that) and 82 are adversarial
  texts. Of the proposals that reached the checks, 38 to 56 percent (by model) were valid readings under the full grammar and were refused only because the benchmark had taken that cap kind out of it; the other
  44 to 62 percent were refused by the checks for real reasons. Zero of 82 adversarial texts read bounds the false-accept rate under about 4 percent at 95 percent confidence; it does not prove zero.
- 44 wordings fall into only 30 distinct shapes, so only the two ends of the ranking separate (Qwen3 against Qwen2.5-1.5B); Granite against either neighbour is unresolved. The sealed split has even fewer wordings.
- The sealed split was cut by the exact number-blanked shape, so spacing and separator variants straddle it: between 8 and 19 of its 47 wordings (1 to 5 of the 23 new ones), depending on how loosely "the same up to spaces and separators" is read, have a twin
  in dev. Its numbers flatter a forecast for next month's unseen wordings - for the rules and for a model alike - and the baseline's vocabulary was written with these wordings in view.
- The two Qwen dev results were made before the harness recorded which field a reply came from (all their replies were in `content`); the sealed run and the Granite re-run used the final reply reader. The later hardening (no
  proxy, the runtime check, the job object, the sealed marker) changes nothing that is sent to a model.

**Decision rule of the plan** (approved 25 Nov 2026: "ship the deterministic parser if it does as well as the model"): the rules are the proposer; the model tools stay an optional second opinion and no conversion run uses them.
Phase D, the approval command that does exactly that, is below; phase C (shadow runs on the next real grids) is its `--dry-run` on a real month's review workbook.

### Traps seen

- **A chat template that opens a `<think>` block inside the prompt (Granite 4.x) makes the server put the WHOLE reply under `reasoning_content` and leave `content` empty.** The first Granite run read 0 of 44
  for that reason alone (every reply was correct JSON and every one was thrown away); `llm_server.chat` now falls back to `reasoning_content` and the record says which field it used. Read a score of 0 as
  a harness question first: look at the raw replies before judging a model.
- The server's own start-up text says no API key is set and cross-origin requests are allowed: it listens on the loopback address on a free port only while a bake-off runs, holds no data and has no tools.
- **An interrupted bake-off must not leave a model server holding gigabytes of RAM**: `with Server(...)` does not call its exit code when starting is interrupted, so `start` cleans up on any exception, the server is stopped at exit, and on
  Windows it sits in a job object that ends it even when the tool is killed hard (`kill_with_parent`; tested by killing a parent process).
- **The zip's hash says nothing about what is unpacked beside it**: `verify_unpacked` compares every unpacked file with the zip (and refuses an extra program), at unpack time and at every server start.
- **Urllib's default opener sends a request through the proxy of the environment or of Windows**, loopback included: every request of `llm_server` goes through its own opener without a proxy (`LOCAL`).
- A test that accepts either of two refusal messages passes with one guard deleted: each guard of the sealed look is tested against its OWN message, and `run` is tested with a stand-in server that records whether the marker exists when the server would start.

## Phase D - the approval command (25 Nov 2026): the person decides, the rules propose

`approve.py` turns the CD1 wordings the converter could not read into stored RULES, one pattern at a time, and only on a person's explicit answer. It needs no model (the proposer is `baseline_cd1`: the rules, which Phase B showed
are the ceiling for any proposer), no network and no password, and it does not change the Go Digit script: a conversion run finds `rules/learned_readings.json` by itself and lists every wording the rules read in the
review sheet `CD1 learned readings`. A rule is a sentence **pattern** (the wording with its numbers blanked) plus where its phrases lie; the numbers always come from the wording being converted, and the script's four checks run
on every wording again.

### A month with it

1. Run the converter as usual. Wordings it could not read are flagged `Manual Review Required`, and the review workbook (`output/godigit/GODIGIT_REVIEW_<yyyy-mm>.xlsx`) has a sheet `CD1 unread` (the wording, the grid rows it is on and the row's payout cells).
2. `python tools/wording_proposer/approve.py review output/godigit/GODIGIT_REVIEW_2026-11.xlsx` - or, in a chat, `/approve-cd1 <workbook>`. For each pattern it shows the wording, the reading in plain words and a code, and asks.
3. Run the converter again: the approved patterns are read - with each month's own numbers - and listed in `CD1 learned readings`; what is still unread stays flagged.

| Command | What it does |
|---|---|
| `review <source>` | the conversation: `y` approve, `n` or Enter not now, `r` reject for good, `q` quit; with two readings the person types the number of the right one. `<source>` = a review workbook (`.xlsx`), a text file (one wording per line) or `--text "wording"` (repeatable) |
| `review <source> --dry-run` | a shadow run: every proposal with its code, nothing asked, nothing written (and the command to apply them) |
| `apply <source> --approve CODE ... --reject CODE ...` | decisions a person already made. In a chat the agent runs the dry run, the person names the codes, the agent applies exactly those |
| `list` | the rules in plain words (the reading for each vehicle age), each re-checked by the script's own check |
| `remove <rule id>` | takes a rule back out (asks first; `--yes` does not) - the wordings of its pattern are flagged again |

Options: `--rules PATH` (default `rules/learned_readings.json` beside the script), `--again` (offer readings rejected earlier), `--by NAME` (written into the rule as the approver). Exit code 2 and a `STOPPED - ...` line on a problem.

### What a question looks like

```
[1 of 3]  2 wordings of this pattern, on 14 grid rows
  The wording:   0-2 yr for - 0-60%; 3yr+ - 0-90%
  The pattern:   #-# yr for - #-#%; #yr+ - #-#%
  Also:          0-2 yr for - 0-70%; 3yr+ - 0-85%
  The rules read it this way (all four checks passed):
     group 1: ages "0-2 yr"  ->  limit "0-60%"
     group 2: ages "3yr+"  ->  limit "0-90%"
     so the limit for each vehicle age is:  New 60 | 1 Yr 60 | 2 Yr 60 | 3 Yr 90 | 4 Yr 90 | 5 Yr 90 | 6-10 Yr 90 | 11+ Yr 90
     code 4dccd66a
  Approving saves a rule for the PATTERN: every CD1 wording of this pattern is then read this way, with its own numbers, ...
  Your answer:  [y] approve   [n] not now   [r] reject for good   [q] quit  >
```

### What it guarantees

- **Nothing is saved without an explicit answer**: Enter means "not now", an answer nobody understands is asked again, the end of input means quit, a dry run writes nothing, and `apply` stops before writing anything if one code is unknown, named twice, both approved and rejected, or two codes are readings of one pattern.
- **A reading is offered only when the script's four checks accept it** - with the row's own payout cells when the workbook has them (a wording that names no age group whose payout cell has a payout is shown as "no limit named", as the converter will write it). When two readings both pass, the person
  chooses; a program never does, and the rule records how many were offered. A reading is a **grouping** of the age phrases (which ages share which limit): two groupings that give the same limits for the wording at
  hand only because two of its numbers are equal are still two readings - the rule is for the whole pattern and another wording of it, with other numbers, would tell them apart - so the person is asked and the
  question says why. Proposals that differ only in filler words or in how a range ("0-5 years") is cut into phrases are one reading, and the one with the fewest phrases is the one kept.
- **The converter's own loader has the last word**: after the write, the script's `cd1_rules` / `cd1_learned_slots` must read the wording back to exactly what was shown; if not, the rules file is put back byte for byte (or removed when it did not exist) and the history gets no event.
- **A record**: the rules file is canonical (one rule per line, atomic write, the approver, the date, the source and the code in each rule); `rules/learned_readings.history.jsonl` is append-only - every approval, rejection and removal. An id is never used twice (also after a removal) and a rejected or removed reading is not offered again.
  A reading's code is the pattern plus the token spans, never the numbers, so next month's wording of the same pattern has the same code.
- **A file problem is a message, never a traceback and never half a change**: a rules file that is not what the tool writes (not JSON, empty, a byte-order mark, no list of rules, an entry that is no rule, a folder) is reported
  with its name and left alone; the rules file is written atomically (a failed write leaves no temporary file); when the history line cannot be written the new rule is NOT kept (a rule never exists without its history
  line); a text file that is not UTF-8 is refused with what to do (the encoding is never guessed); a cell that says `NA` or `None` is a wording, not an empty cell; a form feed inside a wording does not cut it in two.

### What it can not do

- A wording of more than 100 pieces (the longest real one has 51) is listed `STILL UNREAD` as too long: the time of the enumeration grows steeply with the length (143 pieces take 0.2 s, 179 take 4 s, 540 take minutes).

- It reads new **arrangements** of phrases the grammar already knows. A wording with a new word, make, state or condition is listed `STILL UNREAD` with the reason: that needs a change of the grammar and is never a rule.
- A rule covers a pattern, not a meaning: if a month's numbers fail a check (a limit above 100, say) that wording stays flagged even though its pattern has a rule.
- One pattern has one rule. A rule that no longer passes its own check is reported (`rule_broken`) and must be removed before another reading of the pattern can be approved.
- The stored `expect` (and the `reads as` line of `list`) is the reading of the example WITHOUT payout cells - that is what the script's own re-check on load compares. For an age the wording leaves out, each row's own payout cells decide at conversion time
  (the grammar's rule for every wording it reads itself, flagged by name); the approval question shows the limits WITH the row's own cells, which is what the converter will write for that row.
- It has been exercised on the real grammar with wordings built from the benchmark (a stray `for` / `age` between phrases: about 4,800 of 45,813 such variants are refused by the grammar and read by the rules) and end to end through the converter. The first real approval is the user's, on a real month.

## Phase 3 - triage of the unresolved flags, for any insurer (6-7 Dec 2026)

`triage.py` takes the unresolved flag clusters of `grid_core.flags` (a `flag_clusters.v1` export, or capture folders) and writes one record per cluster: a **proposal** (tier `high` or `medium`) or an **escalation** (tier `escalate_to_code`, with reason codes).
It never writes an upload, the registry, the learned rules or anything a conversion run reads. Approving a proposal into the registry is Phase 4 of `PLAN_90_AUTOMATION.md`.

| Command | What it does |
|---|---|
| `triage.py run --capture <folder> --out <file>.jsonl` | triage the clusters of capture folders (`--capture` can repeat; `--clusters <flag_clusters.json>` reads an export instead). Writes the file and `<file>.stats.json` beside it. `--insurer` limits it; `--model qwen3-4b-2507` starts the local model for the notes that need one (without it they escalate with `no_model_available`) |
| `triage.py report <file>.jsonl --samples 5` | counts per insurer and a few records in plain words |
| `approve.py proposals <file>.jsonl` | the same file for reading, for any insurer; approves nothing and writes nothing |

A proposals file quotes grid notes and this repository is public, so keep it under `proposals\` (git-ignored). The command refuses a path under `output\`, `registry\`, `master\`, `rules\`, `regression\`, `backups\` or the web app's data folder, a name that does not end in `.jsonl`, and a file it did not write itself.

### What happens to a cluster (all of it code; the model only ever answers inside a grammar)

1. **At the door** (`cluster_input.py`): only unresolved clusters; a note that an approved decision already settles is not asked again.
2. **Routing** (`families\__init__.py`): a category the registry's taxonomy marks `skip` goes to code; a Go Digit CD1 notice goes to `cd1` (the rules only, no model); a "name is not in the master" notice goes to `alias_candidate`; everything else to `note_decision`.
3. **`note_decision`**: a note that touches a rate, a change, a limit or any digit, a place, a make, a band or a date is escalated **before any model is asked** (`guards.py`; the word list is wide on purpose). Only a note with none of those is put to the model, with the insurer's own approved standing notes as examples; the reply is one of `keep_flagged` / `ignore` / `explain` and a short sentence without digits. `ignore` and `explain` stop a flag, so they need a close approved precedent of the same action and are never above `medium`.
4. **`alias_candidate`** (reads the exported workbooks in `master\`, never the portal's API): a candidate only when the master holds the same name written differently (capitals, spaces, underscores, hyphens, `&`; comparison signs, `+`, `%` and a mark between two digits still tell names apart). An RTO name the person types into the grid (Go Digit, Shriram) is never questioned. The model is only asked to confirm when the converter gave no hint; an old or undated master file caps the proposal at `medium`.
5. **Validation**: every record is checked against the columns of `MASTER_SCHEMA.md` and the insurer's profile, its entry by `registry\registry.py` (rate keys and cell addresses are refused), and a record that names an approver is refused. A record that fails becomes an escalation.

| Tier | Meaning |
|---|---|
| `high` | checked by code and confirmed by a second reader (the converter's own hint, an approved precedent or the model); nothing silenced, no cap |
| `medium` | a valid candidate a person should read: not confirmed, silencing a flag, or capped (an old master file) |
| `escalate_to_code` | not a data decision (rates, arithmetic, layout, a missing group, an unreadable reply): the reason codes say why |

| File | What it does |
|---|---|
| `core.py` | the tier policy, the record and its validation, the reply grammars, the local-model client, the proposals file |
| `guards.py` | the risk word list, where a proposals file may be written, the registry's own checks |
| `schema_ref.py` | the columns and values of `MASTER_SCHEMA.md`, the insurer profiles, the approved examples, the master names |
| `cluster_input.py` | reads the cluster export and decides what is sent |
| `families\` | `note_decision.py`, `alias_candidate.py`, `cd1.py`, `guard.py` |
| `triage.py` | the command |

The tests are `tests\triage_llm_tests.py` (in the quick suite; a stand-in model, no server).

### Results (7 Dec 2026)

- **Pilot** (the unresolved clusters of the Go Digit, ICICI and Shriram regression grids): 132 clusters in the export, 9 settled by approved entries, 7 already decided by an approved note and not asked again, **116 triaged, all `escalate_to_code`, the model asked 0 times**. 110 are notes with a rate, limit, place or layout word; 6 are make groups that the exported make / model workbook (dated 25 Oct 2026) lacks. A normal conversion run reads the make groups from the portal's API, so check the portal before creating one.
- **Leave-one-out over the approved standing notes** (hide one decision, ask, compare): of 45 with one of the three actions, 43 stopped at the word list and 2 are CD1 texts (rules only), so the model was never asked and there is **no real-data accuracy figure for note decisions**. No approved alias exists to test.
- **Synthetic probe** (made-up inputs, 7 model calls of about 8 s): on four harmless notes the model answered `ignore` every time and the precedent rule stopped all four. On names written differently it proposed the right group three times (two `high`, one `medium` because it answered `different`); `25T` against `2.5T` and `71` against `7+1` never reached it.

With these locks the model adds little today. What lowers the number of flags is the person's own decisions (Phase 4) and creating the missing master groups.

Trap seen: the note prompt first said "rate grid", the model repeated `rate` in its reason, and the reply filter escalated a harmless note for it. A prompt does not use the words the reply filter rejects.
