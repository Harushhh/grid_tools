# grid_tools - insurer grid -> portal rate-config upload CSV

Standalone Python scripts, not part of the Django portal. This file holds only the **non-negotiable guardrails, the main commands and an index**.
Open the document that owns a topic before you work on it. **Keep this file lean:** new detail goes into that document, never here.

## Non-negotiable guardrails

1. **Never invent or guess a rate, and never ask the user for one.** A number that cannot be read: ask which column to use (or to write 0 / leave rows out). Never drop rows silently. Turn ambiguity into a numbered question, not a hard-coded guess.
2. **A note or text rule the script cannot apply is flagged, never guessed:** `Manual Review Required: [the note text]` in `remarks` (shared `ManualReview`), on every row it may affect.
3. **Rate rules:** rates only from the grid; PO = PI - 7, floor 0; dates DD/MM/YYYY; STP rows have `NA` in `is_ncb` and `is_zd`; one entry with different payins keeps the LOWEST. The standing user rules at the bottom of `lessons_learned.md` are not up for debate.
4. **No hardcoded cell references.** Documentation and skills are rule-based: no cell address, column range, row number, column letter or code index in any `.md`. Name a place by its LABELS and the RULE that finds it (lint: `.claude/skills/grid-converter/scripts/cellref_lint.py`). Code finds columns by header text, never by position.
5. **`output\` hygiene:** never overwrite a file in `output\` the user may have uploaded; write there only under the script's own naming. Test suites must not write there (after running any suite check `find output -newermt <today>`).
6. **Names:** `master\` is the authority; a name it lacks is flagged, never replaced by a guess. RTO names follow the naming mode (`docs/names-and-masters.md`): do not 'fix' bare cluster names back into group names.
7. Where the scripts' conventions differ from the wording of `MASTER_SCHEMA.md`, it is deliberate: do not 'fix' them.
8. **Changing a script:** read `lessons_learned.md` first; back it up to `backups\<name>.<yyyymmdd-hhmm>.py`; make the smallest change; edit the shared block in ONE script, then `sync_shared.py`; spot-check rates against the grid by labels. Done only when `check_regressions.py` says `ALL OK` and `tests/run_tests.py` passes (`--all` if the shared block changed). `--bless` only after the user confirms.
9. **Stop and ask the user** when a column's meaning is unclear, a sheet looks like another product, row counts move by more than ~5% unexplained, or the only way forward is a guess. Never ask again for a decision the user has already given.
10. **Never touch `C:\Users\Harsj\insurance-broker-portal1`.** The web app and the portal stay separate projects. A password is never stored.
11. **Insurer work:** load the skills `grid-converter` AND `<insurer>-grid` before you ask the user anything. After every grid run the learning protocol (`AGENT_CONTEXT.md` section 12) and keep that insurer's `.md` and skill true in the same job (`learn.py skill`; a rule the user gives also goes into the decision log). A new script gets its skill and its `.md` in the same job.

## Main commands

- `/fix-grid <grid path(s)>` - a grid stopped converting, or converts differently, after the insurer changed its format.
- `/approve-cd1 <review workbook>` - Go Digit CD1 wordings the converter could not read: the rules propose, the USER decides (never answer for them).
- `/review-insurer <insurer> <verified.csv> <generated.csv> <grid>` - compare with the user's manually verified CSV and fix the converter by rules. Its many agents use much of the user's allowance: check `get_usage` and start with `mode: "audit"`.

## Index (open only what the task needs)

| Document | When to read it |
|---|---|
| `AGENT_CONTEXT.md` | Start here for any grid job: system rules, upload contract, playbooks (section 7), patterns, failures, decision log, learning protocol. Large, so open the sections you need. |
| `MASTER_SCHEMA.md` | Start here too, and before changing what any upload column holds. |
| `lessons_learned.md` | Before any fix; the standing user rules are at its bottom. |
| `docs/project-conventions.md` | Insurer work or a new script: skills, one reference per insurer, rule-based docs, the Job E review flows, behaviour every script shares. |
| `docs/fixing-a-grid.md` | Before editing any converter: the self-healing job, the full rules for any fix, keeping token use low. |
| `docs/names-and-masters.md` | RTO or make names: naming modes, Shriram master pipeline, RTO working list, master lists, output folders. |
| `docs/remarks-and-notes.md` | Grid notes: the `remarks` column, `ManualReview`, notes the user has resolved. |
| `docs/structure-shifts.md` | Writing or changing a reader: a re-laid-out grid must give the same upload or a clear STOP. |
| `docs/web-app.md` | `webapp\`, service mode, the shared block's service hooks, isolation from the portal. |
| `docs/tools.md` | Choosing a helper tool or test runner, and how to run Python here. |
| `README.md` | How a person runs the scripts. |
| `webapp/README.md`, `tools/insurer_review/README.md`, `tools/wording_proposer/README.md` | Work inside that component. |

### Per insurer

Each reference ends with its script's current-state entry; the insurer's skill is `.claude/skills/<insurer>-grid/SKILL.md`. Read both before touching that script.

| Insurer | Reference | Script(s) |
|---|---|---|
| Liberty General | `LIBERTY_GRID.md` | `liberty_grid_to_config.py` |
| Magma | `MAGMA_GRID.md` | `magma_grid_to_config.py` |
| Royal Sundaram | `RSA_GRID.md` | `rsa_gcv4w_comp_to_config.py`, `rsa_pvtcar_to_config.py` |
| United India | `UNITED_GRID.md` | `united_commission_to_config.py` |
| Shriram General | `SHRIRAM_GRID.md` | `shriram_broker_grid_to_config.py`, `shriram_2w_to_config.py` |
| Go Digit | `GODIGIT_GRID.md` | `godigit_agency_to_config.py` |
| SBI General | `SBI_GRID.md` | `sbi_grid_to_config.py` |
| ICICI Lombard | `ICICI_GRID.md` | `icici_grid_to_config.py` |
| IndusInd General (Reliance) | `INDUSIND_GRID.md` | `indusind_grid_to_config.py` |
