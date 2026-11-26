# Grid notes and the remarks column

> Moved from `CLAUDE.md` on 26 Nov 2026 (that file is now a lean index). **Read this when** a grid note is flagged, resolved or to be applied, or you add a script (every script uses `ManualReview`).

## A note the person resolved is never flagged again (the user, 31 Oct 2026: "whenever anything is added in the memory the portal should consider it at once ... never ambiguous / manual check required again")
In the web app a note card has three answers: **Explained** (remember what it means), **No action needed**, **Leave it flagged for now**. The first two make the note RESOLVED: the app writes its text into the list
`GRID_STANDING_NOTES_FILE` at the start of EVERY run (so a rule saved a minute ago acts in the next run), and `ManualReview.flag` of the shared block drops a flag whose `fold_key` is in that list - for the grid's own
notes AND for the converters' own checks (rounding, MISP, 'Few RTOs ... declined' ...), which used to be impossible to switch off. **Numbers do not make a new note** (the user: "the condition remains the same only the PO % changes, treat both same"):
`fold_note` (Python, shared block) / `foldNote` (`webapp/src/memory.js`) fold every number to `#` EXCEPT an RTO code (`RJ-14`) and a list of three or more numbers (`EXL RTO codes 03, 06, 18`), where the number IS the condition.
A note whose card is open ("Ask me instead") or was left flagged is not in the list. The job page shows a resolved note as 'From memory' (one card per issue); rules are switched off / deleted on the Memory page. A resolved note is only
silenced - it is not applied: a decision that must change the rows is code (`DISCOUNT_ROUNDING = "sheet"` in Go Digit: a discount limit is written as the SHEET SHOWS it - a cell formatted '0%' shows the nearest whole percent, a '0.00%' cell is written as it is, so 67.5 stays 67.5; `HAZARDOUS_MODE = "tnc"` in Shriram, the grid's own percentage written into add_tnc as `Hazardous category PO N% less`).
Tests: `tests/resolved_notes_tests.py` (every script), `webapp/test/notes.test.js`, the Go Digit end-to-end test in `webapp/test/http.e2e.test.js`.

## Notes the script cannot apply: the remarks column (standing rule from the user, all scripts)

The `remarks` column is already one of the 42 upload columns. A note or text rule that a script cannot turn into logic is
**never guessed at, never asked about and never stops the run**: the rows it may affect get
`Manual Review Required: [the note text]` in `remarks` (several notes joined with ` | `), so the user can clarify it with the insurer
and map those rates by hand. Do not write fallback logic for combinations a note does not mention. This is implemented once, in the
shared block: `ManualReview` (`review.flag(text, rows)` then `review.report(df, log)` before the frame is returned) and
`unknown_notes(texts, STANDING_NOTES)`. Every script - **including every future one** - must use it; `check_regressions.py` fails a
script that does not. When you add or change a script: create `review = ManualReview()` in `build`, flag every note / text rule that
is not applied (scoped to the rows it may affect, never fewer), and keep a `STANDING_NOTES` list of notes already known to need no action.
The comparison with an earlier upload ignores `remarks`; `check_regressions.py` reports "ONLY the remarks column differs" separately from
"the rates moved".
