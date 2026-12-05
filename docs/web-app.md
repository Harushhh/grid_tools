# Service mode and the web application

> Moved from `CLAUDE.md` on 26 Nov 2026 (that file is now a lean index). **Read this when** you touch `webapp\`, the shared block's service mode, or anything between the app and the portal.

## Service mode and the web application (`webapp\`, 29 Oct 2026)
`webapp\` is a Node.js app (Express + SQLite, no build step; `webapp\README.md`) around these converters: upload a grid, run its script, download the CSV; a question the script cannot ask
becomes a **card**; every answer is stored as a **rule** (the memory); the next time the same or a very similar situation comes up the agent uses the rule by itself and says so.
"Leave it flagged, and stop asking" (28 Nov 2026) keeps a note or a missing name flagged and closes its card next time (`webapp\README.md`, "The memory, precisely").
The scripts stay the engine - the app runs them as child processes (`python -I -X utf8 <script> --no-prompt ...`), so the web path and the command line write the same bytes
(`webapp\test\*.e2e.test.js` compare the download with `regression\baseline.json`).
- **Service mode** is in the shared block (P-41 in AGENT_CONTEXT.md): `GRID_SERVICE=1` + `GRID_QUESTIONS_FILE` / `GRID_ANSWERS_FILE` / `GRID_ALIASES_FILE` / `GRID_STANDING_NOTES_FILE` / `GRID_REPORT_FILE`.
  Without them nothing changes. `tests/service_tests.py` runs the same checks against every script (it is in `run_tests.py`'s quick list).
- A script the app should run must be listed in `webapp\src\registry.js` (its files, options, secrets; and its id in the expected list of `webapp\test\api.test.js`) and keep `--no-prompt --from-date --to-date --out --ref`; never ask anything outside `Asker`
  (the app only sees questions that go through it). A password is read from an environment variable the app sets (Go Digit: `GRID_PASSWORD`) and is never stored.
- `NOTES_SILENCED` / `GRID_NOTES` / `ALIAS_USED` in the shared block feed the report; the standing notes of the web app match by EQUALITY (`unknown_notes`), the scripts' own `STANDING_NOTES` by containment.
- After touching the shared block (it lives in `grid_core/engine.py`): `sync_shared.py grid_core/engine.py`, `check_regressions.py` ALL OK, `tests/run_tests.py --all`, and `npm test --prefix webapp`.
- **The web app and the Django portal are two separate projects** (the user's architecture goal, 29 Oct 2026): own folders, codebases, environments, databases; no shared code, no imports, no copied
  files, no shared settings. The only hand-offs are files a person moves (master exports in, upload CSV out). Any future data exchange is a clean API, built on request as ONE explicit client module
  in the web app plus a key-protected endpoint in the portal - never a shortcut into the other's code or database. `webapp\test\isolation.test.js` enforces it; change it together with any such link.
  **One such API exists since 30 Nov 2026, on the user's request:** the converters (which the app runs) read the make / model master from the portal's key-protected API. Its address and key are in `.env`
  beside the converters (`docs/names-and-masters.md`), not in the app's settings; the app itself still calls nothing, and its name cards still read `master\make_model_master.xlsx`.
- The app never edits a script or the portal; it has its own data folder (`webapp\data`, not under the scripts). Do not point `DATA_DIR` at `output\`.
- **Data leaving the machine** (30 Nov 2026): when a local-only or privacy rule is given or changed, list every channel that carries insurer data - running services and their settings, flows that
  start agents, memory plugins, the assistant session itself - check each, and report what still sends data before calling the rule honoured. The automated parts are checked by
  `tools\preflight\local_only_check.py`; a change to `webapp\.env` applies only after the app restarts.
