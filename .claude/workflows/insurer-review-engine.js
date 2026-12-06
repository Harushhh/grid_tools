export const meta = {
  name: 'insurer-review-engine',
  description: 'Compare an insurer converter output with the user\'s manually verified CSV, find where the conversion logic fell short, fix the script by rules, sync skill and playbook, and verify the result',
  whenToUse: 'Only through a per-insurer flow (<insurer>-review). Read tools/insurer_review/README.md first.',
  phases: [
    { title: 'Intake', detail: 'the two CSVs, and a rebuild of the generated CSV from the grid the tested way' },
    { title: 'Audit', detail: 'diff, clusters of differences, the fate of every flagged note (deterministic tool)' },
    { title: 'Analyse', detail: 'one analyst per cluster: trace to the grid by labels, classify the cause, propose a rule in words' },
    { title: 'Fix', detail: 'one rule at a time: the script, its tests, the code lint' },
    { title: 'Docs', detail: 'the insurer skill, playbook, decision log, lessons' },
    { title: 'Verify', detail: 'accuracy gate, regressions, lints, adversarial review, bounded repair' },
  ],
}

// ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------
// args: { insurer, script?, mode: 'audit' | 'fix' | 'full', verified, generated, inputs: {name: path}, from_date, to_date, ref?, answers?: [..], env?: {GRID_X: v}, set?: {option: value},
//         work_dir?, decisions?: [{cluster, decision: 'apply'|'their_choice'|'document_wins'|'not_in_grid'|'skip', note}], max_clusters?, skip_clusters?: [ids], effort?, products?: [..],
//         allow_rebuild_mismatch?, stamp? }
// audit = read-only: intake, audit, analysis, the decisions a person must make.   fix = apply the analysed rules (needs every decision answered).   full = audit then fix, contradictions listed not applied.
// FIX AFTER AN AUDIT, for free: launch the fix with resumeFromRunId = the audit run's id and the SAME args except mode and decisions (also the same max_clusters, effort, skip_clusters): Intake, Audit and Analyse
// are replayed from the cache (no agent runs again), only Fix / Docs / Verify cost tokens.  Same session only.
// ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------
const A = args || {}
if (!A.insurer) throw new Error('args.insurer is required: call a per-insurer flow such as godigit-review')
if (!A.verified || !A.generated) throw new Error('args.verified and args.generated (the paths of the manually verified CSV and of the generated CSV) are required')
const MODE = A.mode || 'audit'
if (!['audit', 'fix', 'full'].includes(MODE)) throw new Error('args.mode must be audit, fix or full')
const INS = A.insurer
const PY = '.venv/Scripts/python.exe'
const TOOL = PY + ' tools/insurer_review/review_tool.py'
const PROFILE = 'tools/insurer_review/profiles/' + INS + '.json'
const WORK = A.work_dir || ('regression/out/review/' + INS)
const EFFORT = A.effort || 'medium'
const MAXC = A.max_clusters || 8
const DECISIONS = A.decisions || []
const STAMP = A.stamp || 'before-first-edit'

const RULES = [
  'Project D:/harsh/grid_tools (CLAUDE.md applies and is already in your context: do not re-read it; it is a lean index, so before you edit a script read docs/fixing-a-grid.md). Run Python as ' + PY + ' from the project root. Never touch the portal repository, never write under output/, never push, never bless a baseline.',
  'The manually VERIFIED CSV is the user\'s corrected portal export: the TARGET. A difference is explained only by a RULE the grid\'s own words give. NEVER a cell address, row number, column letter, fixed index, or a month in code or documents: places are found by LABELS and by a rule that finds them, so the converter survives a changed layout.',
  'If the verified file contradicts the document (a value that is in no cell or note of the grid, a hand slip), do NOT bend the converter: report it as a decision for the user (the document wins, ask once).',
  'The user\'s RECORDED decisions (the skill\'s "Rules the user has set", the playbook, the decision log of AGENT_CONTEXT.md, lessons_learned.md) are final: NEVER put a question to the user that a recorded decision already answers. Their export is made BEFORE the decisions they take while reviewing it, so a difference that a recorded decision explains is category known_by_decision with needs_decision false - not a contradiction of the document.',
  'First read the insurer profile ' + PROFILE + ' (how to run, where the logic lives, tracing, tests, documents) and the skill sections its read_first lists (the user\'s decisions: do not re-ask them). Then grep only the code you need; do not read whole scripts or sheets.',
  'Be economical: short commands, no exploratory wandering, final text only through the required schema.',
].join('\n')

const PROD = (A.products || []).map((p) => ' --product "' + p + '"').join('')
const INPUTS = Object.entries(A.inputs || {}).map(([k, v]) => ' --input ' + k + '=' + JSON.stringify(v)).join('')
const ENVS = Object.entries(A.env || {}).map(([k, v]) => ' --env ' + k + '=' + v).join('')
const SETS = Object.entries(A.set || {}).map(([k, v]) => ' --set ' + k + '=' + v).join('')
const REBUILD = TOOL + ' rebuild --insurer ' + INS + (A.script ? ' --script ' + A.script : '') + INPUTS + (A.from_date ? ' --from-date ' + A.from_date : '') + (A.to_date ? ' --to-date ' + A.to_date : '')
  + (A.ref ? ' --ref ' + JSON.stringify(A.ref) : '') + (A.answers ? ' --answers ' + JSON.stringify(A.answers.join(',')) : '') + ENVS + SETS + ' --out ' + WORK + '/rebuilt.csv'

const S = (props, required) => ({ type: 'object', properties: props, required })
const STR = { type: 'string' }
const STRS = { type: 'array', items: { type: 'string' } }
const INTAKE = S({ ok: { type: 'boolean' }, script: STR, rebuild_equals_generated: { type: 'boolean' }, problems: STRS, summary: STR, difference_examples: STRS }, ['ok', 'script', 'rebuild_equals_generated', 'problems', 'summary'])
const AUDIT = S({
  summary: S({ generated_rows: { type: 'number' }, verified_rows: { type: 'number' }, identical_rows: { type: 'number' }, same_key_changed_rows: { type: 'number' }, key_edited_pairs: { type: 'number' }, only_generated: { type: 'number' }, only_verified: { type: 'number' }, clusters: { type: 'number' }, flagged_rows: { type: 'number' } }, ['generated_rows', 'verified_rows', 'clusters']),
  clusters: { type: 'array', items: S({ id: STR, kind: STR, column: STR, label: STR, count: { type: 'number' }, ordered_pairs: { type: 'number' }, examples: STRS, decision_hits: STRS }, ['id', 'kind', 'label', 'count']) },
  fate: { type: 'array', items: S({ note: STR, rows: { type: 'number' }, same: { type: 'number' }, changed: { type: 'number' }, key_edited: { type: 'number' }, removed: { type: 'number' } }, ['note', 'rows']) },
  report_dir: STR,
}, ['summary', 'clusters', 'report_dir'])
const ANALYSIS = S({
  cluster: STR,
  category: { type: 'string', enum: ['rule_from_resolved_note', 'note_read_wrongly', 'choice_not_in_grid', 'document_contradicts', 'known_by_decision', 'user_constant', 'not_derivable_from_grid', 'unclear'] },
  cause: STR, rule_in_words: STR, where_in_script: STR, test_idea: STR, generalises: STR, evidence: STRS, needs_decision: { type: 'boolean' }, decision_question: STR, risk: STR,
}, ['cluster', 'category', 'cause', 'rule_in_words', 'where_in_script', 'test_idea', 'generalises', 'needs_decision'])
const FIX = S({ rule: STR, files_changed: STRS, tests_added: STRS, tests_run: { type: 'array', items: S({ command: STR, passed: { type: 'boolean' } }, ['command', 'passed']) }, lint_fails: { type: 'number' }, lint_warns: STRS, backup: STR, summary: STR, cluster_effect: STR }, ['rule', 'files_changed', 'tests_run', 'lint_fails', 'summary'])
const DOCS = S({ files_changed: STRS, commands: STRS, tests_run: { type: 'array', items: S({ command: STR, passed: { type: 'boolean' } }, ['command', 'passed']) }, summary: STR }, ['files_changed', 'tests_run', 'summary'])
const VERIFY = S({ check: STR, ok: { type: 'boolean' }, details: STR, problems: STRS }, ['check', 'ok', 'details', 'problems'])

function intakePrompt() {
  return [RULES, '', 'TASK (intake). Work dir: ' + WORK + ' (create it; nothing outside it and the regression/out tree).',
    '1. ' + TOOL + ' intake --generated ' + JSON.stringify(A.generated) + ' --verified ' + JSON.stringify(A.verified) + PROD,
    '2. Decide which script of the profile made the generated file' + (A.script ? ' (the user said ' + A.script + ')' : ' (look at the product column of both files and the profile\'s product descriptions; say so in the summary)') + '.',
    '3. REBUILD the generated CSV the tested way: ' + REBUILD + (A.script ? '' : '   (add --script <file> when the insurer has two scripts)') + '   (this runs the converter on the user\'s own grid with the profile\'s recipe in a clean environment; the generated file must have been made with the same dates, answers, --ref and GRID_* settings: if you are not sure, say what you assumed).',
    '4. ' + TOOL + ' same --a ' + WORK + '/rebuilt.csv --b ' + JSON.stringify(A.generated),
    'ok = the files are upload files and the rebuild ran; rebuild_equals_generated = the strict equality of step 4. If they differ put up to 3 differing field examples in difference_examples (the cause is usually a different date, --ref, answer or GRID_ setting). Do NOT go on to fix anything.'].join('\n')
}

function auditPrompt() {
  return [RULES, '', 'TASK (audit, read-only). Run exactly: ' + TOOL + ' diff --generated ' + JSON.stringify(A.generated) + ' --verified ' + JSON.stringify(A.verified) + ' --out-dir ' + WORK + '/diff --insurer ' + INS + PROD + ' --limit 40',
    'Then read ' + WORK + '/diff/report.json and return the schema fields: summary (the numbers of its summary), the ' + Math.max(MAXC * 2, 16) + ' biggest clusters (id, kind, column, label, count, ordered_pairs, up to 3 examples as short strings "generated -> verified | product sub_product new_rto_list new_vehicle_makes" built from the example\'s own fields, and up to 3 decision_hits as short strings "file > heading: text" from the cluster\'s decision_hits), the 12 notes of fate with most rows, and report_dir = ' + WORK + '/diff.',
    'COPY every string VERBATIM from report.json (ids, labels, examples, hits): never reword, shorten or "improve" one - the user reads them and the analysts search by them. The tool\'s own text of the report is ' + WORK + '/diff/summary.txt.',
    'Do not interpret the clusters: only measure and report. A cluster with ordered_pairs > 0 contains pairs matched only by file order: say so at the end of its label.'].join('\n')
}

function analysePrompt(c, audit, intake) {
  return [RULES, '', 'TASK (analyse ONE cluster; read-only except throw-away files under ' + WORK + '/trace). Script: ' + intake.script + '. Grid inputs: ' + JSON.stringify(A.inputs || {}) + '.',
    'CLUSTER ' + c.id + ' (' + c.kind + ', column ' + (c.column || 'none') + ', ' + c.count + ' rows): ' + c.label + '. Examples: ' + JSON.stringify(c.examples || []) + '. All its rows (with the lines of both files): ' + WORK + '/diff/diff_rows.csv (filter the column cluster == ' + c.id + '). The authoritative record of the cluster (label, examples, decision_hits) is its entry in ' + WORK + '/diff/report.json: if it differs from the text above, trust the file.',
    'RECORDED DECISIONS the tool found for the texts of this cluster (the insurer skill, playbook, decision log, lessons - a hint to READ, not a verdict): ' + JSON.stringify(c.decision_hits || []),
    'Flagged-note fate of the whole file (what the user did to each flagged note): ' + JSON.stringify((audit.fate || []).slice(0, 12)),
    'DO: (0) FIRST find out whether a recorded decision of the user already settles this exact difference: read the hits above and the skill\'s "Rules the user has set" (grep it for the words of the cluster). The verified file may PRE-DATE the decision (compare the decision\'s date with the month of the verified file); if the decision produces exactly what the generated rows show, the category is known_by_decision, needs_decision is false, evidence names the decision\'s place (file and heading) - and you do NOT ask the user again.',
    '(1) take 2-3 of the cluster\'s rows, trace each to its GRID row with the profile\'s tracing hint (a throw-away tracer in ' + WORK + '/trace; the grid is read by LABELS, never by address); (2) read that row\'s text and the notes beside it; (3) classify the cause: rule_from_resolved_note (a note the script flagged and the user resolved), note_read_wrongly, choice_not_in_grid (their group / working column / name: use it only if it is in the master, else a decision), document_contradicts (the verified value is in no cell or note AND no recorded decision of the user explains it), known_by_decision (the skill, playbook or decision log already records it), user_constant (a column the user always sets), not_derivable_from_grid, unclear;',
    '(4) propose the RULE in words, built from the WORDS of the note or header (patterns that use up what they understand; leftover words or numbers stay flagged), never from this month\'s rows; say where it goes (a symbol of the profile\'s where_logic_lives) and the test that would prove it; say how it generalises to another month\'s wording.',
    'needs_decision = true for document_contradicts, choice_not_in_grid not in the master, not_derivable_from_grid, unclear, and anything the user\'s recorded decisions do not already settle; then put the ONE question in decision_question. Return the schema.'].join('\n')
}

function fixPrompt(a, i) {
  return [RULES, '', 'TASK (fix rule ' + (i + 1) + ': cluster ' + a.cluster + '). ONE rule only; earlier rules of this run are already in the script.',
    'RULE: ' + a.rule_in_words + '  | WHERE: ' + a.where_in_script + '  | CAUSE: ' + a.cause + '  | TEST IDEA: ' + a.test_idea + '  | GENERALISES: ' + a.generalises,
    'STEPS: (1) first time in this run only: copy the script to backups/<name>.<yyyymmdd-hhmm>.' + STAMP + '.py (name the backup in the result); (2) make the SMALLEST edit in the function the profile names; label- and rule-driven, no address / row number / fixed index / month; prefer a pattern that uses up the words it understands; a note that cannot be turned into logic is flagged, not guessed; if the shared block must change, edit it ONCE, in grid_core/engine.py (every converter installs it; nothing to sync);',
    '(3) add a test for the rule in the insurer\'s test file that FAILS without the change (prove it: revert the edit in your head or run it before the edit) and passes with it; assert a selection is not empty before asserting something about it; (4) run the insurer\'s tests from the profile (checks_after_fix) - all must pass (except cases the profile\'s notes say are red before any change); (5) ' + TOOL + ' lint-code --file ' + (A.script || '<the script>') + ' --base <the backup>: fix every FAIL, list the WARNs; (6) rebuild: ' + REBUILD.replace(WORK + '/rebuilt.csv', WORK + '/after_' + (i + 1) + '.csv') + ' and diff it against the verified file: ' + TOOL + ' diff --generated ' + WORK + '/after_' + (i + 1) + '.csv --verified ' + JSON.stringify(A.verified) + ' ; say how the cluster ' + a.cluster + ' changed (cluster_effect).',
    'Return the schema.'].join('\n')
}

function docsPrompt(applied, accepted) {
  return [RULES, '', 'TASK (sync documentation and skill). Rules applied in this run: ' + JSON.stringify(applied.map((f) => f.rule)) + '. Differences left as the user\'s choice / the document\'s / not in the grid: ' + JSON.stringify(accepted.map((d) => ({ cluster: d.cluster, why: d.decision, note: d.note || '' }))),
    'Update, in this order, exactly what the profile\'s doc_targets say: (1) the insurer skill through learn.py skill (status / rules / traps / open as true) - a rule or decision the user gave goes into the skill AND the decision log; (2) the playbook <INSURER>_GRID.md (keep its sections true); (3) AGENT_CONTEXT.md through learn.py note (pattern / failure / decision / open) and the insurer\'s playbook section; (4) lessons_learned.md through learn.py lesson; (5) the script\'s entry in the Current-state reference section of the insurer\'s .md if a number or rule changed (CLAUDE.md is a lean index: add no detail to it).',
    'Documents are rule-based: no cell address, row number, column letter or code index (learn.py refuses them). Do not repeat the converter\'s numbers of one month. Then run ' + PY + ' .claude/skills/grid-converter/scripts/cellref_lint.py, tests/skills_tests.py and tests/insurer_docs_tests.py: all must pass. Return the schema.'].join('\n')
}

function verifyPrompts(applied, accepted) {
  const acc = WORK + '/accepted.json'
  return [
    { check: 'accuracy gate', prompt: [RULES, '', 'TASK (verify, accuracy). Write ' + acc + ' as a JSON list from these accepted differences: ' + JSON.stringify(accepted.map((d) => ({ id: d.cluster, why: d.decision, note: d.note || '' }))) + ' (use only why values their_choice, document_wins, not_in_grid, other; map skip -> other).',
      'Rebuild with the fixed script: ' + REBUILD.replace(WORK + '/rebuilt.csv', WORK + '/final.csv') + ' then run ' + TOOL + ' after --rebuilt ' + WORK + '/final.csv --verified ' + JSON.stringify(A.verified) + ' --accepted ' + acc + ' --out-dir ' + WORK + '/final_diff' + PROD + '. ok = exit code 0 (every difference left is an accepted one); put every UNEXPLAINED cluster (id, count, label) in problems.',
      'Also spot-check 5 rates of the rebuilt file straight from the grid with openpyxl, picking each cell BY LABELS (the row\'s label and the column\'s header chain, searched in the sheet), never by address; report them in details.'].join('\n') },
    { check: 'regressions and tests', prompt: [RULES, '', 'TASK (verify, regressions). Run every command of the profile\'s checks_after_fix that is a test or a check_regressions --only for this insurer, then ' + PY + ' check_regressions.py once (the whole set). A case that is red BEFORE any change (the profile notes name such cases) is not a failure of this run: prove it by building the committed script (git show HEAD:<script>) on the same case and comparing bytes with the edited script. Every other case must be byte-identical to its baseline, or its change must be the intended effect of a rule of this run (then say which and why; never bless).',
      'ok = no unexplained red; problems = every red with its cause.'].join('\n') },
    { check: 'lints', prompt: [RULES, '', 'TASK (verify, lints). Run ' + TOOL + ' lint-code --file <each changed script> --base <its backup in backups/> and ' + TOOL + ' lint-docs. ok = 0 FAIL and the docs lint clean; list every WARN with a one-line judgement (a month or fixed index in a RULE is a defect to fix, a legitimate index into an already-found structure is not).'].join('\n') },
    { check: 'adversarial review', prompt: [RULES, '', 'TASK (verify, adversarial). You are a skeptic reviewing this run\'s change: read the diff of the changed scripts against their backups and the new tests. Try to REFUTE each rule: (a) is it hardcoded to this month\'s rows, numbers, names or a layout position? (b) does it generalise to a reworded note or another month\'s grid - run it on the insurer\'s older regression grid if the profile names one? (c) could it change rows the user did NOT edit? (d) would its test fail without the change (mutation check: revert the edit, run the test, restore)? (e) does it contradict a recorded user decision in the skill or playbook?',
      'Default to ok=false if you cannot show each rule is rule-based, general and tested. List each defect in problems.'].join('\n') },
  ]
}

// ------------------------------------------------------------------ Intake
phase('Intake')
const intake = await agent(intakePrompt(), { label: 'intake', phase: 'Intake', schema: INTAKE, effort: 'low' })
if (!intake || !intake.ok) return { stage: 'intake', ok: false, message: 'the two files or the rebuild could not be used', intake }
if (!intake.rebuild_equals_generated && !A.allow_rebuild_mismatch) {
  return { stage: 'intake', ok: false, message: 'STOPPED - the generated CSV is not what the script gives now from this grid with these options (dates, answers, --ref, GRID_ settings). Until it is, the audit would compare against a guess. Give the options the file was made with, or set allow_rebuild_mismatch.', intake }
}

// ------------------------------------------------------------------ Audit
phase('Audit')
const audit = await agent(auditPrompt(), { label: 'audit', phase: 'Audit', schema: AUDIT, effort: 'low' })
if (!audit) return { stage: 'audit', ok: false, message: 'the audit produced no result', intake }
if (!audit.clusters.length) return { stage: 'audit', ok: true, message: 'the generated CSV already equals the verified CSV in every compared column: nothing to correct', intake, audit }

// ------------------------------------------------------------------ Analyse (three at a time: the user\'s allowance, not the machine, is the limit)
phase('Analyse')
const todo = audit.clusters.filter((c) => !(A.skip_clusters || []).includes(c.id)).slice(0, MAXC)
if (audit.clusters.length > todo.length) log('NOT analysed in this run: ' + (audit.clusters.length - todo.length) + ' smaller clusters (raise max_clusters, or skip the ones already explained)')
const analyses = []
for (let i = 0; i < todo.length; i += 3) {
  const batch = await parallel(todo.slice(i, i + 3).map((c) => () => agent(analysePrompt(c, audit, intake), { label: 'analyse:' + c.id, phase: 'Analyse', schema: ANALYSIS, effort: EFFORT })))
  analyses.push(...batch.filter(Boolean))
}
// a RECORDED decision is never put to the user again, whatever the analyst says (the user's standing rule: "Rules the user has set (do not re-ask)")
const FINAL_CATEGORIES = ['known_by_decision', 'user_constant']
const FIXABLE_CATEGORIES = ['rule_from_resolved_note', 'note_read_wrongly', 'choice_not_in_grid']      // the causes a rule of the converter can remove (the others are the user's decisions or not in the grid)
for (const a of analyses) {
  if (a.needs_decision && FINAL_CATEGORIES.includes(a.category)) {
    log('cluster ' + a.cluster + ' is ' + a.category + ' (a decision the user has already given): it is not asked again')
    a.needs_decision = false
  }
}
const decided = Object.fromEntries(DECISIONS.map((d) => [d.cluster, d]))
const needs = analyses.filter((a) => a.needs_decision && !decided[a.cluster])
const base = { intake: { script: intake.script, summary: intake.summary }, audit, analyses, decisions_needed: needs.map((a) => ({ cluster: a.cluster, category: a.category, question: a.decision_question, cause: a.cause })), not_analysed: audit.clusters.length - todo.length }
const fixable = analyses.filter((a) => !a.needs_decision && FIXABLE_CATEGORIES.includes(a.category))
const leftOver = base.not_analysed ? '; ' + base.not_analysed + ' smaller cluster(s) were NOT analysed (raise max_clusters or skip the explained ones)' : ''
if (MODE === 'audit') {
  const message = needs.length ? needs.length + ' decision(s) are needed from the user before the fix'
    : fixable.length ? 'no decision needed: ' + fixable.length + ' rule(s) can be applied - run the flow again with mode "fix" (resumeFromRunId of this run: the analysis is replayed from the cache)'
    : 'no decision needed and nothing to fix among the analysed clusters: what is left is known by a decision of the user, their constant, or not in the grid'
  return { stage: 'audit', ok: true, message: message + leftOver, ...base }
}
if (MODE === 'fix' && needs.length) return { stage: 'decide', ok: false, message: 'STOPPED - ' + needs.length + ' cluster(s) still need the user\'s decision (answer them in args.decisions)', ...base }

// ------------------------------------------------------------------ Fix (one rule at a time: they edit the same script)
phase('Fix')
const approve = (a) => {
  const d = decided[a.cluster]
  if (d) return d.decision === 'apply'
  return !a.needs_decision && FIXABLE_CATEGORIES.includes(a.category)
}
const rules = analyses.filter(approve)
const accepted = analyses.filter((a) => !approve(a)).map((a) => ({ cluster: a.cluster, decision: (decided[a.cluster] && decided[a.cluster].decision !== 'apply' ? decided[a.cluster].decision : a.category === 'known_by_decision' || a.category === 'user_constant' ? 'their_choice' : a.category === 'document_contradicts' ? 'document_wins' : 'not_in_grid'), note: (decided[a.cluster] && decided[a.cluster].note) || a.cause }))
const applied = []
for (let i = 0; i < rules.length; i++) {
  const r = await agent(fixPrompt(rules[i], i), { label: 'fix:' + rules[i].cluster, phase: 'Fix', schema: FIX, effort: EFFORT })
  if (!r) { log('fix of cluster ' + rules[i].cluster + ' produced no result'); continue }
  applied.push(r)
  if (r.lint_fails > 0 || (r.tests_run || []).some((t) => !t.passed)) { log('STOP after rule ' + (i + 1) + ': a test or the code lint failed - see the result'); break }
}

// ------------------------------------------------------------------ Docs
phase('Docs')
const docs = applied.length || accepted.length ? await agent(docsPrompt(applied, accepted), { label: 'docs', phase: 'Docs', schema: DOCS, effort: EFFORT }) : null

// ------------------------------------------------------------------ Verify (+ at most two repair rounds)
phase('Verify')
let verdicts = []
for (let round = 0; round < 3; round++) {
  const checks = verifyPrompts(applied, accepted)
  verdicts = (await parallel(checks.map((c) => () => agent(c.prompt, { label: 'verify:' + c.check, phase: 'Verify', schema: VERIFY, effort: c.check === 'adversarial review' ? 'high' : 'low' })))).filter(Boolean)
  const bad = verdicts.filter((v) => !v.ok)
  if (!bad.length || round === 2) break
  log('verification round ' + (round + 1) + ': ' + bad.map((v) => v.check).join(', ') + ' failed - one repair round')
  const repair = await agent([RULES, '', 'TASK (repair). These checks of this run failed: ' + JSON.stringify(bad) + '. Fix the CAUSE in the script / tests / documents the way the rules above require (smallest edit, rule-based, no address or month, tests, backup already exists), re-run the insurer\'s tests, and say what you changed. Do not weaken a test or a lint and never bless.'].join('\n'), { label: 'repair' + (round + 1), phase: 'Verify', schema: FIX, effort: EFFORT })
  if (repair) applied.push(repair)
}
const ok = verdicts.length > 0 && verdicts.every((v) => v.ok)
return { stage: 'done', ok, mode: MODE, message: ok ? 'the converter reproduces the verified CSV except the accepted differences; documents synced; all checks passed' : 'NOT finished: a verification failed - see verdicts', ...base, applied, accepted, docs, verdicts }
