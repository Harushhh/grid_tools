/** Auto-apply (ADVISOR_AUTO_APPLY): what may be answered without a person, and what never may. Local stand-ins only: no live service is called. */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import test from 'node:test';
import { createAdvisor } from '../src/advisor.js';
import { autoAnswer } from '../src/autopilot.js';
import { autoThreshold, config as base } from '../src/config.js';
import { getScript } from '../src/registry.js';
import { newJob, runJob, setup, tempDir } from './helpers.js';
import { boot, client } from './http.js';

const pythonThere = !path.isAbsolute(base.python) || fs.existsSync(base.python);
const noPython = { skip: !pythonThere && 'no Python here' };

/** A stand-in for an OpenAI-compatible service: decide(card text) is the model's JSON answer. */
async function model(t, decide) {
  const asked = [];
  const server = http.createServer((req, res) => {
    let body = '';
    req.on('data', (d) => { body += d; });
    req.on('end', () => {
      const [system, user] = JSON.parse(body).messages.map((m) => m.content);
      asked.push({ system, user });
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify({ choices: [{ message: { content: JSON.stringify(decide(user)) } }], usage: { total_tokens: 10 } }));
    });
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise((resolve) => server.close(resolve)));
  return { asked, advisor: createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: `http://127.0.0.1:${server.address().port}` }) };
}
/** A model that picks the first option, the first name, or "ignore" - as sure as it is told to be. */
const sure = (confidence) => (prompt) => {
  if (prompt.includes('\nOptions:\n')) return { pick: 1, reason: 'the dated sheet', confidence };
  const name = /\n1\. (\S+)/.exec(prompt);
  return name ? { to: name[1], reason: 'the same make', confidence } : { action: 'ignore', reason: 'a disclaimer', confidence };
};

const QUESTION = {
  id: 'q1', fp: 'fp1', status: 'pending', kind: 'choose', multi: false, blank_ok: false, short: 'sheet', problem: 'two sheets could be this month\'s grid',
  question: 'Which sheet is this month\'s?', options: [{ n: 1, label: 'GRID NOV' }, { n: 2, label: 'GRID OCT' }, { n: 3, label: 'Stop' }],
};
const NOTE = 'This circular is confidential and is not to be shared.';
// the note of the screenshot the feature was asked with: a model called it harmless
const RULE_NOTE = '1. Tata and Ashok Leyland models 3718 and 3723 are allowed. The applicable grid for 20T to 40T (Tata & Ashok Leyland) vehicles will be applied (Only Allowed cluster BR, JH, OD, JK, HP rest are not allowed cluster.)';

/** The stand-in converter: it asks spec.json's questions, then reports the names it got no mapping for and the notes it was not told to leave. */
const CONVERTER = `import json, os, sys
spec = json.load(open(os.path.join(os.path.dirname(__file__), "spec.json")))
read = lambda name: json.load(open(os.environ[name], encoding="utf8"))
answers = read("GRID_ANSWERS_FILE")["answers"]
for q in spec["questions"]:
    if not any(a["id"] == q["id"] and a.get("pick") not in q.get("refuse", []) for a in answers):
        json.dump({"questions": [q]}, open(os.environ["GRID_QUESTIONS_FILE"], "w"))
        sys.exit(1)
out = sys.argv[sys.argv.index("--out") + 1]
os.makedirs(os.path.dirname(out), exist_ok=True)
open(out, "w").write("a\\n1\\n")
aliases, standing = read("GRID_ALIASES_FILE")["makes"], read("GRID_STANDING_NOTES_FILE")
report = dict(csv=os.path.basename(out), review="", rows=1, flagged=0, answers=answers, standing=standing,
    sheets={"Make groups to create": [dict(group_needed=n, rows_flagged=5, suggestions=n.lower().replace("_", "-")) for n in spec["names"] if n not in aliases]},
    aliases_used=[dict(kind="makes", name=n, written=t, rows=5) for n, t in aliases.items()],
    notes=[dict(note=n, grid_note=n, rows_flagged=7) for n in spec["notes"] if n not in standing],
    notes_silenced=[n for n in spec["notes"] if n in standing])
json.dump(report, open(os.environ["GRID_REPORT_FILE"], "w"))
`;

function autoJob(advisor, { questions = [], names = [], notes = [], ...over } = {}) {
  const tools = tempDir('tools-');
  const spec = (value) => fs.writeFileSync(path.join(tools, 'spec.json'), JSON.stringify(value));
  spec({ questions, names, notes });
  fs.writeFileSync(path.join(tools, 'liberty_grid_to_config.py'), CONVERTER);
  const env = setup({ gridTools: tools, advisor, advisorAutoApply: true, advisorAutoThreshold: 0.9, ...over });
  const master = new Set(names.map((n) => n.toLowerCase().replace(/_/g, '-')));          // the same name, spelled the master's way
  env.agent.masters = { ensure: async () => env.agent.masters, search: () => [], has: (kind, n) => master.has(n), set: () => master, loaded: () => true };
  const grid = path.join(tools, 'grid.xlsx');
  fs.writeFileSync(grid, 'not read by the stand-in converter');
  return { env, spec, id: newJob(env, 'liberty', grid, { fromDate: '01/10/2026', toDate: '31/03/2030', options: {} }) };
}
const rules = (env) => env.db.prepare('SELECT COUNT(*) AS n FROM rules').get().n;

test('off by default: confident suggestions stay open and nothing runs again', noPython, async (t) => {
  assert.equal(base.advisorAutoApply, false);
  const api = await model(t, sure(0.99));
  for (const [what, status] of [[{ questions: [QUESTION] }, 'needs_input'], [{ names: ['TATA_ACE'], notes: [NOTE] }, 'review']]) {
    const { env, id } = autoJob(api.advisor, { ...what, advisorAutoApply: false });
    const job = await runJob(env, id);
    assert.deepEqual([job.status, job.run_count], [status, 1], job.error);
    assert.ok(env.store.cards(id).every((c) => c.status === 'open' && c.suggestion.confidence === 0.99));
    assert.equal(rules(env), 0);
  }
});

test('on: a question, a name and an administrative note are answered for this job only, and the converter runs again by itself', noPython, async (t) => {
  const api = await model(t, sure(0.95));
  const { env, id, spec } = autoJob(api.advisor, { questions: [QUESTION], names: ['TATA_ACE'], notes: [NOTE] });
  let job = await runJob(env, id);
  assert.deepEqual([job.status, job.run_count], ['done', 3], job.error);
  const cards = env.store.cards(id);
  assert.deepEqual(cards.map((c) => [c.type, c.status, c.rule_id, c.payload.autoSource, c.suggestion.autoApplied]),
    ['question', 'alias', 'note'].map((type) => [type, 'auto', null, 'advisor', true]));
  assert.deepEqual(cards.map((c) => c.answer), [
    { pick: [1], labels: ['GRID NOV'], source: 'advisor' }, { to: 'tata-ace', source: 'advisor' }, { action: 'ignore', explanation: 'a disclaimer', source: 'advisor' },
  ]);
  assert.deepEqual(job.report.answers, [{ id: 'q1', pick: [1] }]);
  assert.deepEqual(job.report.aliases_used.map((a) => a.written), ['tata-ace']);
  assert.deepEqual(job.report.standing, [NOTE]);
  assert.equal(rules(env), 0, 'nothing is remembered');
  assert.deepEqual(env.memory.resolved('liberty'), []);
  assert.equal(env.store.events(id).filter((e) => e.kind === 'advisor' && /^AI auto-applied ".+" \(confidence 95%\): /.test(e.text)).length, 3);

  // taken back: the person decides, and none of them is ever auto-applied again - not even after it was absent from a report
  for (const c of cards) env.agent.reopen(id, c.id);
  assert.deepEqual(env.agent.standingList(getScript('liberty'), env.store.cards(id)), []);
  job = await runJob(env, id);
  assert.equal(job.status, 'needs_input', 'the converter asks its question again');
  env.agent.answer(id, cards[0].id, { pick: [1], remember: false });
  await env.agent.idle();
  spec({ questions: [QUESTION], names: [], notes: [] });
  await runJob(env, id);
  spec({ questions: [QUESTION], names: ['TATA_ACE'], notes: [NOTE] });
  job = await runJob(env, id);
  assert.equal(job.status, 'review', job.error);
  assert.deepEqual([job.report.standing, job.report.aliases_used], [[], []]);
  assert.deepEqual(env.store.cards(id).slice(1).map((c) => [c.id, c.status, c.payload.noAuto, c.payload.autoSource, c.suggestion.autoApplied]),
    cards.slice(1).map((c) => [c.id, 'open', true, undefined, false]));
  assert.equal(api.asked.length, 3, 'the advisor was asked once about each card');
});

test('an answer the converter refuses is never auto-applied again; the last round never auto-applies', noPython, async (t) => {
  const api = await model(t, sure(1));
  const refused = autoJob(api.advisor, { questions: [{ ...QUESTION, refuse: [[1]] }] });
  let job = await runJob(refused.env, refused.id);
  assert.deepEqual([job.status, job.run_count], ['needs_input', 2], job.error);
  const [card] = refused.env.store.cards(refused.id);
  assert.deepEqual([card.status, card.answer, card.payload.invalid, card.payload.noAuto, card.suggestion.autoApplied], ['open', null, true, true, false]);
  assert.equal(api.asked.length, 1);
  const last = autoJob(api.advisor, { questions: [QUESTION], maxLoops: 1 });
  job = await runJob(last.env, last.id);
  assert.equal(job.status, 'needs_input', job.error);
  assert.equal(last.env.store.cards(last.id)[0].status, 'open');
});

test('on, a rule note the model is sure about stays flagged', noPython, async (t) => {
  const api = await model(t, sure(1));
  const { env, id } = autoJob(api.advisor, { notes: [RULE_NOTE] });
  const job = await runJob(env, id);
  assert.deepEqual([job.status, job.run_count], ['review', 1], job.error);
  const [card] = env.store.cards(id);
  assert.deepEqual([card.status, card.suggestion.action, card.suggestion.confidence], ['open', 'ignore', 1]);
});

// ------------------------------------------------------------------ the limits, card by card
const LIMITS = { threshold: 0.9, masters: { has: (kind, n) => n !== 'GONE' } };
const answers = (type, payload, suggestion, over = {}) => autoAnswer({ type, status: 'open', payload, suggestion: { source: 'advisor', confidence: 1, reason: 'r', ...suggestion }, ...over }, LIMITS);
const asks = (labels, question = 'Which sheet is this month\'s?') => ({ ...QUESTION, question, options: labels.map((label, i) => ({ n: i + 1, label })) });
const picks = (n) => ({ answer: { pick: [n] } });

test('confidence, status and who suggested: all must hold', () => {
  const q = asks(['GRID NOV', 'GRID OCT']);
  assert.deepEqual(answers('question', q, picks(2)), { pick: [2], labels: ['GRID OCT'], source: 'advisor' });
  assert.ok(answers('question', q, { ...picks(1), confidence: 0.9 }));
  for (const bad of [{ confidence: 0.89 }, { confidence: 0 }, { confidence: undefined }, { source: 'memory' }]) assert.equal(answers('question', q, { ...picks(1), ...bad }), null);
  assert.equal(answers('question', { ...q, noAuto: true }, picks(1)), null);
  assert.equal(answers('question', { ...q, invalid: true }, picks(1)), null);
  assert.equal(answers('question', q, picks(1), { status: 'answered' }), null);
  assert.equal(autoAnswer({ type: 'question', status: 'open', payload: q, suggestion: { source: 'advisor', confidence: 0.5, ...picks(1) } }, { threshold: 0.1 }), null, 'never below 0.8');
});

test('a question is never answered by stopping, leaving data out, or choosing numbers', () => {
  const out = ['Stop', 'Stop so I can look at the grid', 'Leave these rows out of the upload', 'Leave this sheet out', 'Ignore them (notes, or another table)', 'Write the file without it', 'None - I will fix the grid', 'Cancel', 'Skip this sheet'];
  for (const label of out) assert.equal(answers('question', asks(['GRID NOV', label]), picks(2)), null, label);
  const numbers = [
    asks(['No reduction - the grid as printed', 'Stop'], 'Which premium slab is your business in?'), asks(['Use column H', 'Use column J']),
    asks(['Write 0', 'Keep']), asks(['Use the first (row 12)', 'Use the second (row 40)']), asks(['Use last month\'s list: HERO, HONDA', 'Stop']), asks(['Yes', 'No'], 'Is 27.5% the payout here?'),
  ];
  for (const q of numbers) assert.equal(answers('question', q, picks(1)), null, `${q.question} / ${q.options[0].label}`);
  assert.equal(answers('question', { ...asks(['a', 'b']), multi: true }, picks(1)), null);
  assert.equal(answers('question', { ...asks(['a', 'b']), kind: 'text', options: [] }, picks(1)), null);
  assert.equal(answers('question', asks(['a', 'b']), { answer: { pick: [1, 2] } }), null);
  assert.equal(answers('question', asks(['a', 'b']), picks(3)), null);
});

test('a name is never swapped for a lookalike: a word more or less, another order, another sign or decimal stays open', () => {
  const lookalikes = [
    ['SBI_Below_3.5T_GCV4W_MAKES_EX_TATA_SUPRO', 'SBI_Below_3.5T_GCV4W_MAKES_EX_TATA'],     // 28 Nov 2026: applied by itself at 95%, undoing a converter rule
    ['TATA ACE', 'TATA_ACE_GOLD'], ['ROM_>40T', 'ROM_<40T'], ['TATA_3.5T', 'TATA_35T'], ['TATA_MAHINDRA', 'MAHINDRA_TATA'], ['AP_&_TS', 'AP_TS'],
  ];
  for (const [name, to] of lookalikes) assert.equal(answers('alias', { kind: 'makes', name, closest: [to] }, { to }), null, `${name} -> ${to}`);
  for (const [name, to] of [['SBI_Below_3.5T_GCV4W', 'sbi below 3.5t gcv_4w'], ['GO-DIGIT_OCT26_HCV', 'Go_Digit OCT26 HCV']]) {
    assert.deepEqual(answers('alias', { kind: 'makes', name, closest: [to] }, { to }), { to, source: 'advisor' }, `${name} -> ${to}`);
  }
});

test('a lookalike applied by itself before is not applied again: the next run asks', noPython, async () => {
  const { env, id } = autoJob(null, { names: ['TATA_ACE'], advisorAutoApply: false });
  env.agent.masters.has = (kind, n) => n === 'TATA_ACE_GOLD';
  env.store.addCard(id, { type: 'alias', key: 'makes:tata_ace', payload: { kind: 'makes', name: 'TATA_ACE', rows: 5, hint: '', closest: ['TATA_ACE_GOLD'] }, status: 'auto', answer: { to: 'TATA_ACE_GOLD', source: 'advisor' } });
  const job = await runJob(env, id);
  assert.deepEqual([job.status, job.report.aliases_used], ['review', []], job.error);
  const [card] = env.store.cards(id);
  assert.deepEqual([card.status, card.answer, card.payload.noAuto], ['open', null, true]);
  assert.ok(env.store.events(id).some((e) => /not applied any more/.test(e.text)));
});

test('a name is only mapped to one of the closest names that is in the master and is spelled the same', () => {
  const p = { kind: 'makes', name: 'TATA ACE 1.5T', closest: ['TATA_ACE_1.5T', 'TATA_ACE_2T'] };
  assert.deepEqual(answers('alias', p, { to: 'TATA_ACE_1.5T' }), { to: 'TATA_ACE_1.5T', source: 'advisor' });
  assert.equal(answers('alias', p, { to: 'TATA_ACE_2T' }), null, 'other numbers');
  assert.equal(answers('alias', p, { to: 'TATA_ACE' }), null, 'not one of the closest');
  assert.equal(answers('alias', { kind: 'makes', name: 'ACE', closest: ['GONE'] }, { to: 'GONE' }), null, 'no longer in the master');
  assert.equal(answers('alias', { ...p, noAuto: true }, { to: 'TATA_ACE_1.5T' }), null);
});

test('only a plainly administrative, silenceable note is ever ignored; rules about money, vehicles, places or permission never are', () => {
  const note = (text, over = {}) => ({ text: `grid note: ${text}`, gridNote: text, silenceable: true, rows: 1, ...over });
  const ignore = { action: 'ignore' };
  const harmless = [NOTE, 'Please contact your relationship manager for any clarification.', 'Kindly submit KYC documents and a PAN card copy with every proposal.', '1. Terms are subject to change without prior notice.'];
  for (const text of harmless) assert.deepEqual(answers('note', note(text), ignore), { action: 'ignore', explanation: 'r', source: 'advisor' }, text);
  const rule = [
    RULE_NOTE, 'Declined RTOs are listed in the annexure.', 'No payout on school buses.', 'Additional discount is not allowed.', 'Premium slab applies.', 'Block all new business.',
    'Contact the branch before accepting vehicles older than ten years.', 'Documents: payout is released only after submission.', 'Contact us for CC above 1500.',
    'Documents are needed for proposals from MH and GJ.', 'Please share documents for every 3W proposal.', 'Rates are subject to change without notice.', 'Hero and Honda proposals: contact the branch.',
    'Few RTOs are declined, please contact the branch.', `${'Please contact your relationship manager. '.repeat(8)}`, 'Hazardous goods: documents required.', 'Grid for Tractor will be shared separately.',
  ];
  for (const text of rule) assert.equal(answers('note', note(text), ignore), null, text);
  assert.equal(answers('note', note(NOTE), { action: 'explain' }), null);
  assert.equal(answers('note', note(NOTE), { action: 'leave' }), null);
  assert.equal(answers('note', note(NOTE, { silenceable: false }), ignore), null);
  assert.equal(answers('note', note(NOTE, { text: 'No payout: see the circular' }), ignore), null, 'the flag text counts too');
  assert.equal(answers('note', note(NOTE, { noAuto: true }), ignore), null);
});

test('the page never offers "No action needed" for a note that fails the limits, also on cards made earlier; other suggestions stay', async (t) => {
  const app = await boot();
  t.after(() => app.close());
  const call = client(app.url);
  await call.signIn();
  const id = app.store.createJob({ script: 'sbi', params: { fromDate: '01/10/2026', toDate: '31/03/2030', options: {} } });
  const card = (key, text, action, silenceable = true) => app.store.addCard(id, {
    type: 'note', key, payload: { text, gridNote: silenceable ? text : null, silenceable, rows: 1 }, status: 'open', suggestion: { action, reason: 'r', confidence: 1, source: 'advisor' },
  });
  card('rule', RULE_NOTE, 'ignore');
  card('not silenceable', NOTE, 'ignore', false);
  card('administrative', NOTE, 'ignore');
  card('explain', RULE_NOTE, 'explain');
  card('leave', RULE_NOTE, 'leave');
  const view = (await call('GET', `/api/jobs/${id}`)).data;
  assert.deepEqual(view.cards.map((c) => c.suggestion?.action ?? null), [null, null, 'ignore', 'explain', 'leave']);
});

test('the threshold is 0.9 unless set and never below 0.8; a reply\'s confidence counts only as a number from 0 to 1', async (t) => {
  assert.deepEqual([undefined, '', '0.95', '0.1', '2', 'abc', '0,95'].map((v) => autoThreshold(v)), [0.9, 0.9, 0.95, 0.8, 1, 0.9, 0.9]);
  const given = [0.95, 1, 0, '0.95', 1.5, -0.1, null, undefined];
  let n = 0;
  const api = await model(t, () => ({ action: 'leave', confidence: given[n++] }));
  const got = [];
  for (let i = 0; i < given.length; i += 1) got.push((await api.advisor.suggest({ type: 'note', payload: { text: 'a note' } })).confidence);
  assert.deepEqual(got, [0.95, 1, 0, 0, 0, 0, 0, 0]);
  await api.advisor.suggest({ type: 'alias', payload: { kind: 'makes', name: 'X', closest: ['Y'] } });
  await api.advisor.suggest({ type: 'question', payload: QUESTION });
  for (const { system } of [api.asked[0], ...api.asked.slice(-2)]) assert.match(system, /"confidence" from 0\.0 to 1\.0.*0\.9 or more only.*"confidence": <number>/);
});
