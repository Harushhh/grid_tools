/** The approval queue's door (batch_approval.js): its routes, the registry rules as the app's memory reads them, and one real job that applies such a rule. */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { registryRules } from '../src/batch_approval.js';
import { config, GRID_TOOLS } from '../src/config.js';
import { openDb } from '../src/db.js';
import { Memory } from '../src/memory.js';
import { getScript } from '../src/registry.js';
import { CAN_RUN, INPUTS, newJob, runJob, sha256, tempDir } from './helpers.js';
import { boot, client } from './http.js';

process.env.GRID_EMBED_MODEL = 'off';      // the search routes answer with word search: no model is started here

const NOTE = 'Hazardous goods need approval';
const OPEN = 'Payout varies after 12 yrs of age';
const REAL_REGISTRY = path.join(GRID_TOOLS, 'registry', 'rules_registry.json');

// the registry is built by its own code, so its ids and checks are the real ones
const SEED = `
import sys
sys.path.insert(0, sys.argv[1])
from registry import registry
reg = registry.Registry.load(sys.argv[2], missing_ok=True)
yes = {"by": "user", "on": "2026-12-07"}
def add(ns, section, data, store, ref, script, **kw):
    kw.setdefault("approved", yes)
    reg.add(ns, section, data, source={"store": store, "ref": ref, "legacy_kind": ""}, script=script, created="2026-12-07", **kw)
add("shriram", "standing_notes", {"action": "ignore", "text": "${NOTE}"}, "manual", "t#1", "shriram_broker")
add("sbi", "aliases", {"action": "map", "name_kind": "rto", "from": "OLD NAME", "to": "NEW GROUP"}, "manual", "t#2", None)
add("sbi", "standing_notes", {"action": "ignore", "text": "Imported from the app itself"}, "webapp_memory", "rules:9", "sbi")
add("sbi", "standing_notes", {"action": "standing_reason", "text": "Rates exclude GST on every card", "reason": "not yet reviewed (imported)"}, "preflight", "t#gst", "sbi",
    approved=None, status="unreviewed")
reg.save(sys.argv[2])
`;

function stores() {
  const dir = tempDir('gridqueue-');
  const out = { dir, runsDir: path.join(dir, 'runs'), registryFile: path.join(dir, 'registry.json'), feedbackStore: path.join(dir, 'feedback') };
  const made = spawnSync(config.python, ['-I', '-c', SEED, GRID_TOOLS, out.registryFile], { encoding: 'utf8' });
  assert.equal(made.status, 0, made.stderr);
  return out;
}

/** a monthly run that waits on one note covering 460 rows, as run_month.py leaves it */
function writeRun(runsDir) {
  const run = path.join(runsDir, '2026-12', 'shriram_broker');
  fs.mkdirSync(run, { recursive: true });
  fs.writeFileSync(path.join(run, 'run.json'), JSON.stringify({
    schema: 'run_month.v1', insurer: 'shriram', script: 'shriram_broker', month: '2026-12', status: 'waiting_approval', attempts: 1, updated: '2026-12-07T10:00:00', draft: { rows: 700, flagged: 460 },
  }));
  fs.writeFileSync(path.join(run, 'items.json'), JSON.stringify({
    schema: 'approval_items.v1',
    items: [{ id: 'it-open-note', kind: 'note', insurer: 'shriram', script: 'shriram_broker', month: '2026-12', title: OPEN, wordings: [OPEN], grid_notes: {}, rows: 460, settled: false, risk: [] }],
  }));
  return run;
}

const entries = (file) => Object.values(JSON.parse(fs.readFileSync(file, 'utf8')).insurers).flatMap((sections) => Object.values(sections).flat());

test('approved registry rules become read-only rules of the app memory; the app keeps its own', () => {
  const { registryFile } = stores();
  const shared = registryRules(registryFile);
  assert.deepEqual(shared().map((r) => [r.kind, r.scope, r.registry]).sort(), [
    ['alias', `insurer:${getScript('sbi').insurer}`, true],
    ['standing_note', 'script:shriram_broker', true],
  ], 'not the entry imported from this app, not the unreviewed one');
  const memory = new Memory(openDb(':memory:'), { shared });
  assert.ok(memory.isStandingNote('shriram_broker', NOTE));
  assert.equal(memory.isStandingNote('shriram_2w', NOTE), null, 'this converter only');
  assert.deepEqual(memory.aliasFile('sbi').rto, { 'OLD NAME': 'NEW GROUP' });
  assert.deepEqual(memory.listRules(), [], 'they are not rows of the app');
  const rule = memory.isStandingNote('shriram_broker', NOTE);
  assert.equal(typeof rule.id, 'string');
  assert.equal(memory.getRule(rule.id).data.text, NOTE, 'a card can look the registry rule up');
  const own = memory.addRule({ kind: 'standing_note', scope: 'script:shriram_broker', matchText: 'x', data: { text: NOTE }, explanation: 'mine' });
  assert.deepEqual(memory.standingNotes('shriram_broker'), [NOTE], 'the same note is not given to the converter twice');
  assert.equal(memory.isStandingNote('shriram_broker', NOTE).id, own.id ?? own, 'the app rule is the one used');
  fs.writeFileSync(registryFile, 'not json');
  assert.equal(shared().length, 2, 'a broken file keeps what was last read');
});

const GRID = path.join(INPUTS, 'shriram_oct26.xlsx');
const REMARK = 'STP Allowed for 9 to 25 years, Except New Mahindra, For Hazardous category PO will be 5% less';

// a rule's id in the registry is a text, the app's columns for rule ids are numbers: a real job must store and show it all the same
test('a web job applies a rule approved in the queue, and its card names the registry rule', { skip: !CAN_RUN || !fs.existsSync(GRID) }, async (t) => {
  const where = stores();
  const add = SEED.split('add("shriram"')[0] + `add("shriram", "standing_notes", {"action": "ignore", "text": ${JSON.stringify(REMARK)}}, "manual", "t#stp", "shriram_broker")\nreg.save(sys.argv[2])\n`;
  const made = spawnSync(config.python, ['-I', '-c', add, GRID_TOOLS, where.registryFile], { encoding: 'utf8' });
  assert.equal(made.status, 0, made.stderr);
  const app = await boot(where);
  t.after(() => app.close());
  const env = { dataDir: app.config.dataDir, agent: app.agent, store: app.store };
  const job = await runJob(env, newJob(env, 'shriram_broker', GRID, { fromDate: '01/10/2026', toDate: '31/10/2026', options: {} }));
  assert.notEqual(job.status, 'failed', job.error);
  const card = app.store.cards(job.id).find((c) => c.type === 'note' && c.payload.text === REMARK);
  assert.ok(card, 'the silenced note has its card');
  assert.deepEqual([card.status, typeof card.rule_id], ['auto', 'string']);
  assert.ok(app.store.applications(job.id).some((a) => a.rule_id === card.rule_id), 'the use of the rule is recorded');
  const call = client(app.url);
  await call.signIn();
  const page = await call('GET', `/api/jobs/${job.id}`);
  assert.equal(page.status, 200, JSON.stringify(page.data).slice(0, 300));
  const shown = page.data.cards.find((c) => c.id === card.id);
  assert.deepEqual([shown.rule.registry, shown.rule.id], [true, card.rule_id]);
});

test('the queue routes: signed in and same-site only; a choice is written as the user’s, leaves the pending list and can be undone', async (t) => {
  const real = fs.existsSync(REAL_REGISTRY) ? sha256(REAL_REGISTRY) : '';
  const where = stores();
  const run = writeRun(where.runsDir);
  const app = await boot(where);
  t.after(() => app.close());
  const call = client(app.url);
  assert.equal((await call('GET', '/api/queue')).status, 401);
  assert.equal((await call('POST', '/api/queue/decide', { item: 'it-open-note', action: 'permanent' })).status, 401);
  await call.signIn();
  const before = sha256(where.registryFile);
  const cross = await call('POST', '/api/queue/decide', { item: 'it-open-note', action: 'permanent' }, { headers: { 'X-Requested-With': 'elsewhere' } });
  assert.equal(cross.status, 403);

  let page = await call('GET', '/api/queue');
  assert.equal(page.status, 200, JSON.stringify(page.data));
  assert.deepEqual(page.data.items.map((i) => i.kind), ['note', 'standing_review'], 'the decision that covers rows comes first');
  assert.equal(page.data.rows_pending, 460);
  assert.equal(page.data.runs[0].flagged, 460);
  assert.ok(page.data.warnings.some((w) => w.includes('holds none')), 'an empty app database is said, not treated as deletions');
  assert.equal(sha256(where.registryFile), before, 'looking writes nothing');

  // suggestions: read-only, and the same sign-in and same-site rules
  assert.equal((await client(app.url)('GET', '/api/queue/similar')).status, 401);
  assert.equal((await client(app.url)('POST', '/api/queue/search', { q: 'hazardous' })).status, 401);
  assert.equal((await call('POST', '/api/queue/search', { q: 'hazardous' }, { headers: { 'X-Requested-With': 'elsewhere' } })).status, 403);
  const near = await call('GET', '/api/queue/similar');
  assert.equal(near.status, 200, JSON.stringify(near.data));
  assert.deepEqual(Object.keys(near.data.similar), ['it-open-note'], 'for the clusters, not for the standing reasons');
  const found = await call('POST', '/api/queue/search', { q: 'hazardous goods upto 5 yrs', mode: 'meaning' });
  assert.equal(found.status, 200, JSON.stringify(found.data));
  assert.deepEqual([found.data.mode, found.data.results[0].text], ['word', NOTE], 'no local model: word search, and it says why');
  assert.match(found.data.note, /switched off/);
  assert.deepEqual(found.data.results[0].differs.here, ['upto', '5 yrs'], 'the opposite condition is marked, in the words written');
  assert.equal((await call('POST', '/api/queue/search', { q: '' })).status, 400);
  assert.equal(sha256(where.registryFile), before, 'searching writes nothing');

  const missing = await call('POST', '/api/queue/decide', { item: 'it-nothing', action: 'permanent' });
  assert.equal(missing.status, 400);
  assert.match(missing.data.error, /no longer in the queue/);
  const bad = await call('POST', '/api/queue/decide', { item: 'it-open-note', action: 'approve-all' });
  assert.equal(bad.status, 400);
  assert.equal(sha256(where.registryFile), before);

  const taken = await call('POST', '/api/queue/decide', { item: 'it-open-note', action: 'permanent', value: { how: 'ignore' }, note: 'no action needed' });
  assert.equal(taken.status, 200, JSON.stringify(taken.data));
  assert.equal(taken.data.done[0].action, 'permanent');
  const written = entries(where.registryFile).find((e) => e.data.text === OPEN);
  assert.deepEqual([written.status, written.approved.by, written.scope.script], ['approved', 'user', 'shriram_broker']);
  assert.ok(app.memory.isStandingNote('shriram_broker', OPEN), 'the app memory sees the new rule at once');
  assert.ok(fs.existsSync(path.join(run, 'decisions.jsonl')), 'the choice is in the run’s own log');

  page = await call('GET', '/api/queue');
  assert.deepEqual(page.data.items.map((i) => i.kind), ['standing_review'], 'decided items are hidden by default');
  page = await call('GET', '/api/queue?show=all');
  const decided = page.data.items.find((i) => i.id === 'it-open-note');
  assert.deepEqual([decided.status, decided.undoable], ['permanent', true]);

  const undone = await call('POST', '/api/queue/undo', { item: 'it-open-note' });
  assert.equal(undone.status, 200, JSON.stringify(undone.data));
  assert.equal(entries(where.registryFile).some((e) => e.data.text === OPEN), false);
  assert.equal(app.memory.isStandingNote('shriram_broker', OPEN), null);

  page = await call('GET', '/api/queue');
  const reason = page.data.items.find((i) => i.kind === 'standing_review');
  const bulk = await call('POST', '/api/queue/bulk', { items: [reason.id, 'it-nothing'], action: 'permanent', value: 'no upload column holds GST' });
  assert.equal(bulk.status, 200, JSON.stringify(bulk.data));
  assert.deepEqual([bulk.data.done.map((d) => d.item), bulk.data.failed.map((f) => f.item)], [[reason.id], ['it-nothing']]);
  const approved = entries(where.registryFile).find((e) => e.data.text === 'Rates exclude GST on every card');
  assert.deepEqual([approved.status, approved.approved.by, approved.data.reason], ['approved', 'user', 'no upload column holds GST']);

  assert.equal(fs.existsSync(REAL_REGISTRY) ? sha256(REAL_REGISTRY) : '', real, 'the project’s registry is untouched');
});
