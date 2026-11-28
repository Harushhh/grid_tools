/** The optional advisor, against stand-ins for the APIs (no real service is called from the tests). */
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import test from 'node:test';
import { createAdvisor } from '../src/advisor.js';
import { ROOT, advisorSettings, config as base } from '../src/config.js';
import { Memory, foldName } from '../src/memory.js';
import { newJob, runJob, setup, tempDir } from './helpers.js';

const pythonThere = !path.isAbsolute(base.python) || fs.existsSync(base.python);

function standIn(reply) {
  const seen = [];
  const server = http.createServer((req, res) => {
    let body = '';
    req.on('data', (d) => { body += d; });
    req.on('end', () => {
      seen.push({ url: req.url, headers: req.headers, body: JSON.parse(body || '{}') });
      const r = typeof reply === 'function' ? reply(seen.length, seen.at(-1).body) : reply;
      res.writeHead(r.status || 200, { 'content-type': 'application/json', ...r.headers });
      res.end(r.raw ?? JSON.stringify(r.json ?? {}));
    });
  });
  return new Promise((resolve) => server.listen(0, '127.0.0.1', () => resolve({ seen, url: `http://127.0.0.1:${server.address().port}`, close: () => new Promise((r) => server.close(r)) })));
}

const QUESTION = {
  type: 'question',
  payload: { kind: 'choose', multi: false, problem: 'two sheets could be this month\'s grid', question: 'Which sheet is this month\'s?', options: [{ n: 1, label: 'GRID NOV' }, { n: 2, label: 'GRID NOV (2)' }, { n: 3, label: 'Stop' }] },
};
const say = (text) => ({ json: { content: [{ type: 'text', text }] } });

test('it sends the question and its options only, and returns a suggestion that names an existing option', async (t) => {
  const api = await standIn(say('Here: {"pick": 2, "reason": "The second sheet is the newer one."}'));
  t.after(api.close);
  const advisor = createAdvisor({ apiKey: 'test-key', model: 'some-model', baseUrl: api.url });
  const s = await advisor.suggest({ ...QUESTION, script: { id: 'x' } });
  assert.deepEqual(s.answer, { pick: [2], labels: ['GRID NOV (2)'] });
  assert.match(s.reason, /newer/);
  assert.equal(api.seen.length, 1);
  const { url, headers, body } = api.seen[0];
  assert.equal(url, '/v1/messages');
  assert.equal(headers['x-api-key'], 'test-key');
  assert.equal(headers['anthropic-version'], '2023-06-01');
  assert.equal(body.model, 'some-model');
  assert.equal(body.messages.length, 1);
  const sent = body.messages[0].content;
  assert.match(sent, /Which sheet is this month's\?/);
  assert.match(sent, /2\. GRID NOV \(2\)/);
  assert.doesNotMatch(JSON.stringify(body), /password|GRID_|\.xlsx/i, 'nothing but the question');
});

test('an answer that is not one of the options, or not JSON, is no suggestion; an error is an error', async (t) => {
  const outcomes = [say('{"pick": 9, "reason": "x"}'), say('I think the second one.'), say('{"pick": "two"}'), { status: 500, json: { error: 'down' } }];
  const api = await standIn((n) => outcomes[n - 1]);
  t.after(api.close);
  const advisor = createAdvisor({ apiKey: 'k', baseUrl: api.url });
  assert.equal(await advisor.suggest(QUESTION), null);
  assert.equal(await advisor.suggest(QUESTION), null);
  assert.equal(await advisor.suggest(QUESTION), null);
  await assert.rejects(() => advisor.suggest(QUESTION), /500/);
});

test('it never guesses a typed answer, a multiple choice, a name or a password', async (t) => {
  const api = await standIn(say('{"pick": 1}'));
  t.after(api.close);
  const advisor = createAdvisor({ apiKey: 'k', baseUrl: api.url });
  assert.equal(await advisor.suggest({ type: 'question', payload: { ...QUESTION.payload, kind: 'text', options: [] } }), null);
  assert.equal(await advisor.suggest({ type: 'question', payload: { ...QUESTION.payload, multi: true } }), null);
  assert.equal(await advisor.suggest({ type: 'alias', payload: { kind: 'rto', name: 'X' } }), null);
  assert.equal(await advisor.suggest({ type: 'password', payload: {} }), null);
  assert.equal(api.seen.length, 0, 'no request was made for any of them');
});

// ------------------------------------------------------------------ an OpenAI-compatible service
// a reply says how many tokens it used: few, unless a test is about the pace (0 = it does not say)
const chat = (content, tokens = 10) => ({ json: { choices: [{ message: { role: 'assistant', content } }], ...(tokens ? { usage: { total_tokens: tokens } } : {}) } });
const SCRIPT = { id: 'magma', insurer: 'Magma HDI' };
const NOTE = { type: 'note', script: SCRIPT, payload: { text: 'grid note: Contest scheme runs till month end', gridNote: 'Contest scheme runs till month end', silenceable: true, rows: 12 } };
const ALIAS = { type: 'alias', script: SCRIPT, payload: { kind: 'makes', name: 'TATA ACE GOLD CNG', rows: 7, hint: 'GCV 3W', closest: ['TATA_ACE', 'TATA_ACE_GOLD'] } };

test('an OpenAI-compatible service: /chat/completions with a Bearer key, for a question, a note and a name', async (t) => {
  const replies = [
    '```json\n{"pick": 1, "reason": "It is the dated sheet."}\n```',
    '{"action": "ignore", "reason": "A contest changes\\nno row of the upload."}',
    '<think>{ not the answer }</think>{"to": "TATA_ACE_GOLD", "reason": "The same model."}',
  ];
  const api = await standIn((n) => chat(replies[n - 1]));
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'free-key', baseUrl: `${api.url}/openai/v1/` });
  assert.deepEqual(await advisor.suggest({ ...QUESTION, script: SCRIPT }), { answer: { pick: [1], labels: ['GRID NOV'] }, reason: 'It is the dated sheet.', confidence: 0 });
  assert.deepEqual(await advisor.suggest(NOTE), { action: 'ignore', reason: 'A contest changes no row of the upload.', confidence: 0 });
  assert.deepEqual(await advisor.suggest(ALIAS), { to: 'TATA_ACE_GOLD', reason: 'The same model.', confidence: 0 });
  assert.equal(api.seen.length, 3);
  for (const { url, headers, body } of api.seen) {
    assert.equal(url, '/openai/v1/chat/completions');
    assert.equal(headers.authorization, 'Bearer free-key');
    assert.equal(headers['x-api-key'], undefined);
    assert.equal(headers['anthropic-version'], undefined);
    assert.equal(body.model, 'openai/gpt-oss-120b');
    assert.equal(body.reasoning_effort, 'low');
    assert.equal(body.max_tokens, 800);
    assert.deepEqual(body.messages.map((m) => m.role), ['system', 'user']);
    assert.match(body.messages[0].content, /Reply with JSON only/);
  }
  const [question, note, alias] = api.seen.map((s) => s.body.messages[1].content);
  assert.match(question, /1\. GRID NOV\n/);
  assert.equal(note, 'Insurer: Magma HDI\nCan be silenced: yes\nNote: grid note: Contest scheme runs till month end');
  assert.equal(alias, 'Kind of name: make / model group\nName in the grid: TATA ACE GOLD CNG\nHint: GCV 3W\nNames in the master:\n1. TATA_ACE\n2. TATA_ACE_GOLD');
});

test('only a model that reasons is sent reasoning_effort', async (t) => {
  const api = await standIn(chat('{"pick": 3}'));
  t.after(api.close);
  await createAdvisor({ provider: 'openai', apiKey: 'k', model: 'llama-3.3-70b-versatile', baseUrl: api.url }).suggest(QUESTION);
  assert.equal(api.seen[0].body.model, 'llama-3.3-70b-versatile');
  assert.ok(!('reasoning_effort' in api.seen[0].body));
});

test('the prompts stay small: long texts are cut, a long list of options is not sent', async (t) => {
  const api = await standIn(chat('{"action": "leave", "reason": "x"}'));
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url });
  await advisor.suggest({ ...NOTE, payload: { ...NOTE.payload, text: 'a long note '.repeat(2000) } });
  await advisor.suggest({ ...ALIAS, payload: { ...ALIAS.payload, hint: 'item, '.repeat(2000), closest: Array.from({ length: 50 }, (_, i) => `NAME_${i}`) } });
  for (const { body } of api.seen) assert.ok(JSON.stringify(body).length < 3000, `${JSON.stringify(body).length} characters`);
  const options = Array.from({ length: 41 }, (_, i) => ({ n: i + 1, label: `option ${i}` }));
  assert.equal(await advisor.suggest({ ...QUESTION, payload: { ...QUESTION.payload, options } }), null);
  assert.equal(api.seen.length, 2);
});

// ------------------------------------------------------------------ the guardrails: only what the card holds
test('a name that is not one of the closest master names is rejected, however near it is', async (t) => {
  const invented = ['{"to": "TATA_ACE_GOLD_CNG"}', '{"to": "tata_ace_gold"}', '{"to": "TATA_ACE_GOLD "}', '{"to": "2. TATA_ACE_GOLD"}', '{"to": ["TATA_ACE"]}', '{"to": "TATA_ACE,TATA_ACE_GOLD"}', '{"to": null, "reason": "none fits"}', '{"reason": "no idea"}'];
  const api = await standIn((n) => chat(invented[n - 1]));
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url });
  for (const reply of invented) assert.equal(await advisor.suggest(ALIAS), null, reply);
  assert.equal(await advisor.suggest({ ...ALIAS, payload: { ...ALIAS.payload, closest: [] } }), null);
  assert.equal(api.seen.length, invented.length, 'with no master name to choose from nothing is asked');
});

test('"ignore" is only taken for a note that can be silenced and was read whole; other actions are rejected', async (t) => {
  let content = '{"action": "ignore", "reason": "x"}';
  const api = await standIn(() => chat(content));
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url });
  const fixed = { ...NOTE, payload: { ...NOTE.payload, gridNote: null, silenceable: false } };
  assert.equal(await advisor.suggest(fixed), null);
  assert.match(api.seen.at(-1).body.messages[1].content, /Can be silenced: no/);
  assert.equal(await advisor.suggest({ ...NOTE, payload: { ...NOTE.payload, text: 'x'.repeat(1201) } }), null, 'a note that was cut');
  for (const action of ['explain', 'leave']) {
    content = `{"action": "${action}", "reason": "${'r'.repeat(400)}"}`;
    const s = await advisor.suggest(fixed);
    assert.equal(s.action, action);
    assert.equal(s.reason.length, 300);
  }
  for (const bad of ['{"action": "delete"}', '{"action": "Ignore"}', '{"action": ["leave"]}', '{"reason": "x"}', 'leave', '{"action": "leave"', '', '[1]', 'null']) {
    content = bad;
    assert.equal(await advisor.suggest(NOTE), null, bad);
  }
  assert.equal(await advisor.suggest({ ...NOTE, payload: { ...NOTE.payload, text: '  ' } }), null);
});

test('a pick must be a whole number that is one of the options', async (t) => {
  const bad = ['{"pick": "2"}', '{"pick": true}', '{"pick": [2]}', '{"pick": 1.5}', '{"pick": 0}', '{"pick": null}', 'not json'];
  const api = await standIn((n) => chat(bad[n - 1]));
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url });
  for (const reply of bad) assert.equal(await advisor.suggest(QUESTION), null, reply);
});

test('a reply without a message is no suggestion', async (t) => {
  const api = await standIn((n) => [{ json: {} }, { json: { choices: [] } }, chat(null)][n - 1]);
  t.after(api.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url });
  for (let i = 0; i < 3; i += 1) assert.equal(await advisor.suggest(NOTE), null);
});

// ------------------------------------------------------------------ the fallback service
test('when the first service answers 429 the fallback is asked, in its own format and with its own key', async (t) => {
  const first = await standIn({ status: 429, json: { error: 'rate limit' } });
  const second = await standIn(say('{"action": "leave", "reason": "Unsure."}'));
  t.after(first.close);
  t.after(second.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k1', baseUrl: first.url, fallback: { provider: 'anthropic', apiKey: 'k2', model: 'second-model', baseUrl: second.url } });
  assert.deepEqual(await advisor.suggest(NOTE), { action: 'leave', reason: 'Unsure.', confidence: 0 });
  assert.deepEqual([first.seen.length, second.seen.length], [1, 1]);
  assert.equal(first.seen[0].headers.authorization, 'Bearer k1');
  assert.equal(second.seen[0].url, '/v1/messages');
  assert.equal(second.seen[0].headers['x-api-key'], 'k2');
  assert.equal(second.seen[0].headers.authorization, undefined);
  assert.equal(second.seen[0].body.model, 'second-model');
  assert.equal(second.seen[0].body.max_tokens, 300);
});

test('the fallback is not asked when the first service answers, even with nonsense; it is asked when the first one cannot be reached; two failures are an error', async (t) => {
  const first = await standIn(chat('no idea'));
  const second = await standIn((n) => (n === 1 ? chat('{"to": "TATA_ACE"}') : { status: 503 }));
  const gone = await standIn({});
  await gone.close();
  t.after(first.close);
  t.after(second.close);
  const fallback = { apiKey: 'k2', baseUrl: second.url };      // no provider: an OpenAI-compatible one
  assert.equal(await createAdvisor({ provider: 'openai', apiKey: 'k1', baseUrl: first.url, fallback }).suggest(ALIAS), null);
  assert.equal(second.seen.length, 0);
  const unreachable = createAdvisor({ provider: 'openai', apiKey: 'k1', baseUrl: gone.url, fallback });
  assert.deepEqual(await unreachable.suggest(ALIAS), { to: 'TATA_ACE', reason: '', confidence: 0 });
  assert.equal(second.seen[0].url, '/chat/completions');
  assert.equal(second.seen[0].headers.authorization, 'Bearer k2');
  await assert.rejects(() => unreachable.suggest(ALIAS), /fallback: the advisor service answered 503/);
});

// ------------------------------------------------------------------ the pace of an OpenAI-compatible service, on a made-up clock: nothing waits
function fakeClock() {
  const clock = { at: 0, now: () => 1_000_000 + clock.at, sleep: async (ms) => { clock.at += ms; } };
  return clock;
}
const seconds = (sent) => sent.map((at) => at / 1000);

/** An advisor on the made-up clock, a service that notes when each request came, and the fallback when one is given. */
async function paced(t, reply, fallbackReply = null, over = {}) {
  const clock = fakeClock();
  const sent = [];
  const first = await standIn((n) => { sent.push(clock.at); return typeof reply === 'function' ? reply(n) : reply; });
  t.after(first.close);
  const second = fallbackReply && await standIn(fallbackReply);
  if (second) t.after(second.close);
  const advisor = createAdvisor({ provider: 'openai', apiKey: 'k1', baseUrl: first.url, fallback: second && { apiKey: 'k2', baseUrl: second.url }, now: clock.now, sleep: clock.sleep, ...over });
  return { advisor, clock, sent, first, second };
}
const LONG = { ...NOTE, payload: { ...NOTE.payload, text: 'x'.repeat(1200) } };

test('fifteen cards asked all at once never take more than 8,000 tokens of a rolling minute', async (t) => {
  const { advisor, sent } = await paced(t, chat('{"action": "leave"}', 900));
  const answers = await Promise.all(Array.from({ length: 15 }, () => advisor.suggest(NOTE)));
  assert.equal(answers.filter(Boolean).length, 15);
  for (const end of sent) assert.ok(sent.filter((at) => at > end - 60000 && at <= end).length * 900 <= 8000, `the minute up to ${end}`);
  assert.deepEqual(seconds(sent), [...Array(7).fill(0), ...Array(7).fill(60), 120]);
});

test('a reply that does not say what it used counts as the estimate: fifteen long notes take three minutes', async (t) => {
  const { advisor, sent } = await paced(t, chat('{"action": "leave"}', 0));
  for (let i = 0; i < 15; i += 1) assert.ok(await advisor.suggest(LONG));
  assert.deepEqual(seconds(sent), [0, 0, 0, 0, 60, 60, 60, 60, 120, 120, 120, 120, 180, 180, 180]);
});

test('the minute rolls: a call goes as soon as an earlier one is 60 seconds old', async (t) => {
  const { advisor, clock, sent } = await paced(t, chat('{"action": "leave"}', 3000));
  for (const at of [0, 20000, 30000, 30000]) {
    clock.at = Math.max(clock.at, at);
    await advisor.suggest(NOTE);
  }
  assert.deepEqual(seconds(sent), [0, 20, 60, 80]);
});

test('a refused or undelivered call counts nothing; a broken reply counts', async (t) => {
  const refused = await paced(t, { status: 503 }, chat('{"action": "leave"}'));
  for (let i = 0; i < 15; i += 1) assert.ok(await refused.advisor.suggest(LONG));
  assert.deepEqual([refused.first.seen.length, refused.second.seen.length, refused.clock.at], [15, 15, 0]);
  const broken = await paced(t, { raw: 'not json' });
  for (let i = 0; i < 5; i += 1) await assert.rejects(() => broken.advisor.suggest(LONG));
  assert.deepEqual(seconds(broken.sent), [0, 0, 0, 0, 60]);
});

test('after a "retry-after" the service is left alone until it has passed, and the fallback answers at once meanwhile', async (t) => {
  const { advisor, clock, first } = await paced(t,
    (n) => (n === 1 ? { status: 429, headers: { 'retry-after': '30' } } : chat('{"action": "leave", "reason": "first"}')),
    chat('{"action": "leave", "reason": "second"}'));
  assert.equal((await advisor.suggest(NOTE)).reason, 'second');
  clock.at = 29000;
  assert.equal((await advisor.suggest(NOTE)).reason, 'second');
  assert.equal(first.seen.length, 1);
  clock.at = 30000;
  assert.equal((await advisor.suggest(NOTE)).reason, 'first');
  assert.equal(clock.at, 30000, 'nothing was waited for');
});

test('without a fallback a "retry-after" is waited out before the next call; one longer than 90 seconds is not', async (t) => {
  const limit = (value) => ({ status: 429, headers: { 'retry-after': value } });
  const replies = [limit(new Date(1_000_000 + 12000).toUTCString()), chat('{"action": "leave"}'), limit('3600'), chat('{"action": "leave"}')];
  const { advisor, clock, sent } = await paced(t, (n) => replies[n - 1]);
  await assert.rejects(() => advisor.suggest(NOTE), /answered 429/);
  assert.ok(await advisor.suggest(NOTE));
  await assert.rejects(() => advisor.suggest(NOTE), /answered 429/);
  await assert.rejects(() => advisor.suggest(NOTE), /asked to wait 3600 seconds/);
  assert.deepEqual(seconds(sent), [0, 12, 12], 'the held call was never sent');
  assert.equal(clock.at, 12000);
  clock.at += 3600 * 1000;
  assert.ok(await advisor.suggest(NOTE));
});

test('calls to Anthropic are not paced', async (t) => {
  const { advisor, clock } = await paced(t, (n) => (n === 1 ? { status: 429, headers: { 'retry-after': '30' } } : say('{"action": "leave"}')), null, { provider: 'anthropic' });
  await assert.rejects(() => advisor.suggest(LONG), /429/);
  for (let i = 0; i < 20; i += 1) assert.ok(await advisor.suggest(LONG));
  assert.equal(clock.at, 0);
});

// ------------------------------------------------------------------ the settings
test('the settings: an Anthropic set-up keeps working, an OpenAI-compatible one is chosen by its own key, and a key never goes to the other service', () => {
  const off = { options: null, warnings: [] };
  assert.deepEqual(advisorSettings({ on: false, apiKey: 'k' }), off);
  const old = advisorSettings({ on: true, anthropicKey: 'sk-a', model: 'm', anthropicBaseUrl: 'http://a' });
  assert.deepEqual(old, { options: { provider: 'anthropic', apiKey: 'sk-a', model: 'm', baseUrl: 'http://a' }, warnings: [] });
  const stray = advisorSettings({ on: true, anthropicKey: 'sk-a', baseUrl: 'https://api.groq.com/openai/v1' });
  assert.equal(stray.options.baseUrl, undefined, 'the Anthropic key does not follow ADVISOR_BASE_URL');
  assert.match(stray.warnings[0], /ADVISOR_BASE_URL is ignored/);
  const free = advisorSettings({ on: true, apiKey: 'gsk', anthropicKey: 'sk-a', anthropicBaseUrl: 'http://a' });
  assert.deepEqual(free.options, { provider: 'openai', apiKey: 'gsk', model: undefined, baseUrl: undefined });
  const wrong = advisorSettings({ on: true, provider: 'openai', anthropicKey: 'sk-a' });
  assert.equal(wrong.options, null, 'the Anthropic key is never sent to an OpenAI-compatible service');
  assert.match(wrong.warnings[0], /ADVISOR_API_KEY is not set/);
  assert.equal(advisorSettings({ on: true, provider: 'groq', apiKey: 'k' }).options, null);
  assert.equal(advisorSettings({ on: true }).options, null);
  const two = advisorSettings({ on: true, provider: ' OpenAI ', apiKey: 'k', fallback: { apiKey: 'k2', baseUrl: 'http://b', model: 'm2' } });
  assert.deepEqual(two.options.fallback, { provider: 'openai', apiKey: 'k2', model: 'm2', baseUrl: 'http://b' });
  const half = advisorSettings({ on: true, apiKey: 'k', anthropicKey: 'sk-a', fallback: { provider: 'anthropic' } });
  assert.equal(half.options.fallback, undefined, 'a fallback needs its own key');
  assert.match(half.warnings[0], /ADVISOR_FALLBACK_API_KEY/);
});

// ------------------------------------------------------------------ the agent asks about new name and note cards
const WORDS = ['alpha', 'bravo', 'charlie', 'delta', 'echo', 'foxtrot', 'golf', 'hotel', 'india', 'juliett', 'kilo', 'lima', 'mike', 'november'];

/** A job whose "converter" reports 14 notes (1 to 14 rows) and 4 names the master lacks. */
function reportedJob(advisor) {
  const tools = tempDir('tools-');
  const report = {
    rows: 1, flagged: 1, review: '',
    notes: WORDS.map((w, i) => ({ note: `grid note: rule ${w}`, grid_note: `rule ${w}`, rows_flagged: i + 1 })),
    sheets: { 'Make groups to create': [
      { group_needed: 'MAKE_SMALL', rows_flagged: 20, suggestions: 'SMALL_ONE, SMALL_TWO' },
      { group_needed: 'MAKE_BIG', rows_flagged: 100, suggestions: 'BIG_ONE' },
      { group_needed: 'MAKE_ALONE', rows_flagged: 500, suggestions: '' },                       // nothing to choose from
      { group_needed: 'MAKE_KNOWN', rows_flagged: 900, suggestions: 'KNOWN_ONE' },              // memory has a suggestion
    ] },
  };
  fs.writeFileSync(path.join(tools, 'liberty_grid_to_config.py'), [
    'import json, os, sys',
    'out = sys.argv[sys.argv.index("--out") + 1]',
    'os.makedirs(os.path.dirname(out), exist_ok=True)',
    'open(out, "w").write("a\\n1\\n")',
    `rep = json.loads(${JSON.stringify(JSON.stringify(report))})`,
    'rep["csv"] = os.path.basename(out)',
    'json.dump(rep, open(os.environ["GRID_REPORT_FILE"], "w"))',
  ].join('\n'));
  const env = setup({ gridTools: tools, advisor });
  env.memory.addRule({ kind: 'alias', matchText: foldName('MAKE_KNOWN'), data: Memory.aliasData('makes', 'MAKE_KNOWN', 'GONE_FROM_MASTER') });
  const grid = path.join(tools, 'grid.xlsx');
  fs.writeFileSync(grid, 'not read by the stand-in converter');
  return { env, id: newJob(env, 'liberty', grid, { fromDate: '01/10/2026', toDate: '31/03/2030', options: {} }) };
}
const rules = (env) => env.db.prepare('SELECT COUNT(*) AS n FROM rules').get().n;

test('the agent asks about the new name and note cards with no memory suggestion, the most rows first, 15 at most - and applies nothing', { skip: !pythonThere && 'no Python here' }, async (t) => {
  const api = await standIn((n, body) => {
    const first = /\n1\. (\S+)/.exec(body.messages[1].content);
    return chat(JSON.stringify(first ? { to: first[1], reason: 'nearest' } : { action: 'leave', reason: 'unsure' }));
  });
  t.after(api.close);
  const { env, id } = reportedJob(createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url }));
  const job = await runJob(env, id);
  assert.equal(job.status, 'review', job.error);
  const asked = api.seen.map((s) => /Name in the grid: (\S+)|rule (\w+)/.exec(s.body.messages[1].content).slice(1).find(Boolean));
  assert.deepEqual(asked, ['MAKE_BIG', 'MAKE_SMALL', ...WORDS.slice(1).reverse()], 'by rows; the note with one row is the sixteenth card');
  const cards = env.store.cards(id);
  assert.equal(cards.length, 18);
  assert.ok(cards.every((c) => c.status === 'open' && c.answer === null), 'every card still waits for the person');
  assert.equal(rules(env), 1, 'a suggestion is not a rule');
  assert.equal(cards.filter((c) => c.suggestion?.source === 'advisor').length, 15);
  const by = (name) => cards.find((c) => c.payload.name === name).suggestion;
  assert.deepEqual(by('MAKE_BIG'), { to: 'BIG_ONE', reason: 'nearest', confidence: 0, source: 'advisor' });
  assert.equal(by('MAKE_ALONE'), null);
  assert.equal(by('MAKE_KNOWN').source, 'memory');
  await runJob(env, id);
  assert.equal(api.seen.length, 15, 'a card that is already there is not asked about again');
});

test('the page script, which shows the suggestions, still parses', () => {
  execFileSync(process.execPath, ['--check', path.join(ROOT, 'public', 'app.js')], { stdio: 'pipe' });
});

test('an advisor that cannot be reached is asked twice, then left alone; the job finishes as without it', { skip: !pythonThere && 'no Python here' }, async (t) => {
  const api = await standIn({ status: 429 });
  t.after(api.close);
  const { env, id } = reportedJob(createAdvisor({ provider: 'openai', apiKey: 'k', baseUrl: api.url }));
  const job = await runJob(env, id);
  assert.equal(job.status, 'review', job.error);
  assert.equal(api.seen.length, 2);
  assert.equal(env.store.cards(id).filter((c) => c.suggestion?.source === 'advisor').length, 0);
  assert.ok(env.store.events(id).some((e) => /not answering/.test(e.text)));
});
