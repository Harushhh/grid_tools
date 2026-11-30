/** Next month with the real SBI converter: a kept note and a kept name close themselves, the upload still carries their warnings, and a plain "leave" is asked again. */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { CAN_RUN, INPUTS, newJob, openCards, runJob, setup } from './helpers.js';

const GRID = path.join(INPUTS, 'sbi_nov26.xlsx');
const params = { fromDate: '01/11/2026', toDate: '31/03/2030', options: {} };

async function converted(env) {
  const id = newJob(env, 'sbi', GRID, params);
  await runJob(env, id);
  for (let i = 0; i < 4 && env.store.getJob(id).status === 'needs_input'; i += 1) {      // the two premium slabs, asked one run at a time
    for (const q of openCards(env, id, 'question')) env.agent.answer(id, q.id, { pick: [2] });
    await env.agent.idle();
  }
  return id;
}

test('SBI: kept cards close themselves in the next job and the upload still flags them', { skip: !(CAN_RUN && fs.existsSync(GRID)), timeout: 15 * 60 * 1000 }, async () => {
  const env = setup();
  const first = await converted(env);
  assert.equal(env.store.getJob(first).status, 'review');
  const note = openCards(env, first, 'note').find((c) => c.payload.text.includes('WB - K'));
  const left = openCards(env, first, 'note').find((c) => c.payload.text.includes('J&K'));
  const mb = openCards(env, first, 'alias').find((c) => c.payload.name === 'SBI_MAY26_Mercedes_MB_Class');
  assert.ok(note && left && mb, 'the November grid raises these cards');
  env.agent.answer(first, note.id, { action: 'keep' });
  env.agent.answer(first, left.id, { action: 'leave' });
  env.agent.answer(first, mb.id, { skip: true, keep: true });

  const second = await converted(env);
  const cards = env.store.cards(second);
  const again = (type, pick) => cards.find((c) => c.type === type && pick(c));
  const keptNote = again('note', (c) => c.payload.text === note.payload.text);
  assert.deepEqual([keptNote.status, keptNote.answer.action, keptNote.answer.kept], ['auto', 'leave', true]);
  const keptName = again('alias', (c) => c.payload.name === mb.payload.name);
  assert.deepEqual([keptName.status, keptName.answer.skip, keptName.answer.kept], ['auto', true, true]);
  assert.equal(again('note', (c) => c.payload.text === left.payload.text).status, 'open', 'a plain "leave" is asked again');
  const job = env.store.getJob(second);
  const csv = fs.readFileSync(path.join(env.dataDir, 'jobs', second, `run-${job.outputs.run}`, 'out', job.outputs.upload), 'utf8');
  assert.ok(csv.includes('WB19'), 'the kept note is still written into remarks');
  assert.ok(csv.includes('SBI_MAY26_Mercedes_MB_Class'), 'the kept name is still written, unmapped');
});
