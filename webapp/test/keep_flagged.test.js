/** "Leave it flagged, and stop asking": a kept note / kept name rule closes the same card next time; the converters still flag it. No converter is run here. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { Memory } from '../src/memory.js';
import { getScript } from '../src/registry.js';
import { setup } from './helpers.js';

const NOTE = 'J&K for GCV 12-20 ton (SATP) above 10 years age Tata & Ashok is 47%, other makes and other ages it is 35%';
const NAME = 'SBI_Below_3.5T_GCV4W_MAKES_EX_TATA_SUPRO';

function job(env, { notes = [], names = [], status = 'review' } = {}) {
  const id = env.store.createJob({ script: 'sbi', params: { fromDate: '01/11/2026', toDate: '31/03/2030', options: {} } });
  env.store.updateJob(id, { status });
  return {
    id,
    notes: notes.map((text, i) => env.store.addCard(id, { type: 'note', key: `n${i}`, payload: { text, gridNote: null, silenceable: false, rows: 10 }, status: 'open' })),
    names: names.map(([kind, name]) => env.store.addCard(id, { type: 'alias', key: `${kind}:${name}`, payload: { kind, name, rows: 5, hint: '', closest: [] }, status: 'open' })),
  };
}

test('keep: the note is answered as left flagged and remembered by its exact text', () => {
  const env = setup();
  const { id, notes } = job(env, { notes: [NOTE] });
  env.agent.answer(id, notes[0], { action: 'keep' });
  const card = env.store.getCardById(notes[0]);
  assert.deepEqual([card.status, card.answer.action, card.answer.kept], ['answered', 'leave', true]);
  assert.deepEqual(env.memory.listRules().map((r) => [r.kind, r.scope]), [['kept_note', 'script:sbi']]);
  assert.ok(env.memory.keptNote('sbi', `  ${NOTE.toUpperCase().replace(/ /g, '  ')} `), 'capitals and spacing do not matter');
  assert.equal(env.memory.keptNote('sbi', NOTE.replace('47%', '50%')), null, 'a changed percentage is another note: asked again');
  assert.equal(env.memory.keptNote('sbi', NOTE.replace('above 10 years', 'above 5 years')), null);
  assert.equal(env.memory.keptNote('godigit', NOTE), null, 'this converter only');
});

test('keep never silences: a kept note is not handed to the converter as resolved, even beside an explanation of the same issue', () => {
  const env = setup();
  const { id, notes } = job(env, { notes: [NOTE] });
  env.memory.addRule({ kind: 'note_explanation', scope: 'script:sbi', matchText: 'x', data: { text: NOTE.replace('47%', '40%') }, explanation: 'seen' });
  env.agent.answer(id, notes[0], { action: 'keep' });
  const given = env.agent.standingList(getScript('sbi'), env.store.cards(id));
  assert.ok(!given.some((t) => t.includes('J&K')), 'the note stays flagged in this job');
  assert.equal(env.memory.resolved('sbi').some((x) => x.rule.kind === 'kept_note'), false);
});

test('keep, all at once: one rule per exact text; plain "leave" still remembers nothing', () => {
  const env = setup();
  const a = job(env, { notes: [NOTE, NOTE.replace('47%', '50%')] });
  env.agent.answerNotes(a.id, { cardIds: a.notes, action: 'keep' });
  assert.equal(env.memory.listRules({ kind: 'kept_note' }).length, 2);
  const b = job(env, { notes: ['another note'] });
  env.agent.answerNotes(b.id, { cardIds: b.notes, action: 'leave' });
  assert.equal(env.memory.listRules().length, 2);
  assert.equal(env.store.getCardById(b.notes[0]).answer.kept, undefined);
});

test('keep a missing name: nothing mapped, remembered by its kind and name; plain "leave it" remembers nothing', () => {
  const env = setup();
  const { id, names } = job(env, { names: [['makes', NAME], ['makes', 'SBI_MAY26_Mercedes_MB_Class'], ['makes', 'OTHER_NAME']] });
  env.agent.answer(id, names[0], { skip: true, keep: true });
  env.agent.answerAliases(id, { cardIds: [names[1]], skip: true, keep: true });
  env.agent.answer(id, names[2], { skip: true });
  assert.deepEqual(env.memory.listRules().map((r) => r.kind), ['kept_name', 'kept_name']);
  assert.equal(env.store.getCardById(names[0]).answer.kept, true);
  assert.ok(env.memory.keptName('sbi', 'makes', NAME.toLowerCase()));
  assert.equal(env.memory.keptName('sbi', 'makes', 'SBI_Below_3.5T_GCV4W_MAKES_EX_TATA'), null, 'the older lookalike is another name');
  assert.equal(env.memory.keptName('sbi', 'rto', NAME), null);
  assert.equal(env.memory.matchAlias('sbi', 'makes', NAME, new Set()).auto, undefined, 'a kept name is never a mapping');
});

test('kept rules survive export and import, and a wrong shape is refused', () => {
  const env = setup();
  const { id, notes, names } = job(env, { notes: [NOTE], names: [['makes', NAME]] });
  env.agent.answer(id, notes[0], { action: 'keep' });
  env.agent.answer(id, names[0], { skip: true, keep: true });
  const other = new Memory(setup().db);
  assert.equal(other.import(env.memory.export()), 2);
  assert.ok(other.keptNote('sbi', NOTE) && other.keptName('sbi', 'makes', NAME));
  assert.equal(Memory.valid({ kind: 'kept_name', data: { kind: 'other', name: 'X' } }), false);
});
