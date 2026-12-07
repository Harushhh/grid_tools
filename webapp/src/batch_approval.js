/**
 * The approval queue (PLAN_90_AUTOMATION.md, Phase 4): this app's door to tools/approval, which alone writes the rule registry.
 * A signed-in person's request is passed on to tools/approval/api.py; an item is looked up again there by its id, so nothing the page says about it is trusted.
 * Also: the approved registry entries this app's memory does not hold, as rules of memory.js, so a choice made in the queue applies in web app jobs too.
 */
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { httpError } from './agent.js';
import { PORTAL_ENV, SECRET_ENV } from './config.js';
import { SCRIPTS } from './registry.js';

const MAX_ANSWER = 30 * 1024 * 1024;
const SECRETS = [...SECRET_ENV, ...PORTAL_ENV, ...SCRIPTS.flatMap((s) => s.secrets.map((x) => x.env))];
// the registry names an insurer by the first word of its converter's file
const INSURER = Object.fromEntries(SCRIPTS.map((s) => [s.file.split('_')[0], s.insurer]));

/** The rule registry this app reads; the queue's Python process is told the same file, so the two never look at different ones. */
export const registryPath = (config) => config.registryFile || path.join(config.gridTools, 'registry', 'rules_registry.json');

function asRule(ns, section, e) {
  const d = e.data;
  const scope = e.scope.script ? `script:${e.scope.script}` : ns === '*' ? 'global' : `insurer:${INSURER[ns] || ns}`;
  const named = ['rto', 'makes'].includes(d.name_kind) && !d.column && !d.products && !d.sub_products;
  let rule = null;
  if (section === 'aliases' && named) {
    rule = d.action === 'map' ? { kind: 'alias', data: { kind: d.name_kind, from: d.from, to: d.to, ...(d.template ? { template: d.template } : {}) } }
      : { kind: 'kept_name', data: { kind: d.name_kind, name: d.from } };
  } else if (section === 'standing_notes' && ['ignore', 'explain', 'keep_flagged'].includes(d.action)) {
    rule = { kind: { ignore: 'standing_note', explain: 'note_explanation', keep_flagged: 'kept_note' }[d.action], data: { text: d.text } };
  } else if (section === 'qa_overrides' && d.kind === 'answer') {
    rule = { kind: 'answer', fp: d.fp, match_text: d.question, data: { ...d.answer, ...(d.problem !== undefined ? { problem: d.problem } : {}) } };
  } else if (section === 'qa_overrides' && d.kind === 'failure_note') {
    rule = { kind: 'failure_note', match_text: d.match, data: { error: d.error } };
  }
  // its id is the registry entry's own (a text, so never one of the app's numbered rules): job events and cards name the entry to look up
  return rule && { id: e.id, fp: null, match_text: '', ...rule, scope, explanation: e.explanation, enabled: true, uses: 0, registry: true, created_at: e.created, updated_at: e.approved?.on || '' };
}

/** () => the rules above, read again when the file changes.  Entries imported from this app's own memory are left to its database (switching one off there still counts). */
export function registryRules(file) {
  let seen = { mtime: -1, rules: [] };
  return () => {
    let stat;
    try {
      stat = fs.statSync(file);
    } catch {
      return [];
    }
    if (stat.mtimeMs !== seen.mtime) {
      const rules = [];
      try {
        const doc = JSON.parse(fs.readFileSync(file, 'utf8').replace(/^﻿/, ''));
        for (const [ns, sections] of Object.entries(doc.insurers || {})) {
          for (const [section, entries] of Object.entries(sections)) {
            for (const e of entries) {
              if (e.status !== 'approved' || e.sources.some((s) => s.store === 'webapp_memory')) continue;
              const rule = asRule(ns, section, e);
              if (rule) rules.push(rule);
            }
          }
        }
      } catch (err) {
        console.error(`the rule registry could not be read: ${err.message}`);
        return seen.rules;
      }
      seen = { mtime: stat.mtimeMs, rules };
    }
    return seen.rules;
  };
}

export function createQueue({ config, memory }) {
  const script = path.join(config.gridTools, 'tools', 'approval', 'api.py');
  const env = () => {
    const out = { ...process.env, PYTHONIOENCODING: 'utf-8' };
    for (const k of SECRETS) delete out[k];
    out.GRID_REGISTRY_FILE = registryPath(config);
    if (config.runsDir) out.GRID_RUNS_DIR = config.runsDir;
    if (config.feedbackStore) out.GRID_FEEDBACK_STORE = config.feedbackStore;
    return out;
  };
  const webRules = () => memory.listRules().map((r) => ({
    id: r.id, kind: r.kind, scope: r.scope, fp: r.fp, match_text: r.match_text, data: r.data, explanation: r.explanation, enabled: r.enabled, created_at: r.created_at,
  }));

  const call = (request) => new Promise((resolve, reject) => {
    if (!fs.existsSync(script)) {
      reject(httpError(409, 'The approval queue is not installed here (tools/approval).'));
      return;
    }
    const child = spawn(config.python, ['-I', '-X', 'utf8', script], { cwd: config.gridTools, env: env(), windowsHide: true });
    let out = '';
    let err = '';
    const timer = setTimeout(() => child.kill(), config.queueTimeoutMs || 180000);
    child.stdout.on('data', (d) => {
      out += d.toString('utf8');
      if (out.length > MAX_ANSWER) child.kill();
    });
    child.stderr.on('data', (d) => {
      err = (err + d.toString('utf8')).slice(-4000);
    });
    child.on('error', (e) => {
      clearTimeout(timer);
      reject(httpError(409, `The approval queue cannot start: ${e.message}`));
    });
    child.on('close', () => {
      clearTimeout(timer);
      let answer;
      try {
        answer = JSON.parse(out);
      } catch {
        console.error(`approval queue gave no answer: ${err}`);
        reject(new Error('The approval queue gave no answer.'));
        return;
      }
      if (answer.ok) {
        resolve(answer);
        return;
      }
      if (answer.crash) console.error(`approval queue: ${err}`);
      reject(answer.crash ? new Error(answer.error) : httpError(400, answer.error));
    });
    child.stdin.end(JSON.stringify(request));
  });

  // decisions are written one at a time: each reads the registry, changes it and writes it back
  let last = Promise.resolve();
  const inTurn = (request) => {
    const next = last.then(() => call(request));
    last = next.catch(() => {});
    return next;
  };
  const text = (x) => String(x ?? '').slice(0, 2000);
  // search writes nothing, but it may start the local embedding model: one at a time
  let looking = Promise.resolve();
  const lookUp = (request) => {
    const next = looking.then(() => call(request));
    looking = next.catch(() => {});
    return next;
  };
  const mode = (m) => (['word', 'meaning'].includes(m) ? m : 'hybrid');

  return {
    view: (show) => call({ op: 'view', show: show === 'all' ? 'all' : 'pending', web_rules: webRules() }),
    decide: (b) => inTurn({
      op: 'decide', item: text(b.item), action: text(b.action), value: b.value ?? null, note: text(b.note), scope: b.scope === 'insurer' ? 'insurer' : 'script', web_rules: webRules(),
    }),
    bulk: (b) => inTurn({
      op: 'bulk', items: Array.isArray(b.items) ? b.items.slice(0, 200).map(text) : [], action: text(b.action), value: b.value ?? null, note: text(b.note), web_rules: webRules(),
    }),
    undo: (b) => inTurn({ op: 'undo', item: text(b.item), web_rules: webRules() }),
    similar: (query) => lookUp({ op: 'similar', mode: mode(query.mode), web_rules: webRules() }),
    search: (b) => lookUp({ op: 'search', q: text(b.q), mode: mode(b.mode) }),
  };
}
