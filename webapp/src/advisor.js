/**
 * Optional advisor: a language model that may SUGGEST how to resolve a card memory knows nothing about.
 * Off unless ADVISOR=1 and a key is set. It only suggests - the card stays open and the person decides. Only when auto-apply is switched on
 * (ADVISOR_AUTO_APPLY=1) may the agent apply a confident decision, within the limits of autopilot.js and for that job only.
 * It is given the text of one card and nothing else (never a grid file, a password, a table of rates or a CSV):
 *   question  a multiple-choice question and its numbered options (a typed answer - a folder, a name - is never guessed)
 *   note      the insurer's name, one note the converter could not apply, and whether it can be silenced
 *   alias     one name the master lacks, the converter's hint, and the closest names the master has
 * Whatever comes back is checked against that card: an option it does not have, a name that is not one of the closest ones or an action that is not
 * allowed is no suggestion.
 *
 * Two request formats: 'openai' (/chat/completions with a Bearer key: Groq, OpenRouter and other compatible services) and 'anthropic' (/v1/messages).
 * An optional fallback endpoint is asked only when the first one throws or answers with an error status (429, for example).
 *
 * Free OpenAI-compatible services allow only so many tokens a minute (Groq: 8,000). Each of them is called one request at a time, a call waits until it
 * fits in the minute, and after a "retry-after" the service is not called until it has passed (the fallback, when there is one, is asked meanwhile).
 * Calls to Anthropic are not paced.
 */
const DEFAULTS = {
  openai: { baseUrl: 'https://api.groq.com/openai/v1', model: 'openai/gpt-oss-120b' },
  anthropic: { baseUrl: 'https://api.anthropic.com', model: 'claude-sonnet-5-5' },
};

const WINDOW_MS = 60 * 1000;
const WINDOW_TOKENS = 7000;          // of the 8,000 a minute: the rest is room for what an estimate misses
const MAX_HOLD_MS = 90 * 1000;       // a longer "retry-after" (a daily limit) is never waited out
const MAX_OUTPUT = 800;              // max_tokens of an OpenAI-compatible call

const ABOUT = 'You help an insurance broker turn an insurer\'s rate grid into an upload file with a converter script.';
// a decision may be applied without a person looking (auto-apply): the model says how sure it is
const SURE = 'Add "confidence" from 0.0 to 1.0: 0.9 or more only when the answer is unambiguous and safe to apply unseen, 0.6 or less whenever you are unsure.';

const QUESTION_SYSTEM = [
  ABOUT,
  'The script has stopped with a question that it cannot decide by itself. You are shown the question and numbered options.',
  'Choose the option that is the most careful reading of the situation: never invent rates, never pick an option that silently drops or guesses data when another option keeps it visible for a person to check.',
  'If the question cannot be answered from its own text, choose the option that stops the run, if there is one.',
  SURE,
  'Reply with JSON only: {"pick": <the option number>, "reason": "<one short sentence>", "confidence": <number>}',
].join(' ');

const NOTE_SYSTEM = [
  ABOUT,
  'The script could not apply one note. Suggest what the person should do with it:',
  '"leave" = keep the affected rows flagged for a manual check;',
  '"explain" = the person writes down once what it means or what they do about it, and it is not flagged again;',
  '"ignore" = it changes nothing in the upload and need not be flagged (only for a note that can be silenced; that it can be says nothing about whether it matters).',
  'A note about which models, vehicles, areas or rates are allowed or applied matters. If it could change which rows or rates are right, or you are unsure, choose "leave". Never invent rates, names or rules.',
  SURE,
  'Reply with JSON only: {"action": "ignore" | "explain" | "leave", "reason": "<one short plain-English sentence>", "confidence": <number>}',
].join(' ');

const ALIAS_SYSTEM = [
  ABOUT,
  'A name in the grid is not in the broker\'s master list. You are shown that name and some names the master does have.',
  'If exactly one of them clearly stands for the same thing, answer with it, copied character for character. If none clearly does, or several could, answer null.',
  'Never make up, shorten, change or combine names.',
  SURE,
  'Reply with JSON only: {"to": "<one name from the list>" or null, "reason": "<one short plain-English sentence>", "confidence": <number>}',
].join(' ');

const MAX_OPTIONS = 40;      // a longer list is not sent at all: a pick made from a part of it could miss the right option
const MAX_NOTE = 1200;       // a longer note is cut, and a note that was not read whole is never suggested as "ignore"
const NOTE_ACTIONS = ['ignore', 'explain', 'leave'];
const KIND = { rto: 'RTO group', makes: 'make / model group' };

const clip = (s, n) => String(s ?? '').slice(0, n);
const reasonOf = (reply) => (typeof reply.reason === 'string' ? reply.reason.replace(/\s+/g, ' ').trim().slice(0, 300) : '');
/** The reply's own confidence, a number from 0 to 1; anything else (missing, "0.9", 95) counts as 0. */
const confidenceOf = (reply) => (typeof reply.confidence === 'number' && reply.confidence >= 0 && reply.confidence <= 1 ? reply.confidence : 0);
const judged = (reply) => ({ reason: reasonOf(reply), confidence: confidenceOf(reply) });

// One handler per card type: { system, prompt, read(reply) -> suggestion | null }, or null when there is nothing a model may suggest (no request is made).
function questionCard(payload) {
  const { kind, multi, options } = payload;
  if (kind !== 'choose' || multi || !Array.isArray(options) || options.length < 2 || options.length > MAX_OPTIONS) return null;
  return {
    system: QUESTION_SYSTEM,
    prompt: `Problem: ${clip(payload.problem, 1500)}\nQuestion: ${clip(payload.question, 1500)}\nOptions:\n${options.map((o) => `${o.n}. ${clip(o.label, 300)}`).join('\n')}`,
    read(reply) {
      const option = Number.isInteger(reply.pick) ? options.find((o) => o.n === reply.pick) : null;
      return option ? { answer: { pick: [option.n], labels: [option.label] }, ...judged(reply) } : null;
    },
  };
}

function noteCard(payload, script) {
  const text = String(payload.text ?? '').trim();
  if (!text) return null;
  const silenceable = payload.silenceable === true && text.length <= MAX_NOTE;
  return {
    system: NOTE_SYSTEM,
    prompt: `Insurer: ${script?.insurer || 'not known'}\nCan be silenced: ${silenceable ? 'yes' : 'no'}\nNote: ${clip(text, MAX_NOTE)}`,
    read(reply) {
      if (!NOTE_ACTIONS.includes(reply.action) || (reply.action === 'ignore' && !silenceable)) return null;
      return { action: reply.action, ...judged(reply) };
    },
  };
}

function aliasCard(payload) {
  const closest = Array.isArray(payload.closest) ? payload.closest.filter((n) => typeof n === 'string' && n) : [];
  const shown = closest.filter((n) => n.length <= 200).slice(0, 10);     // whole names only: the answer must be able to copy one exactly
  if (!shown.length || !payload.name) return null;
  return {
    system: ALIAS_SYSTEM,
    prompt: `Kind of name: ${KIND[payload.kind] || 'name'}\nName in the grid: ${clip(payload.name, 200)}\nHint: ${clip(payload.hint, 300) || '(none)'}\nNames in the master:\n${shown.map((n, i) => `${i + 1}. ${n}`).join('\n')}`,
    read(reply) {
      return closest.includes(reply.to) ? { to: reply.to, ...judged(reply) } : null;
    },
  };
}

const CARDS = new Map([['question', questionCard], ['note', noteCard], ['alias', aliasCard]]);

/** The JSON object in a reply (a "think" block, code fences and prose around it are left out), or null. */
function jsonObject(text) {
  const bare = text.replace(/<think>[\s\S]*?<\/think>/gi, '').replace(/```[a-z]*/gi, '');
  const found = /\{[\s\S]*\}/.exec(bare);
  if (!found) return null;
  try {
    return JSON.parse(found[0]);
  } catch {
    return null;
  }
}

/**
 * The pace of one OpenAI-compatible service: one call at a time, none before its "retry-after" has passed, and no more than WINDOW_TOKENS in any minute.
 * A call counts what the reply says it used (usage.total_tokens), else the estimate, from the moment it ends. A call that was refused (an error status)
 * or never arrived (fetch's TypeError) counts nothing, so a dead service does not slow the fallback down.
 */
function createPace({ now, sleep }) {
  const spent = [];                    // { at, tokens } of the calls that ended in the last minute, the oldest first
  let heldUntil = 0;
  let queue = Promise.resolve();

  async function turn(estimate, maxHold) {
    const held = heldUntil - now();
    if (held > maxHold) throw new Error(`the advisor service asked to wait ${Math.ceil(held / 1000)} seconds`);
    if (held > 0) await sleep(held);
    for (;;) {
      while (spent.length && spent[0].at <= now() - WINDOW_MS) spent.shift();
      if (!spent.length || spent.reduce((sum, call) => sum + call.tokens, estimate) <= WINDOW_TOKENS) return;
      await sleep(spent[0].at + WINDOW_MS - now());
    }
  }

  return {
    hold(seconds) {
      heldUntil = Math.max(heldUntil, now() + seconds * 1000);
    },
    /** Make the call when its turn comes; throws when the service is held for longer than `maxHold`. `call` resolves to { text, tokens }. */
    run(estimate, maxHold, call) {
      const count = (tokens) => spent.push({ at: now(), tokens });
      const result = queue.then(async () => {
        await turn(estimate, maxHold);
        try {
          const answer = await call();
          count(answer.tokens > 0 ? answer.tokens : estimate);
          return answer;
        } catch (e) {
          if (!e.refused && e.name !== 'TypeError') count(estimate);      // no reply in time, or a broken one: the work may have been done
          throw e;
        }
      });
      queue = result.catch(() => {});
      return result;
    },
  };
}

/** The seconds a "retry-after" header asks for (a number, or a date); 0 without one. */
function retryAfter(value, now) {
  if (!value) return 0;
  const seconds = Number(value);
  if (Number.isFinite(seconds)) return Math.max(0, seconds);
  const date = Date.parse(value);
  return Number.isNaN(date) ? 0 : Math.max(0, (date - now) / 1000);
}

function endpoint({ provider = 'openai', apiKey, model, baseUrl }, clock) {
  const standard = DEFAULTS[provider];
  if (!standard) throw new Error(`unknown advisor provider "${provider}"`);
  return {
    provider, apiKey, model: model || standard.model, baseUrl: (baseUrl || standard.baseUrl).replace(/\/+$/, ''),
    pace: provider === 'openai' ? createPace(clock) : null,
  };
}

/**
 * @param fallback optional { provider, apiKey, model, baseUrl } of a second service
 * @param now, sleep the clock the pacing runs on (the tests give their own)
 */
export function createAdvisor({
  provider = 'anthropic', apiKey, model, baseUrl, fallback = null, timeoutMs = 30000, fetchImpl = fetch,
  now = Date.now, sleep = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); }),
}) {
  const endpoints = [{ provider, apiKey, model, baseUrl }, ...(fallback ? [fallback] : [])].map((to) => endpoint(to, { now, sleep }));

  async function ask(to, system, prompt) {
    const openai = to.provider === 'openai';
    const res = await fetchImpl(`${to.baseUrl}${openai ? '/chat/completions' : '/v1/messages'}`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', ...(openai ? { authorization: `Bearer ${to.apiKey}` } : { 'x-api-key': to.apiKey, 'anthropic-version': '2023-06-01' }) },
      body: JSON.stringify(openai
        // a "reasoning" model (gpt-oss) spends part of max_tokens on thinking before it answers: leave it room, and ask for little thinking
        ? { model: to.model, max_tokens: MAX_OUTPUT, ...(/gpt-oss/i.test(to.model) ? { reasoning_effort: 'low' } : {}), messages: [{ role: 'system', content: system }, { role: 'user', content: prompt }] }
        : { model: to.model, max_tokens: 300, system, messages: [{ role: 'user', content: prompt }] }),
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!res.ok) {
      to.pace?.hold(retryAfter(res.headers.get('retry-after'), now()));
      throw Object.assign(new Error(`the advisor service answered ${res.status}`), { refused: true });
    }
    const data = await res.json();
    if (openai) return { text: String(data.choices?.[0]?.message?.content ?? ''), tokens: Number(data.usage?.total_tokens) };
    return { text: (data.content || []).filter((b) => b.type === 'text').map((b) => b.text).join('\n') };
  }

  /** The text of the reply: from the first service that answers. Throws when none does. */
  async function reply(system, prompt) {
    // about 3 characters to a token, a little for the framing, and all the output the call may use
    const estimate = Math.ceil((system.length + prompt.length) / 3) + 100 + MAX_OUTPUT;
    const failures = [];
    for (const [i, to] of endpoints.entries()) {
      const call = () => ask(to, system, prompt);
      // a "retry-after" is waited out only when there is no other service to ask: otherwise the fallback answers meanwhile
      const maxHold = i === endpoints.length - 1 ? MAX_HOLD_MS : 0;
      try {
        const answer = await (to.pace ? to.pace.run(estimate, maxHold, call) : call());
        return answer.text;
      } catch (e) {
        failures.push(e.message);
      }
    }
    throw new Error(failures.join('; the fallback: '));
  }

  return {
    async suggest({ script, type, payload }) {
      const card = CARDS.get(type)?.(payload, script);
      if (!card) return null;
      const json = jsonObject(await reply(card.system, card.prompt));
      return json ? card.read(json) : null;
    },
  };
}
