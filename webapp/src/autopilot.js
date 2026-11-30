/**
 * The advisor's hard limits. Auto-apply (opt-in: ADVISOR_AUTO_APPLY=1): whether a suggestion may answer its card by itself. What it answers belongs to that job
 * only - no rule is written, because only a person's answer is remembered. These limits hold whatever confidence the model gives: a card that fails one stays open.
 *
 *   question  one existing option that neither stops the run nor leaves data out, of a question that decides no number
 *   alias     one of the card's closest names, still in the master, that is the missing name written differently (sameName): another word, order, number or sign
 *             is another group. An answer saved earlier is held to this again before a run uses it (isLookalike)
 *   note      only "ignore", only for a note that can be silenced and is plainly administrative; never "explain" or "leave"
 *
 * The note limits (mayIgnore) also hold without auto-apply: the page never offers "No action needed" for a note that fails them.
 */

// an option that stops the run or leaves data out ("Stop", "Leave these rows out", "Ignore them", "Write the file without it", "None - ...")
const STOPS = /\b(stop|cancel|quit|abort|exit|leav|ignor|skip|drop|omit|exclud|remov|delet|discard)\w*|\bnone\s*-|\bnone of\b|\bwithout\b/i;

// a question that decides numbers (a rate, a slab, which column, row or cell), or reuses an earlier month's data: the project never guesses a rate, and neither may a model
const NUMBERS = /\b(rates?|pay-?outs?|pay-?ins?|po|pi|od|tp|commissions?|brokerage|premiums?|discount\w*|slabs?|reduc\w*|deduct\w*|columns?|rows?|cells?|bands?|values?|zero|blank|last month\w*|previous)\b|%|\bwrite\s+0\b/i;

// a note may be ignored by itself only when it is plainly administrative: a disclaimer, documents to send, whom to contact ...
const ADMIN = /\b(subject to change|reserves? the right|sole discretion|without (prior )?notice|errors? and omissions|e ?& ?o ?e|disclaimer|confidential|internal (use|circulation)|not (to )?be (shared|circulated|forwarded|distributed)|documents?|kyc|pan card|aadhaar|invoice|proof|photographs?|contact|help ?desk|relationship manager|quer(y|ies)|clarifications?|thank you)\b/i;
// ... and names nothing that could decide which rows or rates are right: a number or money, a vehicle or make, a place, or who is allowed what
const DECIDES = /[0-9%₹]|\b(rates?|pay\w*|po|pi|od|tp|commissions?|brokerage|premiums?|discount\w*|incentives?|rewards?|bonus\w*|deduct\w*|load(ing|ed)?|higher|lower\w*|increas\w*|reduc\w*|extra|additional|lakhs?|lacs?|crores?|rupees|rs|inr|slabs?|cc|gvw|ton(ne|nage)?s?|kgs?|seat\w*|age[ds]?|years?|vehicles?|models?|makes?|variants?|fuels?|diesel|petrol|cng|lpg|electric|ev|cars?|taxis?|trucks?|bus(es)?|two ?wheelers?|three ?wheelers?|scooters?|bikes?|motor ?cycles?|tw|pcv|gcv|tractors?|trailers?|tankers?|ambulances?|schools?|hazardous|tata|ashok|leyland|maruti|suzuki|hyundai|mahindra|honda|hero|bajaj|tvs|eicher|toyota|kia|piaggio|rtos?|clusters?|zones?|states?|city|cities|regions?|locations?|districts?|areas?|north|south|east|west|ncr|metro|segments?|categor(y|ies)|class(es)?|covers?|coverages?|idv|claims?|ncb|zd|nil ?dep\w*|break-? ?in|new|renewals?|rollovers?|used|declin\w*|block\w*|allow\w*|disallow\w*|includ\w*|exclu\w*|restrict\w*|prohibit\w*|eligib\w*|ineligib\w*|accept\w*|approv\w*|refer\w*|underwrit\w*|uw|applicab\w*|appl(y|ies|ied)|only|except\w*|unless|effective|valid\w*|minimum|maximum|min|max|above|below|upto|up to|less than|more than|limit\w*|conditions?)\b/i;
const STATE_CODES = /\b(AN|AP|AR|AS|BR|CG|CH|DD|DL|DN|GA|GJ|HP|HR|JH|JK|KA|KL|LA|LD|MH|ML|MN|MP|MZ|NL|OD|OR|PB|PY|RJ|SK|TG|TN|TR|TS|UA|UK|UP|WB)\b/;
const LONGEST_NOTE = 300;                       // a longer note says more than one thing: a person reads it

/** A note without a "grid note:" label or its list number. */
const bare = (text) => String(text ?? '').replace(/^\s*grid note:\s*/i, '').replace(/^\s*\(?(\d{1,2}|[a-z])[.)]\s+/i, '');
// a name as its words, numbers and signs, in order: a second spelling of it may change capitals and separators (space _ - . brackets) and nothing else
const spelling = (name) => (String(name).toLowerCase().match(/\d+(?:\.\d+)?|\p{L}+|[^\s_.()[\]-]/gu) || []).join(' ');
const sameName = (a, b) => spelling(a) === spelling(b);

/** An alias card auto-apply answered with another name (its limit once compared only the numbers): that answer is not applied any more. */
export const isLookalike = (card) => card.answer?.source === 'advisor' && !!card.answer.to && !sameName(card.payload.name, card.answer.to);

function pickFor(payload, s) {
  if (payload.kind !== 'choose' || payload.multi) return null;
  const option = payload.options.find((o) => o.n === s.answer?.pick?.[0]);
  if (!option || s.answer.pick.length !== 1 || STOPS.test(option.label)) return null;
  const asked = [payload.problem, payload.question, payload.short, ...payload.options.map((o) => o.label)].join('\n');
  return NUMBERS.test(asked) ? null : { pick: [option.n], labels: [option.label] };
}

function nameFor(payload, s, masters) {
  const fits = payload.closest.includes(s.to) && masters.has(payload.kind, s.to) && sameName(payload.name, s.to);
  return fits ? { to: s.to } : null;
}

/** Whether "No action needed" may be offered, or auto-applied, for this note card: it can be silenced and is plainly administrative. */
export function mayIgnore(payload) {
  if (payload.silenceable !== true) return false;
  const note = bare(payload.gridNote || payload.text);
  if (note.length > LONGEST_NOTE || !ADMIN.test(note)) return false;
  return ![note, bare(payload.text)].some((t) => DECIDES.test(t) || STATE_CODES.test(t));
}

function ignoreFor(payload, s) {
  return s.action === 'ignore' && mayIgnore(payload) ? { action: 'ignore', explanation: s.reason } : null;
}

/** The answer the advisor's suggestion may put on this open card by itself (marked source 'advisor'), or null: the person decides. */
export function autoAnswer(card, { threshold, masters } = {}) {
  const { payload, suggestion: s } = card;
  if (card.status !== 'open' || payload.noAuto || payload.invalid || s?.source !== 'advisor' || !(s.confidence >= Math.max(threshold, 0.8))) return null;
  let answer = null;
  if (card.type === 'question') answer = pickFor(payload, s);
  else if (card.type === 'alias') answer = nameFor(payload, s, masters);
  else if (card.type === 'note') answer = ignoreFor(payload, s);
  return answer && { ...answer, source: 'advisor' };
}
