// The approval queue (#/queue): one decision covers every row that carries the same note or name.
// The page sends only an item's id and your choice; tools/approval reads the item again and alone writes anything. Built with DOM calls, never innerHTML.

const KIND_LABEL = { note: 'Flagged note', name: 'Name not in the master', question: 'Question', standing_review: 'Standing reason', qa: "Testers' change" };
// why a note is never decided from its words alone (tools\wording_proposer\guards.py)
const RISK = { rate: 'rates', change: 'a change', math: 'numbers or limits', layout: 'vehicle, place or cover conditions', date: 'dates' };
const STATUS_LABEL = { permanent: 'Permanent rule', keep_flagged: 'Kept flagged', one_off: 'This month only', escalated: 'Waiting for code', settled: 'Settled' };
const BUTTON = { permanent: 'Approve as permanent rule', keep_flagged: 'Keep flagged', one_off: 'This month only', escalate: 'Escalate to code' };
const MEANS = [
  ['Approve as permanent rule', 'every later run applies it: a note is not flagged again, a name is mapped.'],
  ['Keep flagged', "remembered: the rows stay flagged and you are not asked again (for a testers' change: it was their slip)."],
  ['This month only', 'applies to this run only; nothing is remembered.'],
  ['Escalate to code', 'stays flagged and is listed as waiting for a converter change.'],
];

export function createQueueView({ h, api, toast, busy, chip, num, fill, errorBox, scopeLabel, loadScripts, badge }) {
  const head = h('div');
  const finder = h('div');
  const list = h('div');
  const node = h('div', { class: 'queue', hidden: true }, head, finder, list);
  const cards = new Map();                       // item id -> the element that shows it
  const slots = new Map();                       // item id -> where its card shows past rulings
  let similar = {};                              // item id -> past rulings, as last read
  const offLine = h('p', { class: 'small muted', hidden: true });
  let counted = null;
  let show = 'pending';
  let seq = 0;

  const differsText = (d) => (d.order ? 'the same numbers and words in a different order'
    : [d.here.length ? `here: ${d.here.join(' ')}` : null, d.there.length ? `in that ruling: ${d.there.join(' ')}` : null].filter(Boolean).join('  |  '));

  /** One past ruling, to read. It has no button on purpose: the choice is made on the card, never copied from here. */
  const ruling = (r) => h('div', { class: 'past' },
    h('div', { class: 'small' }, h('strong', null, r.ruling), h('span', { class: 'muted' }, ` - ${[r.insurer === '*' ? 'Every insurer' : r.insurer, r.date].filter(Boolean).join(' - ')}`)),
    h('div', { class: 'small' }, r.text),
    r.explanation ? h('div', { class: 'small muted' }, `Said then: ${r.explanation}`) : null,
    r.differs ? h('div', { class: 'differs' }, h('strong', null, 'DIFFERS'), ` ${differsText(r.differs)}`) : null);

  function fillSimilar(id) {
    const slot = slots.get(id);
    const rows = similar[id] || [];
    if (slot) fill(slot, rows.length ? h('details', { open: true }, h('summary', null, `Similar past rulings (${rows.length}) - to read, nothing is applied`), rows.map(ruling)) : null);
  }

  async function loadSimilar() {
    const mine = seq;
    try {
      const r = await api('/queue/similar');
      if (mine !== seq) return;
      similar = r.similar || {};
      for (const id of slots.keys()) fillSimilar(id);
      offLine.textContent = r.note ? `Past rulings are matched by words only: ${r.note}.` : '';
      offLine.hidden = !r.note;
    } catch (e) {
      toast(`Past rulings could not be read: ${e.message}`, true);
    }
  }

  function buildFinder() {
    const q = h('input', { type: 'search', placeholder: 'Search rules and standing notes', 'aria-label': 'Search rules and standing notes', autocomplete: 'off' });
    const modes = [['hybrid', 'Hybrid'], ['word', 'Word only'], ['meaning', 'Meaning only']].map(([value, label]) => {
      const box = h('input', { type: 'radio', name: 'search-mode', value, checked: value === 'hybrid' });
      return { box, node: h('label', { class: 'inline' }, box, label) };
    });
    const out = h('div', { class: 'found' });
    const go = h('button', { type: 'submit', class: 'small' }, 'Search');
    const form = h('form', { class: 'row' }, q, go, modes.map((m) => m.node));
    q.addEventListener('input', () => { if (!q.value.trim()) fill(out); });
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      if (!q.value.trim()) return fill(out);
      return busy(go, async () => {
        const r = await api('/queue/search', { method: 'POST', body: { q: q.value.trim(), mode: modes.find((m) => m.box.checked).box.value } });
        const how = `${r.mode} search${r.note ? `; meaning search is off: ${r.note}` : ''}`;
        fill(out, h('p', { class: 'small muted' }, `${r.results.length ? `${num(r.results.length)} shown` : 'Nothing matches'} of ${num(r.total)} entries (${how}).`), r.results.map(ruling));
      });
    });
    fill(finder, h('div', { class: 'panel' }, form, offLine, out));
  }

  const converter = (item) => (item.script ? scopeLabel(`script:${item.script}`) : item.insurer === '*' ? 'Every insurer' : item.insurer);
  const rowsLine = (item) => (item.rows === null || item.rows === undefined ? null : `1 decision covers ${num(item.rows)} row${item.rows === 1 ? '' : 's'}`);

  const top = (item) => h('div', { class: 'row spread' },
    h('div', { class: 'row tight' }, chip(KIND_LABEL[item.kind] || item.kind, item.kind === 'question' ? 'needs_input' : ''), h('span', { class: 'small muted' }, [converter(item), item.month].filter(Boolean).join(' - '))),
    rowsLine(item) ? h('strong', null, rowsLine(item)) : null);

  /** What helps to decide: the grid's own words, the testers' evidence, a proposal. */
  function context(item) {
    const out = [];
    const line = (text) => out.push(h('p', { class: 'small muted' }, text));
    if (item.kind === 'note') {
      const grid = [...new Set(Object.values(item.grid_notes || {}).filter(Boolean))];
      if (grid.length) line(`The grid says: ${grid.join(' | ')}`);
      if (item.wordings.length > 1) out.push(h('details', null, h('summary', null, `${item.wordings.length} wordings that differ only in numbers`), h('ul', null, item.wordings.map((w) => h('li', null, w)))));
      if (item.risk && item.risk.length) out.push(h('div', { class: 'banner warn' }, `Read it twice before silencing it: it has wording about ${item.risk.map((r) => RISK[r] || r).join(', ')}.`));
      if (!item.from_grid) line('The converter raised this flag itself: silencing it also hides the same wording in every later run, so it may switch off a check.');
      if (item.folds && item.folds.length) out.push(h('div', { class: 'banner warn' }, `A rule made here also applies to the same words with other ${item.folds.join(' or other ')}: the converters ignore those when they match.`));
    }
    if (item.kind === 'name') line(`Column ${item.column}.${item.hint ? ` The converter says the master spells it '${item.hint}'.` : ''}`);
    if (item.kind === 'question' && item.question.problem && item.question.problem !== item.title) line(item.question.problem);
    if (item.kind === 'qa') {
      line(`Checked against the grid: ${item.verdict || 'not judged'}.${item.why ? ` ${item.why}` : ''}`);
      if (item.rename) line(`A rename in ${item.rename.column}: '${item.rename.from}' becomes '${item.rename.to}'.`);
      else line(`It needs a converter change: ${item.needs_code_because || 'it is not a rename'}.`);
      if (item.evidence) line(`Evidence: ${item.evidence}`);
      if (item.playbook) line(`Playbook: ${item.playbook}`);
      if (item.sheet_decision) line(`The testers' sheet says: ${item.sheet_decision}${item.sheet_note ? ` (${item.sheet_note})` : ''}. It is not applied until you choose.`);
    }
    const p = item.proposal;
    if (p) {
      const why = p.explanation || (p.reasons || []).filter((r) => !String(r).startsWith('risk:')).map((r) => String(r).replace(/_/g, ' ')).join(', ');
      const what = p.tier === 'escalate_to_code' ? 'needs a code change' : `${String(p.action || '').replace(/_/g, ' ')}${p.data && p.data.to ? ` -> ${p.data.to}` : ''} (${p.tier || 'no'} confidence)`;
      out.push(h('div', { class: 'suggest' }, chip(p.model ? 'Local model' : 'Rules', 'mem'), `Proposal: ${what}${why ? ` - ${why}` : ''}`));
    }
    return out;
  }

  /** The master group(s) a name stands for: chosen from the master, never typed freely into a rule. */
  function nameChooser(item) {
    const chosen = [];
    const chosenBox = h('div', { class: 'pills' });
    const results = h('div', { class: 'pills' });
    const paint = () => fill(chosenBox, chosen.map((n, i) => h('button', { type: 'button', class: 'small', title: 'Remove', onclick: () => { chosen.splice(i, 1); paint(); } }, `${n}  x`)));
    const add = (name) => {
      if (!chosen.includes(name)) chosen.push(name);
      paint();
    };
    const search = h('input', { type: 'search', placeholder: 'Search the master', autocomplete: 'off', 'aria-label': 'Search the master' });
    let timer = null;
    search.addEventListener('input', () => {
      clearTimeout(timer);
      timer = setTimeout(async () => {
        if (!search.value.trim()) return fill(results);
        try {
          const r = await api(`/masters/search?kind=${item.name_kind}&q=${encodeURIComponent(search.value)}`);
          if (!r.loaded) return fill(results, h('span', { class: 'muted' }, 'The master lists could not be read on the server.'));
          return fill(results, r.names.length ? r.names.map((n) => h('button', { type: 'button', onclick: () => add(n) }, n)) : h('span', { class: 'muted' }, 'No such group in the master.'));
        } catch (e) {
          return toast(e.message, true);
        }
      }, 220);
    });
    const near = item.near && item.near.length ? h('div', { class: 'pills' }, h('span', { class: 'small muted' }, 'Closest:'), item.near.map((n) => h('button', { type: 'button', onclick: () => add(n) }, n))) : null;
    return { node: h('div', null, h('label', null, 'Which master group does it stand for?'), chosenBox, near, search, results), value: () => chosen.join(',') };
  }

  function answerInput(item) {
    const q = item.question;
    if (q.kind === 'text') {
      const text = h('input', { type: 'text', 'aria-label': 'Your answer', autocomplete: 'off' });
      return { node: h('div', null, h('label', null, 'Your answer'), text), value: () => ({ text: text.value }) };
    }
    const picks = (q.options || []).map((o) => ({ o, box: h('input', { type: q.multi ? 'checkbox' : 'radio', name: `q-${item.id}` }) }));
    return { node: h('div', null, picks.map(({ o, box }) => h('label', { class: 'opt' }, box, h('span', null, o.label)))), value: () => ({ pick: picks.filter((p) => p.box.checked).map((p) => p.o.n) }) };
  }

  function pendingCard(item) {
    const note = h('textarea', { placeholder: 'Your note (kept with the choice)', 'aria-label': 'Your note' });
    let value = () => null;
    let input = null;
    if (item.kind === 'note') {
      const how = h('select', { 'aria-label': 'What the permanent rule says' }, h('option', { value: 'ignore' }, 'As a rule: no action needed'), h('option', { value: 'explain' }, 'As a rule: explained by your note'));
      input = how;
      value = () => ({ how: how.value });
    } else if (item.kind === 'name') {
      const chooser = nameChooser(item);
      input = chooser.node;
      value = chooser.value;
    } else if (item.kind === 'question') {
      const answer = answerInput(item);
      input = answer.node;
      value = answer.value;
    }
    const scope = ['note', 'name', 'question'].includes(item.kind)
      ? h('select', { 'aria-label': 'Where the rule applies' }, h('option', { value: 'script' }, `For ${converter(item)} only`), h('option', { value: 'insurer' }, `For every ${item.insurer} converter`))
      : null;
    const label = (action) => (item.kind === 'qa' && action === 'keep_flagged' ? "Tester's slip (keep ours)" : BUTTON[action]);
    const buttons = Object.keys(BUTTON).map((action) => {
      const why = item.actions && item.actions[action];
      const b = h('button', { type: 'button', class: action === 'permanent' ? 'primary' : '', disabled: !!why, title: why || null }, label(action));
      b.addEventListener('click', () => busy(b, async () => {
        await api('/queue/decide', { method: 'POST', body: { item: item.id, action, value: value(), note: note.value.trim(), scope: scope ? scope.value : 'script' } });
        toast('Saved.');
        await refresh([item.id]);
      }));
      return b;
    });
    const refused = [...new Set(Object.values(item.actions || {}).filter(Boolean))];
    const slot = h('div');
    slots.set(item.id, slot);
    fillSimilar(item.id);
    return h('div', { class: 'panel need' }, top(item), h('div', { class: 'note-text' }, item.title), context(item), slot, input,
      h('div', { class: 'grid2' }, note, scope), h('div', { class: 'row' }, buttons), refused.map((r) => h('p', { class: 'small muted' }, `Not offered: ${r}.`)));
  }

  function decidedCard(item) {
    let undo = null;
    if (item.undoable) {
      undo = h('button', { type: 'button', class: 'small' }, 'Undo');
      undo.addEventListener('click', () => busy(undo, async () => {
        await api('/queue/undo', { method: 'POST', body: { item: item.id } });
        toast('Taken back.');
        await refresh([item.id]);
      }));
    }
    return h('div', { class: 'panel done' }, top(item), h('div', { class: 'note-text' }, item.title),
      h('div', { class: 'row' }, chip(STATUS_LABEL[item.status] || item.status, item.status === 'escalated' ? 'needs_input' : 'ok'),
        h('span', { class: 'small muted' }, [item.detail, item.decided_by].filter(Boolean).join(' - ')), undo));
  }

  /** A standing reason waiting for review is one line to tick: many are cleared with one reason. */
  const standingRow = (item) => h('label', { class: 'opt' }, h('input', { type: 'checkbox' }),
    h('span', null, item.title, h('span', { class: 'small muted' }, ` - ${converter(item)}${item.reason ? ` - recorded: ${item.reason}` : ''}`)));

  const cardFor = (item) => {
    if (item.status !== 'pending') return decidedCard(item);
    return item.kind === 'standing_review' ? standingRow(item) : pendingCard(item);
  };
  const place = (item) => {
    const el = cardFor(item);
    cards.set(item.id, el);
    return el;
  };

  function standingSection(items) {
    const reason = h('textarea', { placeholder: 'Why the ticked notes need no action', 'aria-label': 'Reason for the ticked notes' });
    const rows = items.map(place);
    const box = (id) => cards.get(id) && cards.get(id).querySelector('input[type=checkbox]');
    const tickAll = h('button', { type: 'button', class: 'small' }, 'Tick all');
    tickAll.addEventListener('click', () => {
      const boxes = items.map((i) => box(i.id)).filter(Boolean);
      const on = !boxes.every((b) => b.checked);
      boxes.forEach((b) => { b.checked = on; });
    });
    const send = (button, action) => button.addEventListener('click', () => busy(button, async () => {
      const ids = items.filter((i) => box(i.id) && box(i.id).checked).map((i) => i.id);
      if (!ids.length) throw new Error('Tick at least one note.');
      const r = await api('/queue/bulk', { method: 'POST', body: { items: ids, action, value: reason.value.trim(), note: reason.value.trim() } });
      for (const f of r.failed) toast(f.error, true);
      if (r.done.length) toast(`${r.done.length} saved.`);
      await refresh(ids);
    }));
    const approve = h('button', { type: 'button', class: 'primary' }, 'Approve ticked (no action needed)');
    const escalate = h('button', { type: 'button' }, 'Escalate ticked to code');
    send(approve, 'permanent');
    send(escalate, 'escalate');
    return h('div', null, h('h2', null, `Standing reasons never reviewed (${items.length})`),
      h('p', { class: 'small muted' }, 'The converters already leave these notes unflagged in their own code, but no person has said why that is right. Approve the ones that are, or escalate the ones that should be flagged: only a code change can flag them.'),
      h('div', { class: 'panel need' }, h('div', { class: 'row spread' }, h('strong', null, 'Tick, give one reason, approve'), tickAll), rows, reason, h('div', { class: 'row' }, approve, escalate)));
  }

  function setCounts(data) {
    badge(data.counts.pending);
    const done = data.total - data.counts.pending;
    if (counted) counted.textContent = `${num(data.counts.pending)} waiting - ${num(done)} decided or settled`;
  }

  function paintHead(data) {
    const toggle = h('input', { type: 'checkbox', checked: show === 'all' });
    toggle.addEventListener('change', () => {
      show = toggle.checked ? 'all' : 'pending';
      load();
    });
    counted = h('strong', null);
    fill(head, h('h1', null, 'Approvals'),
      h('p', { class: 'sub' }, 'One decision covers every row with the same note or name. Nothing changes until you press a button; the next run applies it.'),
      h('div', { class: 'row spread' }, counted, h('div', { class: 'row' }, h('label', { class: 'inline' }, toggle, 'Show decided and settled'), h('button', { type: 'button', class: 'small', onclick: () => load() }, 'Refresh'))),
      h('details', null, h('summary', null, 'What the four buttons do'), h('ul', null, MEANS.map(([name, text]) => h('li', null, h('strong', null, name), `: ${text}`)))),
      data.warnings.length ? h('div', { class: 'banner warn' }, h('div', null, data.warnings.map((w) => h('div', null, w)))) : null,
      data.runs.length ? h('details', null, h('summary', null, `Monthly runs (${data.runs.length})`), h('ul', null, data.runs.map((r) => h('li', null,
        `${scopeLabel(`script:${r.script}`)} ${r.month}: ${String(r.status || '').replace(/_/g, ' ')}${r.rows === null || r.rows === undefined ? '' : `, ${num(r.rows)} rows, ${num(r.flagged)} flagged`}. `,
        h('code', null, `python run_month.py ${r.insurer} --script ${r.script} --resume`))))) : null);
    setCounts(data);
  }

  function paintList(data) {
    cards.clear();
    slots.clear();
    const standing = data.items.filter((i) => i.kind === 'standing_review' && i.status === 'pending');
    const others = data.items.filter((i) => !standing.includes(i));
    fill(list, others.map(place), standing.length ? standingSection(standing) : null,
      data.items.length ? null : h('div', { class: 'panel empty' }, show === 'all' ? 'Nothing yet. Run run_month.py on a grid, or ingest the testing team\'s corrections.' : 'Nothing is waiting for you.'));
  }

  /** After a choice: only the cards that changed are drawn again, so what you typed on the others stays. */
  async function refresh(ids) {
    const data = await api('/queue?show=all');
    let unread = false;
    for (const id of ids) {
      const old = cards.get(id);
      if (!old) continue;
      const item = data.items.find((i) => i.id === id);
      slots.delete(id);
      if (item) old.replaceWith(place(item));
      else {
        old.remove();
        cards.delete(id);
      }
      unread = unread || (slots.has(id) && !(id in similar));
    }
    setCounts(data);
    if (unread) loadSimilar();                   // an undone card is pending again and has no rulings yet
  }

  async function load() {
    const mine = ++seq;
    if (!list.childElementCount) fill(list, h('div', { class: 'panel muted' }, 'Reading the queue...'));
    try {
      await loadScripts();
      const data = await api(`/queue?show=${show}`);
      if (mine !== seq) return;
      paintHead(data);
      if (!finder.childElementCount) buildFinder();
      paintList(data);
      loadSimilar();                             // not awaited: the queue is usable while the rulings are read
    } catch (e) {
      if (mine === seq) fill(list, errorBox(e.message, load));
    }
  }

  return {
    node,
    load,
    /** The number on the "Approvals" link, without painting the queue. */
    async peek() {
      try {
        badge((await api('/queue')).counts.pending);
      } catch {
        badge(0);
      }
    },
    reset() {
      seq += 1;
      show = 'pending';
      cards.clear();
      slots.clear();
      similar = {};
      fill(head);
      fill(finder);
      fill(list);
      badge(0);
    },
  };
}
