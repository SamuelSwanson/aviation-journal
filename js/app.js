import { ENTRY_LISTS, PART_FIELDS, ITEM_FIELDS, partTotals, sum } from './schema.js';
import { UserError, applyOp, cleanJournal, maybeOpen } from './journal.js';
import { JournalFile, MemoryFolder } from './store.js';
import { Drive, googleSignIn, loadGoogle } from './drive.js';
import { GOOGLE_CLIENT_ID } from './config.js';
import { buildPrompt, readAnswer } from './ask.js';
import { workbook } from './xlsx.js';
import { readWorkbook } from './xlsx-read.js';
import { practiceJournal } from './practice.js';

const $ = (id) => document.getElementById(id);

/** Builds an element. Text is always set as text, never as HTML. */
function h(tag, props = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v == null || v === false) continue;
    if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k in el && k !== 'list') el[k] = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  el.append(...children.flat().filter((c) => c != null && c !== false));
  return el;
}
const button = (text, onclick, cls = '') => h('button', { type: 'button', className: cls, onclick }, text);

const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 60_000).toISOString().slice(0, 10); };
const showDate = (iso, opts = { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' }) => new Date(`${iso}T12:00:00`).toLocaleDateString('en-US', opts);
const shortDate = (iso) => showDate(iso, { month: 'short', day: 'numeric' });
const money = (n) => (n == null ? '' : n.toLocaleString('en-US', { style: 'currency', currency: 'USD' }));
const toLines = (s) => s.split('\n').map((l) => l.trim()).filter(Boolean);

let db;
let file = null; // the open journal
let drive = null; // set when it is in Google Drive
let tab = 'today';
let editing = null; // id being edited on the current tab, or 'new'
let search = '';

let toastTimer;
function toast(text) {
  $('toast').textContent = text;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $('toast').textContent = ''; }, 5000);
}

const explain = (error) => { if (!(error instanceof UserError)) console.error(error); toast(error.message); };

/** Saves one change. It is applied to the newest saved copy, so two devices don't undo each other. */
async function change(op, args, message = 'Saved', form = null) {
  toast('Saving…');
  try {
    db = await file.update((latest) => applyOp(latest, op, args));
    if (form) {
      drafts.delete(form.dataset.draft);
      delete form.dataset.draft;
      editing = null;
    }
    render();
    toast(message);
    return true;
  } catch (e) { render(); explain(e); return false; }
}

// Half-typed forms survive a redraw, for example when a task is ticked or chat saves something.
const drafts = new Map();
const formInputs = (form) => [...form.querySelectorAll('input, textarea')];
const isDirty = (form) => formInputs(form).some((i) => i.value !== i.defaultValue);
function keepDrafts() {
  for (const form of $('main').querySelectorAll('form[data-draft]')) {
    if (isDirty(form)) drafts.set(form.dataset.draft, formInputs(form).map((i) => i.value));
    else drafts.delete(form.dataset.draft);
  }
}
function restoreDrafts() {
  for (const form of $('main').querySelectorAll('form[data-draft]')) {
    const saved = drafts.get(form.dataset.draft);
    if (saved) formInputs(form).forEach((i, n) => { i.value = saved[n]; });
  }
}

function edit(id) {
  keepDrafts();
  if (editing) drafts.delete(editing);
  for (const form of $('main').querySelectorAll('form[data-draft]')) if (form.dataset.draft === editing) delete form.dataset.draft;
  editing = id;
  render();
}

/** A delete button that asks for a second tap. */
function deleteButton(text, action) {
  const b = button(text, () => {
    if (b.dataset.armed) return action();
    b.dataset.armed = '1';
    b.textContent = 'Tap again to delete';
  }, 'quiet danger');
  return b;
}

/** One form for every record type, built from the shared field list. */
function recordForm({ title, fields, record, onsave, ondelete }) {
  const inputs = {};
  const form = h('form', { className: 'card', onsubmit: async (e) => {
    e.preventDefault();
    const save = form.querySelector('.primary');
    save.disabled = true;
    await onsave(Object.fromEntries(fields.map((f) => [f.key, inputs[f.key].value])), form);
    save.disabled = false;
  } },
  h('h2', {}, title),
  h('div', { className: 'fields' }, fields.map((f) => {
    const value = record?.[f.key] ?? (f.type === 'date' ? today() : '');
    const input = f.type === 'long' ? h('textarea', { rows: f.rows ?? 2, placeholder: f.placeholder })
      : h('input', { type: f.type === 'date' ? 'date' : 'text', inputMode: ['money', 'number'].includes(f.type) ? 'decimal' : 'text', required: f.required });
    input.defaultValue = value;
    inputs[f.key] = input;
    return h('label', { className: f.type === 'long' ? 'long' : '' }, f.label, input);
  })),
  h('div', { className: 'row' }, h('button', { className: 'primary' }, 'Save'), editing && button('Cancel', () => edit(null)), h('span', { className: 'grow' }), ondelete && deleteButton('Delete', ondelete)));
  form.dataset.draft = editing ?? 'journal-entry';
  return form;
}

const listFields = (rows, placeholder) => ENTRY_LISTS.map((l) => ({ ...l, type: 'long', rows: rows ?? 2, placeholder }));
const linesOf = (values) => Object.fromEntries(ENTRY_LISTS.map(({ key }) => [key, toLines(values[key])]));

function taskItem(t) {
  const toggle = () => (t.closed ? change('reopenTask', { id: t.id }, 'Task reopened') : change('closeTask', { id: t.id, date: today() }, "Done. Added to today's journal."));
  return h('li', { className: t.closed ? 'done' : '' },
    h('label', {}, h('input', { type: 'checkbox', checked: Boolean(t.closed), onchange: toggle }), h('span', {}, t.text)),
    h('span', { className: 'muted' }, t.closed ? `done ${shortDate(t.closed)}` : `since ${shortDate(t.created)}`),
    !t.closed && deleteButton('Remove', () => change('deleteTask', { id: t.id }, 'Removed')));
}

function todayView() {
  const open = db.tasks.filter((t) => !t.closed).sort((a, b) => a.created.localeCompare(b.created));
  const closed = db.tasks.filter((t) => t.closed).sort((a, b) => b.closed.localeCompare(a.closed)).slice(0, 5);
  const input = h('input', { placeholder: 'Add a task', 'aria-label': 'Add a task', required: true });
  const now = db.entries.find((e) => e.date === today());
  return [
    h('section', { className: 'card' },
      h('h2', {}, `Open tasks (${open.length})`),
      open.length ? h('ul', { className: 'tasks' }, open.map(taskItem)) : h('p', { className: 'muted' }, 'Nothing open.'),
      h('form', { className: 'row', onsubmit: (e) => { e.preventDefault(); change('addTask', { text: input.value, date: today() }, 'Task added'); } },
        h('div', { className: 'grow' }, input), h('button', {}, 'Add')),
      closed.length > 0 && h('div', {}, h('h3', {}, 'Recently done'), h('ul', { className: 'tasks' }, closed.map(taskItem)))),
    recordForm({
      title: 'Add to the journal',
      fields: [{ key: 'date', label: 'Date', type: 'date', required: true }, ...listFields(3, 'One per line')],
      onsave: (v, form) => change('addToEntry', { date: v.date, ...linesOf(v) }, 'Added to the journal', form),
    }),
    now && entryCard(now),
    filesCard(),
  ];
}

function entryCard(e) {
  if (editing === e.id) {
    return recordForm({
      title: showDate(e.date),
      fields: listFields(6),
      record: Object.fromEntries(ENTRY_LISTS.map(({ key }) => [key, e[key].join('\n')])),
      onsave: (v, form) => change('editEntry', { id: e.id, rev: e.rev, ...linesOf(v) }, 'Saved', form),
    });
  }
  return h('article', { className: 'card entry' },
    h('div', { className: 'row' }, h('h2', { className: 'grow' }, showDate(e.date)), button('Edit', () => edit(e.id), 'quiet')),
    ENTRY_LISTS.filter(({ key }) => e[key].length).map(({ key, label }) => h('div', {}, h('h3', {}, label), h('ul', {}, e[key].map((l) => h('li', {}, l))))));
}

/** A search box above a list that filters without losing focus. */
function searchable(list, draw, extra) {
  const holder = h('div', {});
  holder.style.display = 'contents';
  const fill = () => {
    const words = search.toLowerCase().split(/\s+/).filter(Boolean);
    const hits = list.filter((r) => { const t = JSON.stringify(Object.values(r)).toLowerCase(); return words.every((w) => t.includes(w)); });
    holder.replaceChildren(...(hits.length ? hits.map(draw) : [h('p', { className: 'muted' }, 'Nothing found.')]));
  };
  const box = h('input', { type: 'search', placeholder: 'Search', 'aria-label': 'Search', defaultValue: search, oninput: (e) => { search = e.target.value; fill(); } });
  fill();
  return [h('div', { className: 'row' }, h('div', { className: 'grow' }, box), extra), holder];
}

function tableView({ list, fields, one, save, remove, card, top }) {
  const form = (record) => recordForm({
    title: record ? `Edit ${one}` : `New ${one}`, fields, record,
    onsave: (v, form) => change(save, { id: record?.id, record: v }, 'Saved', form),
    ondelete: record && (() => change(remove, { id: record.id }, 'Deleted')),
  });
  const newest = [...list].sort((a, b) => b.date.localeCompare(a.date));
  return [top, editing === 'new' && form(null), ...searchable(newest, (r) => (editing === r.id ? form(r) : card(r)), button(`Add ${one}`, () => edit('new'), 'primary'))];
}

const details = (...parts) => h('p', { className: 'muted' }, parts.filter(Boolean).join(' · '));
const recordCard = (r, title, ...body) => h('article', { className: 'card' },
  h('div', { className: 'row' }, h('h2', { className: 'grow' }, title), button('Edit', () => edit(r.id), 'quiet')), body);

function partCard(p) {
  const t = partTotals(p);
  const quote = (vendor, total, saved) => total != null && h('p', {}, `${vendor || 'Quote'}: ${money(total)}${saved == null ? '' : saved >= 0 ? `, saved ${money(saved)}` : `, paid ${money(-saved)} more`}`);
  return recordCard(p, p.part, details(showDate(p.date), p.vendor, p.type), h('p', {}, h('strong', {}, `Paid ${money(p.paid) || 'not set'}`)), quote(p.q1Vendor, t.q1Total, t.save1), quote(p.q2Vendor, p.q2Total, t.save2), p.notes && details(p.notes));
}

function itemCard(i) {
  const step = (by) => change('stepOnHand', { id: i.id, by }, 'Count updated');
  return recordCard(i, i.description, details(i.partNumber, i.alternate && `alternate ${i.alternate}`, i.vendor, showDate(i.date), i.unitPrice != null && `${money(i.unitPrice)} each`),
    h('div', { className: 'row' },
      h('button', { type: 'button', 'aria-label': `One less ${i.description}`, disabled: !i.onHand, onclick: () => step(-1) }, '−'),
      h('strong', {}, `${i.onHand ?? '?'} on hand`),
      h('button', { type: 'button', 'aria-label': `One more ${i.description}`, onclick: () => step(1) }, '+'),
      h('span', { className: 'muted' }, `of ${i.qty ?? '?'} bought${i.unit ? ` (${i.unit.toLowerCase()})` : ''}`)),
    i.notes && details(i.notes));
}

function partStats() {
  const stat = (label, n) => h('div', {}, h('strong', {}, money(n)), h('span', { className: 'muted' }, label));
  return h('section', { className: 'card' }, h('div', { className: 'stats' },
    stat('spent', sum(db.parts.map((p) => p.paid))),
    stat('saved vs. first quotes', sum(db.parts.map((p) => partTotals(p).save1)))));
}

const VIEWS = {
  today: ['Today', todayView],
  journal: ['Journal', () => searchable(db.entries, entryCard)],
  parts: ['Parts', () => tableView({ list: db.parts, fields: PART_FIELDS, one: 'purchase', save: 'savePart', remove: 'deletePart', card: partCard, top: partStats() })],
  inventory: ['Inventory', () => tableView({ list: db.inventory, fields: ITEM_FIELDS, one: 'item', save: 'saveItem', remove: 'deleteItem', card: itemCard })],
  chat: ['Ask ChatGPT', null],
};

function go(key) {
  if (editing) edit(null);
  tab = key;
  search = '';
  render();
  $('main').scrollTop = 0;
}

function render() {
  $('title').textContent = `${db.title} Journal`;
  $('tabs').replaceChildren(...Object.entries(VIEWS).map(([key, [label]]) => h('button', {
    type: 'button', className: key === 'chat' ? 'chat-tab' : '', 'aria-current': key === tab ? 'page' : null, onclick: () => go(key),
  }, key === 'chat' ? 'ChatGPT' : label)));
  document.body.classList.toggle('show-chat', tab === 'chat');
  const view = VIEWS[tab][1] ?? todayView;
  const { scrollTop } = $('main');
  keepDrafts();
  $('main').replaceChildren(...view().filter(Boolean));
  restoreDrafts();
  $('main').scrollTop = scrollTop;
}

// Files
function download(name, blob) {
  const link = h('a', { href: URL.createObjectURL(blob), download: name });
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 60_000);
}

/** Asks before doing something. Problems show in the dialog, so it can be tried again. */
function askFirst({ title, body, action, onaction, oncancel }) {
  const problem = h('p', { className: 'error', role: 'alert' });
  const go = button(action, async () => {
    go.disabled = true;
    problem.textContent = '';
    try { await onaction(); dialog.close(); } catch (e) { problem.textContent = e.message; }
    go.disabled = false;
  }, 'primary');
  const dialog = h('dialog', { onclose: () => { dialog.remove(); oncancel?.(); } },
    h('h2', {}, title), body, problem, h('div', { className: 'row' }, go, button('Cancel', () => dialog.close(), 'quiet')));
  document.body.append(dialog);
  dialog.showModal();
}

const count = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const contents = (x) => [count(x.entries.length, 'day'), count(x.parts.length, 'purchase'), count(x.inventory.length, 'inventory item'), count(x.tasks.length, 'task')].join(', ');

/** Shows what was found in a spreadsheet, and which unfinished lines were finished since. The rest become open tasks. */
function reviewWorkbook(book, done) {
  const tally = h('p', { className: 'muted', role: 'status' });
  const choices = book.hasTasks ? [] : maybeOpen(book, db).map((task) => ({ task, box: h('input', { type: 'checkbox', onchange: () => recount() }) }));
  const stillOpen = () => choices.filter((c) => !c.box.checked).map((c) => c.task);
  const recount = () => { tally.textContent = `${count(stillOpen().length, 'open task')} will be added.`; };
  const checkAll = (checked) => { for (const { box } of choices) box.checked = checked; recount(); };
  recount();
  askFirst({
    title: 'Import this spreadsheet?',
    action: 'Import',
    body: h('div', { className: 'stack' },
      h('p', {}, `Found ${contents(book)}. New records are added, and anything already in the journal is left alone.`),
      book.warnings.length > 0 && h('ul', { className: 'error' }, book.warnings.map((w) => h('li', {}, w))),
      choices.length > 0 && h('div', {}, h('h3', {}, 'Check anything you finished'), h('p', { className: 'muted' }, 'Anything left unchecked becomes an open task.'),
        h('div', { className: 'row' }, button('Check all', () => checkAll(true)), button('Uncheck all', () => checkAll(false)), tally),
        h('ul', { className: 'tasks' }, choices.map(({ task, box }) => h('li', {}, h('label', {}, box, h('span', {}, task.text)), h('span', { className: 'muted' }, shortDate(task.created))))))),
    onaction: async () => {
      const picked = { ...book, tasks: [...book.tasks, ...stillOpen()] };
      db = await file.update((latest) => applyOp(latest, 'importWorkbook', picked));
      done();
      toast(db.log.at(-1).text);
    },
  });
}

/** A backup replaces the journal, so ask first when there is something to replace. */
async function restoreBackup(journal, done) {
  const replace = async () => {
    db = await file.replace(journal);
    drafts.clear();
    done();
    toast(`Opened ${contents(journal)}.`);
  };
  if (!db) return replace();
  return askFirst({ title: 'Replace the journal?', action: 'Replace everything', onaction: replace,
    body: h('p', {}, `That backup has ${contents(journal)}. It replaces everything here. A copy of the current journal is saved in the backups folder first.`) });
}

function importButton(done, cls) {
  const input = h('input', { type: 'file', accept: '.xlsx,.json', hidden: true, onchange: async () => {
    const [picked] = input.files;
    input.value = '';
    if (!picked) return;
    try {
      if (/\.xlsx$/i.test(picked.name)) return reviewWorkbook(await readWorkbook(picked), done);
      let raw;
      try { raw = JSON.parse(await picked.text()); } catch { throw new UserError('Pick an Excel file (.xlsx) or a backup from this site (.json).'); }
      await restoreBackup(cleanJournal(raw), done);
    } catch (e) { explain(e); }
  } });
  return h('span', {}, button('Import Excel or backup', () => input.click(), cls), input);
}

const exportExcel = () => download(`Aircraft_Journal_${today()}.xlsx`, workbook(db));
const exportBackup = () => download(`aviation-journal-${today()}.json`, new Blob([JSON.stringify(db, null, 2)], { type: 'application/json' }));

function filesCard() {
  return h('section', { className: 'card' }, h('h2', {}, 'Import and export'),
    h('div', { className: 'row' }, importButton(render), button('Export Excel', exportExcel), button('Download backup', exportBackup)),
    h('p', { className: 'muted' }, drive ? 'The journal is kept in the "Aviation Journal" folder in your Google Drive, with a backup from each day it changed.' : 'Practice mode: nothing here is kept.'));
}

// ChatGPT
/** Shows what ChatGPT suggested saving. Every line can be unticked first. */
function showProposal(p) {
  const rows = [];
  const line = (key, label, item, text) => {
    const box = h('input', { type: 'checkbox', checked: true });
    rows.push({ key, item, box });
    return h('label', {}, box, h('span', {}, h('strong', {}, `${label}: `), text));
  };
  const summary = (fields, r) => fields.filter((f) => f.type !== 'date' && r[f.key]).map((f) => `${f.label} ${r[f.key]}`).join(', ');
  const name = (list, id, key) => db[list].find((x) => x.id === id)?.[key] ?? '';
  const lines = [
    ...ENTRY_LISTS.flatMap(({ key, label }) => p[key].map((t) => line(key, label, t, t))),
    ...p.closeTaskIds.map((id) => line('closeTaskIds', 'Close task', id, name('tasks', id, 'text'))),
    ...p.parts.map((r) => line('parts', 'Purchase', r, summary(PART_FIELDS, r))),
    ...p.inventory.map((r) => line('inventory', 'Inventory', r, summary(ITEM_FIELDS, r))),
    ...p.onHand.map((u) => line('onHand', 'Count', u, `${name('inventory', u.id, 'description')}: ${u.onHand} on hand`)),
  ];
  if (!lines.length) throw new UserError('There was nothing to save in that answer.');
  const date = h('input', { type: 'date', value: p.date });
  const finish = (text) => card.replaceChildren(h('p', { className: 'muted' }, text));
  const save = button('Save to journal', async () => {
    const picked = { date: date.value };
    for (const { key, item, box } of rows) if (box.checked) (picked[key] ??= []).push(item);
    save.disabled = true;
    if (await change('applyProposal', picked, 'Saved to the journal')) finish(`Saved for ${showDate(picked.date)}.`);
    save.disabled = false;
  }, 'primary');
  const card = h('div', { className: 'proposal' }, h('label', { className: 'date' }, h('span', {}, 'Date'), date), lines, h('div', { className: 'row' }, save, button('Discard', () => finish('Discarded.'), 'quiet')));
  $('proposals').replaceChildren(card);
  card.scrollIntoView({ block: 'nearest' });
}


async function copyForChatGPT(e) {
  e.preventDefault();
  const question = $('ask-input').value.trim();
  if (!question) return;
  try {
    await navigator.clipboard.writeText(buildPrompt(db, question, { everything: $('ask-all').checked }));
    $('ask-status').textContent = 'Copied. Open ChatGPT, paste it into a new chat, and send it.';
  } catch { $('ask-status').textContent = 'The browser did not allow copying. Tap the button again.'; }
}

function addAnswer(text) {
  try {
    showProposal(readAnswer(db, text));
    $('answer-input').value = '';
  } catch (e) { explain(e); }
}

$('ask-form').addEventListener('submit', copyForChatGPT);
$('answer-form').addEventListener('submit', (e) => { e.preventDefault(); addAnswer($('answer-input').value); });
$('ask-hints').append(...["What's still open?", 'What changed this week?', 'How much have I saved on parts?'].map((t) => button(t, () => { $('ask-input').value = t; })));
$('export').addEventListener('click', exportExcel);
$('sign-out').addEventListener('click', () => location.replace(location.pathname));

// Opening the journal
function welcome(...content) {
  document.body.classList.add('signed-out');
  $('main').replaceChildren(h('section', { className: 'card welcome' }, h('h2', {}, 'Aviation Journal'), ...content));
}

function start() {
  document.body.classList.remove('signed-out');
  render();
}

/** Google's sign-in lasts about an hour. Asking again needs a tap, so this shows a button. */
const askToReconnect = (d) => new Promise((resolve, reject) => {
  askFirst({ title: 'Reconnect to Google Drive', action: 'Reconnect',
    body: h('p', {}, 'Google signs you out after about an hour. Reconnect to keep going. Nothing you typed is lost.'),
    onaction: async () => { await d.signIn(); resolve(); },
    oncancel: () => reject(new UserError('Not saved: the journal is not connected to Google Drive.')) });
});

async function openDrive() {
  const d = new Drive({ signIn: () => googleSignIn(GOOGLE_CLIENT_ID), askToReconnect });
  await d.signIn();
  welcome(h('p', {}, 'Opening your journal…'));
  const opened = new JournalFile(await d.openFolder());
  const found = await opened.load();
  drive = d;
  file = opened;
  if (found) { db = found; return start(); }
  welcome(h('p', {}, 'You are signed in, and there is no journal in this Google Drive yet. Import your spreadsheet or a file someone sent you, or start empty.'),
    h('div', { className: 'row' }, importButton(start, 'primary'),
      button('Start empty', async () => { try { db = await file.update((x) => x); start(); } catch (e) { explain(e); } }, 'quiet')));
}

async function practice() {
  file = new JournalFile(new MemoryFolder());
  db = await file.replace(practiceJournal(today()));
  start();
}

function signInPage() {
  const signIn = button('Sign in with Google', async () => {
    signIn.disabled = true;
    try { await openDrive(); } catch (e) { signInPage(); explain(e); }
  }, 'primary');
  if (GOOGLE_CLIENT_ID) loadGoogle().catch(explain);
  welcome(h('p', {}, GOOGLE_CLIENT_ID ? 'Your journal is kept in your own Google Drive. This page can only see files it created there.' : 'Google sign-in is not set up yet. You can look around with made-up records.'),
    h('div', { className: 'row' }, GOOGLE_CLIENT_ID && signIn, button('Try it with made-up records', () => practice().catch(explain), 'quiet')));
}

// Pick up changes from the other device when coming back, unless something is being typed.
document.addEventListener('visibilitychange', async () => {
  if (document.hidden || !drive || drive.expired || !db || editing || isDirty($('main'))) return;
  try { db = await file.load() ?? db; render(); } catch (e) { explain(e); }
});

signInPage();
