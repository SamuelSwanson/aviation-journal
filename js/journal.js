// The rules of the journal: what it holds and every change that can be made to it.
import { ENTRY_LISTS, PART_FIELDS, ITEM_FIELDS } from './schema.js';

const KEEP_LOG = 500;
const MAX_TEXT = 4000;

/** A problem to show the person as it is. */
export class UserError extends Error {}

export function localDate(d = new Date()) {
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function cleanText(v, label = 'Text') {
  if (v == null) return '';
  if (typeof v !== 'string') throw new UserError(`${label} must be text.`);
  const t = v.trim();
  if (t.length > MAX_TEXT) throw new UserError(`${label} is too long.`);
  return t;
}

function cleanDate(v) {
  const ok = typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v);
  const d = ok ? new Date(`${v}T00:00:00Z`) : null;
  if (!d || Number.isNaN(+d) || d.toISOString().slice(0, 10) !== v) throw new UserError('Pick a valid date.');
  return v;
}

function cleanNumber(v, label) {
  if (v == null || v === '') return null;
  const n = typeof v === 'number' ? v : Number(String(v).replace(/[$,%\s]/g, '') || NaN);
  if (!Number.isFinite(n) || n < 0) throw new UserError(`${label} must be a number, zero or more.`);
  return n;
}

function cleanList(v) {
  if (v == null) return [];
  if (!Array.isArray(v) || v.length > 200) throw new UserError('That list is not valid.');
  return v.map((x) => cleanText(x).replace(/^[•*-]\s+/, '')).filter(Boolean);
}

export function cleanRecord(fields, input) {
  if (!input || typeof input !== 'object') throw new UserError('Nothing to save.');
  const out = {};
  for (const f of fields) {
    const v = input[f.key];
    if (f.type === 'date') out[f.key] = cleanDate(v);
    else if (f.type === 'money' || f.type === 'number') out[f.key] = cleanNumber(v, f.label);
    else out[f.key] = cleanText(v, f.label);
    if (f.required && !out[f.key]) throw new UserError(`${f.label} is required.`);
  }
  return out;
}

const same = (a, b) => a.trim().toLowerCase().replace(/[.\s]+$/, '') === b.trim().toLowerCase().replace(/[.\s]+$/, '');
const addUnique = (list, text) => { if (!list.some((x) => same(x, text))) list.push(text); };

function find(list, id, what) {
  const x = list.find((r) => r.id === id);
  if (!x) throw new UserError(`That ${what} no longer exists. Refresh and try again.`);
  return x;
}

function entryFor(db, date) {
  let e = db.entries.find((x) => x.date === date);
  if (!e) {
    e = { id: crypto.randomUUID(), date, rev: 0, done: [], unfinished: [], planned: [] };
    db.entries.push(e);
  }
  return e;
}

function addTask(db, text, date, log) {
  if (db.tasks.some((t) => !t.closed && same(t.text, text))) return;
  db.tasks.push({ id: crypto.randomUUID(), text, created: date, closed: null });
  log(`Task added: ${text}`);
}

function closeTask(db, id, date, log) {
  const t = find(db.tasks, id, 'task');
  if (t.closed) return null;
  t.closed = date;
  log(`Task closed: ${t.text}`);
  return t;
}

/** Adds lines to a day. Unfinished and to-do lines also become open tasks. */
function appendEntry(db, { date, ...lists }, log) {
  const clean = Object.fromEntries(ENTRY_LISTS.map(({ key }) => [key, cleanList(lists[key])]));
  if (!ENTRY_LISTS.some(({ key }) => clean[key].length)) return false;
  const e = entryFor(db, cleanDate(date));
  for (const { key } of ENTRY_LISTS) for (const line of clean[key]) addUnique(e[key], line);
  e.rev++;
  for (const line of [...clean.unfinished, ...clean.planned]) addTask(db, line, date, log);
  log(`Journal ${date}: added ${ENTRY_LISTS.filter(({ key }) => clean[key].length).map(({ key, label }) => `${clean[key].length} ${label.toLowerCase()}`).join(', ')}`);
  return true;
}

/** Builds the save and delete actions for a simple table (parts, inventory). */
function tableOps(list, fields, nameKey, what) {
  const save = (db, { id, record }, log) => {
    const clean = cleanRecord(fields, record);
    if (id) Object.assign(find(db[list], id, what), clean);
    else db[list].push({ id: crypto.randomUUID(), ...clean });
    log(`${what} ${id ? 'updated' : 'added'}: ${clean[nameKey]}`);
  };
  const remove = (db, { id }, log) => {
    const r = find(db[list], id, what);
    db[list] = db[list].filter((x) => x !== r);
    log(`${what} deleted: ${r[nameKey]}`);
  };
  return { save, remove };
}

/** Adds records that aren't there yet. Two identical rows in a file, such as two of the same wheel, both count. */
function addMissing(list, records, keys) {
  const print = (r) => JSON.stringify(keys.map((k) => (typeof r[k] === 'string' ? r[k].toLowerCase() : r[k])));
  const have = new Map();
  for (const r of list) have.set(print(r), (have.get(print(r)) ?? 0) + 1);
  for (const r of records) {
    const left = have.get(print(r)) ?? 0;
    if (left) have.set(print(r), left - 1);
    else list.push({ id: crypto.randomUUID(), ...r });
  }
}

/** Unfinished and to-do lines that are new to the journal and were never written down as done, newest first. */
export function maybeOpen(book, db) {
  const known = [
    ...book.entries.flatMap((e) => e.done ?? []),
    ...(db?.entries ?? []).flatMap((e) => ENTRY_LISTS.flatMap(({ key }) => e[key])),
    ...(db?.tasks ?? []).map((t) => t.text),
  ];
  const found = [];
  for (const e of [...book.entries].sort((a, b) => b.date.localeCompare(a.date))) {
    for (const text of [...(e.unfinished ?? []), ...(e.planned ?? [])]) {
      if (![...known, ...found.map((f) => f.text)].some((x) => same(x, text))) found.push({ text, created: e.date });
    }
  }
  return found;
}

const parts = tableOps('parts', PART_FIELDS, 'part', 'Part purchase');
const items = tableOps('inventory', ITEM_FIELDS, 'description', 'Inventory item');

function setOnHand(db, { id, onHand }, log) {
  const it = find(db.inventory, id, 'inventory item');
  const n = cleanNumber(onHand, 'On hand');
  if (n == null) throw new UserError('On hand must be a number.');
  log(`On hand for ${it.description}: ${it.onHand ?? 'not set'} to ${n}`);
  it.onHand = n;
}

const OPS = {
  addToEntry(db, args, log) {
    if (!appendEntry(db, args, log)) throw new UserError('Write at least one line first.');
  },
  editEntry(db, { id, rev, ...lists }, log) {
    const e = find(db.entries, id, 'entry');
    if (e.rev !== rev) throw new UserError('This day was changed on another device. Refresh and edit again.');
    for (const { key } of ENTRY_LISTS) e[key] = cleanList(lists[key]);
    e.rev++;
    if (!ENTRY_LISTS.some(({ key }) => e[key].length)) db.entries = db.entries.filter((x) => x !== e);
    log(`Journal ${e.date}: edited`);
  },
  addTask(db, { text, date }, log) {
    const t = cleanText(text);
    if (!t) throw new UserError('Write the task first.');
    addTask(db, t, cleanDate(date), log);
  },
  // Ticking a task also writes it into that day's work done.
  closeTask(db, { id, date }, log) {
    const t = closeTask(db, id, cleanDate(date), log);
    if (!t) return;
    const e = entryFor(db, date);
    addUnique(e.done, t.text);
    e.rev++;
  },
  reopenTask(db, { id }, log) {
    const t = find(db.tasks, id, 'task');
    const e = db.entries.find((x) => x.date === t.closed);
    if (e) {
      e.done = e.done.filter((x) => !same(x, t.text));
      e.rev++;
      if (!ENTRY_LISTS.some(({ key }) => e[key].length)) db.entries = db.entries.filter((x) => x !== e);
    }
    t.closed = null;
    log(`Task reopened: ${t.text}`);
  },
  deleteTask(db, { id }, log) {
    const t = find(db.tasks, id, 'task');
    db.tasks = db.tasks.filter((x) => x !== t);
    log(`Task removed without doing it: ${t.text}`);
  },
  savePart: parts.save,
  deletePart: parts.remove,
  saveItem: items.save,
  deleteItem: items.remove,
  stepOnHand(db, { id, by }, log) {
    const it = find(db.inventory, id, 'inventory item');
    setOnHand(db, { id, onHand: Math.max(0, (it.onHand ?? 0) + by) }, log);
  },
  // Adds what a spreadsheet holds and the journal doesn't, so importing the same file twice adds nothing.
  importWorkbook(db, book, log) {
    const before = [db.entries, db.tasks, db.parts, db.inventory].map((l) => l.length);
    let lines = 0;
    if (book.title && db.title === emptyJournal().title) db.title = cleanText(book.title);
    for (const day of book.entries) {
      const e = entryFor(db, cleanDate(day.date));
      const count = () => ENTRY_LISTS.reduce((t, { key }) => t + e[key].length, 0);
      const had = count();
      for (const { key } of ENTRY_LISTS) for (const line of cleanList(day[key])) addUnique(e[key], line);
      if (count() > had) { lines += count() - had; e.rev++; }
    }
    db.entries = db.entries.filter((e) => ENTRY_LISTS.some(({ key }) => e[key].length));
    addMissing(db.parts, book.parts.map((r) => cleanRecord(PART_FIELDS, r)), ['date', 'part', 'vendor', 'paid']);
    addMissing(db.inventory, book.inventory.map((r) => cleanRecord(ITEM_FIELDS, { ...r, onHand: r.onHand ?? r.qty })), ['date', 'partNumber', 'description', 'qty']);
    for (const t of book.tasks) {
      const text = cleanText(t.text);
      if (!text || db.tasks.some((x) => same(x.text, text))) continue;
      db.tasks.push({ id: crypto.randomUUID(), text, created: cleanDate(t.created), closed: t.closed ? cleanDate(t.closed) : null });
    }
    const [days, tasks, bought, stock] = [db.entries, db.tasks, db.parts, db.inventory].map((l, i) => l.length - before[i]);
    log(`Imported a spreadsheet: ${days} new days, ${lines} new lines, ${tasks} tasks, ${bought} purchases, ${stock} inventory items`);
  },
  // A proposal from the chatbot that the person approved.
  applyProposal(db, p, log) {
    const before = db.log.length;
    const list = (k) => (Array.isArray(p[k]) ? p[k] : []);
    const date = cleanDate(p.date);
    for (const id of list('closeTaskIds')) closeTask(db, id, date, log);
    appendEntry(db, { date, done: p.done, unfinished: p.unfinished, planned: p.planned }, log);
    for (const record of list('parts')) parts.save(db, { record }, log);
    for (const r of list('inventory')) items.save(db, { record: { ...r, onHand: r.onHand === '' ? r.qty : r.onHand } }, log);
    for (const u of list('onHand')) setOnHand(db, u, log);
    if (db.log.length === before) throw new UserError('Nothing was selected to save.');
  },
};

export const emptyJournal = () => ({ version: 1, title: 'Aircraft', entries: [], tasks: [], parts: [], inventory: [], log: [] });

/** Makes one named change on a copy, so a change that fails leaves everything as it was. */
export function applyOp(data, op, args = {}) {
  if (!Object.hasOwn(OPS, op)) throw new UserError('Unknown action.');
  const next = structuredClone(data);
  OPS[op](next, args, (text) => next.log.push({ at: new Date().toISOString(), text }));
  next.entries.sort((a, b) => b.date.localeCompare(a.date));
  next.log = next.log.slice(-KEEP_LOG);
  return next;
}

/** Checks a journal file. Anything unexpected is an error, so records are never dropped quietly. */
export function cleanJournal(raw) {
  const list = (key) => {
    if (!Array.isArray(raw?.[key])) throw new UserError('That is not an Aviation Journal file.');
    return raw[key];
  };
  if (raw?.version !== 1) throw new UserError('That is not an Aviation Journal file.');
  const id = (r) => {
    if (typeof r?.id !== 'string' || !r.id) throw new UserError('That journal file has a record without an ID.');
    return r.id;
  };
  const table = (key, fields) => list(key).map((r) => ({ id: id(r), ...cleanRecord(fields, r) }));
  return {
    version: 1,
    title: cleanText(raw.title) || 'Aircraft',
    entries: list('entries').map((e) => ({ id: id(e), date: cleanDate(e.date), rev: Number(e.rev) || 0, ...Object.fromEntries(ENTRY_LISTS.map(({ key }) => [key, cleanList(e[key])])) }))
      .sort((a, b) => b.date.localeCompare(a.date)),
    tasks: list('tasks').map((t) => ({ id: id(t), text: cleanText(t.text), created: cleanDate(t.created), closed: t.closed == null ? null : cleanDate(t.closed) })),
    parts: table('parts', PART_FIELDS),
    inventory: table('inventory', ITEM_FIELDS),
    log: list('log').map((l) => ({ at: cleanText(l.at), text: cleanText(l.text) })),
  };
}
