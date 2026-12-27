import test from 'node:test';
import assert from 'node:assert/strict';
import { applyOp, cleanJournal, emptyJournal, maybeOpen } from '../js/journal.js';
import { buildPrompt, readAnswer } from '../js/ask.js';
import { JournalFile } from '../js/store.js';
import { Drive } from '../js/drive.js';
import { practiceJournal } from '../js/practice.js';
import { workbook } from '../js/xlsx.js';
import { readWorkbook } from '../js/xlsx-read.js';
import { fakeDrive } from './fake-drive.js';

const D = '2026-05-10';
const run = (db, ...steps) => steps.reduce((x, [op, args]) => applyOp(x, op, args), db);
const answer = (update, before = 'Here you go:\n```json\n') => `${before}${JSON.stringify({ journalUpdate: update }, null, 2)}\n\`\`\`\nAnything else?`;

test('unfinished lines become one task, and ticking it writes the journal', () => {
  let db = run(emptyJournal(), ['addToEntry', { date: D, done: ['• Did A.'], unfinished: ['Get quote'] }], ['addToEntry', { date: D, planned: ['get quote.'] }]);
  assert.equal(db.tasks.length, 1);
  const { id } = db.tasks[0];
  db = run(db, ['closeTask', { id, date: '2026-05-11' }]);
  assert.deepEqual(db.entries[0].done, ['Get quote']);
  db = run(db, ['reopenTask', { id }]);
  assert.deepEqual(db.entries.map((e) => e.done), [['Did A.']]);
});

test('bad and stale changes are refused', () => {
  const db = run(emptyJournal(), ['addToEntry', { date: D, done: ['A'] }]);
  const copy = structuredClone(db);
  assert.throws(() => applyOp(db, 'editEntry', { id: db.entries[0].id, rev: 0, done: ['B'] }), /another device/);
  assert.throws(() => applyOp(db, 'savePart', { record: { date: D, part: 'X', paid: 'abc' } }), /number/);
  assert.throws(() => applyOp(db, 'addToEntry', { date: '2026-02-30', done: ['A'] }), /date/);
  assert.throws(() => applyOp(db, 'constructor'), /Unknown/);
  assert.deepEqual(db, copy);
});

test('a journal survives a round trip, and other files are refused', () => {
  const db = practiceJournal(D);
  assert.deepEqual(cleanJournal(JSON.parse(JSON.stringify(db))), db);
  for (const bad of [null, {}, { version: 1 }, { ...db, parts: [{ id: 'x' }] }, { ...db, tasks: [{ text: 'no id', created: D }] }]) assert.throws(() => cleanJournal(bad));
});

test('the ChatGPT question holds the journal, and leaves out old entries unless asked', () => {
  const db = run(practiceJournal(D), ['addToEntry', { date: '2025-01-01', done: ['Old work'] }]);
  const now = new Date(`${D}T12:00:00`);
  const short = buildPrompt(db, 'What is open?', { now });
  assert.match(short, /Restock safety wire/);
  assert.match(short, /are left out/);
  assert.doesNotMatch(short, /Old work/);
  assert.match(buildPrompt(db, 'x', { now, everything: true }), /Old work/);
});

test('a pasted answer becomes a checked proposal', () => {
  const db = practiceJournal(D);
  const p = readAnswer(db, answer({ date: D, done: ['Used {two} "packings"'], closeTaskIds: [db.tasks[0].id.slice(0, 8)], onHand: [{ id: db.inventory[0].id.slice(0, 8), onHand: '4' }], parts: [{ part: 'Oil', paid: '85' }] }));
  const next = applyOp(db, 'applyProposal', p);
  assert.equal(next.tasks[0].closed, D);
  assert.equal(next.inventory[0].onHand, 4);
  assert.equal(next.parts.at(-1).date, D);
  assert.throws(() => readAnswer(db, 'Three tasks are open.'), /no journal changes/);
  assert.throws(() => readAnswer(db, answer({ closeTaskIds: ['deadbeef'] })), /not in the journal/);
  assert.throws(() => readAnswer(db, answer({ closeTaskIds: [''] })), /not in the journal/);
  assert.throws(() => readAnswer(db, answer({ done: 'text' })), /not readable/);
  assert.throws(() => readAnswer(db, answer({ parts: [{ part: 'Oil', paid: 'lots' }] })), /number/);
});

test('the Excel file is a zip with every sheet', async () => {
  const bytes = Buffer.from(await workbook(practiceJournal(D)).arrayBuffer());
  assert.equal(bytes.readUInt32LE(0), 0x04034B50);
  for (const n of [1, 2, 3, 4]) assert.ok(bytes.includes(`xl/worksheets/sheet${n}.xml`));
});

function setUp(t) {
  const fake = fakeDrive();
  t.mock.method(globalThis, 'fetch', fake.fetch);
  const connect = async () => {
    const calls = { reconnects: 0 };
    const signIn = async () => ({ token: fake.newToken(), seconds: 3600 });
    const drive = new Drive({ signIn, askToReconnect: async (d) => { calls.reconnects++; await d.signIn(); } });
    await drive.signIn();
    return { calls, file: new JournalFile(await drive.openFolder()) };
  };
  return { fake, connect };
}
const add = (text) => (db) => applyOp(db, 'addTask', { text, date: D });
const texts = (db) => db.tasks.map((t) => t.text);

test('two devices keep each other’s changes', async (t) => {
  const { fake, connect } = setUp(t);
  const laptop = (await connect()).file;
  assert.equal(await laptop.load(), null);
  await laptop.update(add('A'));
  const phone = (await connect()).file;
  assert.deepEqual(texts(await phone.load()), ['A']);
  await laptop.update(add('B'));
  assert.deepEqual(texts(await phone.update(add('C'))), ['A', 'B', 'C']);
  await Promise.all([phone.update(add('D')), phone.update(add('E'))]);
  assert.deepEqual(texts(await laptop.load()), ['A', 'B', 'C', 'D', 'E']);
  assert.equal(fake.names().filter((n) => /^journal-\d/.test(n)).length, 1);
  await laptop.replace(practiceJournal(D));
  assert.equal(fake.names().filter((n) => n.startsWith('before-restore-')).length, 1);
});

test('reconnects when signed out, and failures never look like an empty journal', async (t) => {
  const { fake, connect } = setUp(t);
  const { file, calls } = await connect();
  await file.update(add('A'));
  fake.revokeTokens();
  assert.deepEqual(texts(await file.update(add('B'))), ['A', 'B']);
  assert.equal(calls.reconnects, 1);
  fake.failNext(403);
  await assert.rejects(file.load(), /Google Drive could not/);
  fake.failNext(403, (url, method) => method === 'PUT');
  await assert.rejects(file.update(add('C')));
  assert.deepEqual(texts(await file.load()), ['A', 'B']);
});

test('an exported Excel file imports back, and a second import adds nothing', async () => {
  const wheel = { date: D, part: 'Wheel <&> "A"', paid: 10.5, q1Base: 20, q1Markup: 20, notes: 'two\nlines' };
  const db = run(practiceJournal(D), ['savePart', { record: wheel }], ['savePart', { record: wheel }], ['addToEntry', { date: '2026-05-09', planned: ['Only planned'] }]);
  const book = await readWorkbook(workbook(db));
  assert.deepEqual(book.warnings, []);
  const once = applyOp(emptyJournal(), 'importWorkbook', book);
  const bare = (x) => JSON.parse(JSON.stringify({ ...x, log: 0 }, (k, v) => (k === 'id' || k === 'rev' ? undefined : v)));
  assert.deepEqual(bare(once), bare(db));
  const twice = applyOp(once, 'importWorkbook', book);
  assert.deepEqual(bare(twice), bare(once));
});

test('unfinished lines are offered as tasks unless they were done', () => {
  const book = { entries: [{ date: '2026-05-01', planned: ['Get jack', 'Order oil'] }, { date: '2026-05-02', done: ['Order oil.'], unfinished: ['Get jack', 'Fix lamp'] }] };
  assert.deepEqual(maybeOpen(book, null), [{ text: 'Get jack', created: '2026-05-02' }, { text: 'Fix lamp', created: '2026-05-02' }]);
});

test('other files are refused with a clear message', async () => {
  await assert.rejects(readWorkbook(new Blob(['hello'])), /not a readable/);
  await assert.rejects(readWorkbook(new Blob([])), /not a readable/);
});

test('importing again does not offer lines the journal already has', () => {
  const book = { title: '', entries: [{ date: D, done: [], unfinished: [], planned: ['Finished since'] }], parts: [], inventory: [], tasks: [] };
  const db = applyOp(emptyJournal(), 'importWorkbook', book);
  assert.equal(db.tasks.length, 0);
  assert.deepEqual(maybeOpen(book, db), []);
});
