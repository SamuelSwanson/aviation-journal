// Reads journal records from an Excel file: the original spreadsheet or this site's own export.
// Sheets and columns are found by their headings, so their order doesn't matter.
import { ENTRY_LISTS, PART_FIELDS, ITEM_FIELDS, round2 } from './schema.js';
import { UserError } from './journal.js';

const MAX_BYTES = 20 * 1024 * 1024;
const MAX_UNPACKED = 60 * 1024 * 1024;
const DAY_MS = 86_400_000;
const HEADER_ROWS = 15;

const norm = (s) => String(s ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
const names = (fields, extra = {}) => new Map([...fields.map((f) => [norm(f.label), f.key]), ...Object.entries(extra)]);
// Each kind of sheet: the columns it must have, and every heading it understands.
const KINDS = {
  entries: { label: 'Journal', needs: ['date', 'done'], columns: names(ENTRY_LISTS, { date: 'date', todofortheday: 'planned' }) },
  parts: { label: 'Parts', needs: ['date', 'part'], columns: names(PART_FIELDS, { quotenotes: 'notes' }) },
  inventory: { label: 'Inventory', needs: ['date', 'description', 'qty'], columns: names(ITEM_FIELDS) },
  tasks: { label: 'Tasks', needs: ['text', 'created'], columns: new Map([['task', 'text'], ['added', 'created'], ['closed', 'closed']]) },
};
const DATES = new Set(['date', 'created', 'closed']);
const NUMBERS = new Set([...PART_FIELDS, ...ITEM_FIELDS].filter((f) => ['money', 'number'].includes(f.type)).map((f) => f.key));

/** Unpacks the parts of the zip we need. */
async function unzip(blob, wanted) {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const view = new DataView(bytes.buffer);
  let end = bytes.length - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06054B50) end--;
  if (end < 0) throw new Error('not a zip');
  const files = new Map();
  let total = 0;
  let at = view.getUint32(end + 16, true);
  for (let n = view.getUint16(end + 10, true); n > 0; n--) {
    if (view.getUint32(at, true) !== 0x02014B50) throw new Error('bad zip');
    const method = view.getUint16(at + 10, true);
    const size = view.getUint32(at + 20, true);
    const nameLength = view.getUint16(at + 28, true);
    const start = view.getUint32(at + 42, true);
    const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
    at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    if (!wanted(name)) continue;
    const from = start + 30 + view.getUint16(start + 26, true) + view.getUint16(start + 28, true);
    const packed = new Blob([bytes.subarray(from, from + size)]).stream();
    if (method !== 0 && method !== 8) throw new Error('unknown compression');
    const chunks = [];
    const reader = (method === 8 ? packed.pipeThrough(new DecompressionStream('deflate-raw')) : packed).getReader();
    for (let r = await reader.read(); !r.done; r = await reader.read()) {
      total += r.value.length;
      if (total > MAX_UNPACKED) throw new UserError('That spreadsheet is too large.');
      chunks.push(r.value);
    }
    files.set(name, await new Blob(chunks).text());
  }
  return files;
}

const ENTITIES = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
const decode = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (all, hex, dec, name) => (name ? ENTITIES[name] ?? all : String.fromCodePoint(parseInt(hex ?? dec, hex ? 16 : 10))))
  .replace(/_x000D_/g, '').replace(/\r\n?/g, '\n');
/** Some programs write <x:row> instead of <row>. */
const plain = (xml) => (xml ?? '').replace(/<(\/?)\w+:/g, '<$1');
const textIn = (xml) => decode([...xml.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => m[1]).join(''));
const attribute = (tag, name) => tag.match(new RegExp(`(?:^|\\s)${name}="([^"]*)"`))?.[1];
const columnNumber = (ref) => [...ref.match(/^[A-Z]+/)[0]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

/** Each row as { n, cells: Map(column number -> text or number) }. Empty cells are left out. */
function readRows(xml, shared) {
  const rows = [];
  for (const [, rowTag, body = ''] of xml.matchAll(/<row(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const cells = new Map();
    let column = 0;
    for (const [, tag = '', inner = ''] of body.matchAll(/<c(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const ref = attribute(tag, 'r');
      column = ref ? columnNumber(ref) : column + 1;
      const type = attribute(tag, 't');
      const raw = inner.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/)?.[1];
      let value;
      if (type === 'inlineStr') value = textIn(inner);
      else if (type === 's') value = shared[Number(raw)];
      else if (type === 'str') value = raw && decode(raw);
      else if (type !== 'e' && type !== 'b' && raw) value = Number(raw);
      if (typeof value === 'string') value = value.trim();
      if (value != null && value !== '') cells.set(column, value);
    }
    rows.push({ n: Number(attribute(rowTag ?? '', 'r')) || (rows.at(-1)?.n ?? 0) + 1, cells });
  }
  return rows;
}

/** Finds the heading row and what each column holds, or null if this isn't one of our sheets. */
function findHeadings(rows) {
  for (const [index, { cells }] of rows.slice(0, HEADER_ROWS).entries()) {
    for (const [kind, { needs, columns }] of Object.entries(KINDS)) {
      const found = new Map();
      for (const [column, heading] of cells) {
        const key = columns.get(norm(heading));
        if (key && ![...found.values()].some((f) => f.key === key)) found.set(column, { key, heading: String(heading) });
      }
      const keys = new Set([...found.values()].map((f) => f.key));
      if (needs.every((k) => keys.has(k))) return { kind, index, found };
    }
  }
  return null;
}

function toDate(value, date1904) {
  if (typeof value === 'number') {
    const ms = (Math.floor(value) - 25_569 + (date1904 ? 1462 : 0)) * DAY_MS;
    return value >= 1 && value < 2_958_466 ? new Date(ms).toISOString().slice(0, 10) : null;
  }
  const iso = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
  const d = iso ? new Date(`${iso[0]}T00:00:00Z`) : new Date(`${value} UTC`);
  return Number.isNaN(+d) || d.getUTCFullYear() < 1950 ? null : d.toISOString().slice(0, 10);
}
const toLines = (value) => String(value).split('\n').map((l) => l.replace(/^\s*[•*-]\s*/, '').trim()).filter(Boolean);

function readRecord(cells, found, date1904) {
  const record = {};
  for (const [column, { key, heading }] of found) {
    const value = cells.get(column);
    if (value == null) continue;
    if (DATES.has(key)) record[key] = toDate(value, date1904);
    else if (ENTRY_LISTS.some((l) => l.key === key)) record[key] = toLines(value);
    // The original keeps markup as a fraction (0.2). The export's heading says %, and it keeps 20.
    else if (key === 'q1Markup' && typeof value === 'number' && !heading.includes('%')) record[key] = round2(value * 100);
    else record[key] = NUMBERS.has(key) ? value : String(value);
  }
  return record;
}

/** Returns { title, entries, parts, inventory, tasks, hasTasks, warnings }. */
export async function readWorkbook(blob) {
  if (blob.size > MAX_BYTES) throw new UserError('That spreadsheet is too large.');
  let files;
  try {
    files = await unzip(blob, (name) => /^xl\/(workbook|sharedStrings|worksheets\/[^/]+)\.xml$/i.test(name));
  } catch (error) {
    if (error instanceof UserError) throw error;
    throw new UserError('That is not a readable .xlsx file. In Excel or Google Sheets, save it as .xlsx and try again.');
  }
  const shared = [...plain(files.get('xl/sharedStrings.xml')).matchAll(/<si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/si>)/g)].map((m) => textIn(m[1] ?? ''));
  const date1904 = /date1904="(1|true)"/.test(files.get('xl/workbook.xml') ?? '');
  const book = { title: '', entries: [], parts: [], inventory: [], tasks: [], hasTasks: false, warnings: [] };
  let known = 0;
  for (const [name, xml] of files) {
    if (!name.includes('worksheets/')) continue;
    const rows = readRows(plain(xml), shared);
    const headings = findHeadings(rows);
    if (!headings) continue;
    known++;
    const { kind, index, found } = headings;
    const { label, needs } = KINDS[kind];
    if (kind === 'tasks') book.hasTasks = true;
    if (kind === 'entries') book.title = rows.slice(0, index).flatMap((r) => [...r.cells.values()]).map((v) => String(v).match(/^(.+?)\s+Maintenance Journal$/i)?.[1]).find(Boolean) ?? '';
    for (const { n, cells } of rows.slice(index + 1)) {
      if (![...found.keys()].some((c) => cells.has(c))) continue;
      const record = readRecord(cells, found, date1904);
      const missing = needs.find((k) => !record[k] && !(kind === 'entries' && k === 'done') && k !== 'qty');
      if (missing) book.warnings.push(`${label} row ${n} was skipped because it has no ${DATES.has(missing) ? 'readable date' : missing === 'text' ? 'task' : missing}.`);
      else book[kind].push(record);
    }
  }
  if (!known) throw new UserError('No journal, parts or inventory sheet was found. The column headings need to match the original spreadsheet.');
  return book;
}
