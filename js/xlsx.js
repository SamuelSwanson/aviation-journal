// Writes the journal as an Excel file. An .xlsx is a zip of XML files, built here without a library.
import { PART_FIELDS, ITEM_FIELDS, ENTRY_LISTS, partTotals, round2 } from './schema.js';

const STYLE = { text: 0, title: 1, head: 2, date: 3, money: 4 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const DOC = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

const esc = (s) => String(s).replace(/[^\t\n\r\u0020-\uFFFD]/gu, (c) => (c.codePointAt(0) > 0xFFFF ? c : ''))
  .replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const serial = (iso) => Date.parse(`${iso}T00:00:00Z`) / 86_400_000 + 25_569;
const letter = (i) => String.fromCharCode(65 + i);

function cell(ref, value, style) {
  if (value == null || value === '') return '';
  if (value.formula) {
    const { formula, result } = value;
    return `<c r="${ref}" s="${style}"${result == null ? ' t="str"' : ''}><f>${esc(formula)}</f><v>${result ?? ''}</v></c>`;
  }
  if (typeof value === 'number') return `<c r="${ref}" s="${style}"><v>${value}</v></c>`;
  return `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
}

function sheet(title, columns, records) {
  const row = (n, cells) => `<row r="${n}">${cells.join('')}</row>`;
  return `${XML}<worksheet xmlns="${MAIN}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
    + `<cols>${columns.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width ?? 18}" customWidth="1"/>`).join('')}</cols><sheetData>`
    + row(1, [cell('A1', title, STYLE.title)])
    + row(3, columns.map((c, i) => cell(`${letter(i)}3`, c.label, STYLE.head)))
    + records.map((r, n) => row(n + 4, columns.map((c, i) => cell(`${letter(i)}${n + 4}`, c.get(r, n + 4), c.style ?? STYLE.text)))).join('')
    + '</sheetData></worksheet>';
}

const column = (f) => ({ label: f.label, style: STYLE[f.type], width: f.type === 'long' ? 40 : 18, get: (r) => (f.type === 'date' ? serial(r[f.key]) : r[f.key]) });
const formula = (label, make, result) => ({ label, style: STYLE.money, get: (r, n) => ({ formula: make(n), result: result(r) }) });
const day = (label, key) => ({ label, style: STYLE.date, width: 14, get: (r) => r[key] && serial(r[key]) });
const byDate = (list) => [...list].sort((a, b) => a.date.localeCompare(b.date));

function sheets(db) {
  return [
    ['Journal', sheet(`${db.title} Maintenance Journal`,
      [day('Date', 'date'), ...ENTRY_LISTS.map(({ key, label }) => ({ label, width: 60, get: (r) => r[key].map((l) => `• ${l}`).join('\n') }))], byDate(db.entries))],
    // Columns: E paid, G quote 1 base, H its markup, J quote 2 total, L quote 1 total.
    ['Parts Purchases', sheet(`${db.title} Parts Purchases & Savings`, [
      ...PART_FIELDS.map(column),
      formula('Quote 1 total', (n) => `IF(G${n}="","",ROUND(G${n}*(1+H${n}/100),2))`, (r) => partTotals(r).q1Total),
      formula('Savings vs. quote 1', (n) => `IF(OR(L${n}="",E${n}=""),"",ROUND(L${n}-E${n},2))`, (r) => partTotals(r).save1),
      formula('Savings vs. quote 2', (n) => `IF(OR(J${n}="",E${n}=""),"",ROUND(J${n}-E${n},2))`, (r) => partTotals(r).save2),
    ], byDate(db.parts))],
    // Columns: E qty purchased, I unit price.
    ['Inventory', sheet(`${db.title} Parts Inventory`, [
      ...ITEM_FIELDS.map(column),
      formula('Extended price', (n) => `IF(OR(E${n}="",I${n}=""),"",ROUND(E${n}*I${n},2))`, (r) => (r.qty == null || r.unitPrice == null ? null : round2(r.qty * r.unitPrice))),
    ], byDate(db.inventory))],
    ['Tasks', sheet(`${db.title} Tasks`, [{ label: 'Task', width: 70, get: (r) => r.text }, day('Added', 'created'), day('Closed', 'closed')], db.tasks)],
  ];
}

const FONT = (more = '') => `<font>${more}<name val="Calibri"/></font>`;
const XF = (font, fill, format) => `<xf numFmtId="${format}" fontId="${font}" fillId="${fill}" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="${font === 1 ? 0 : 1}"/></xf>`;
const STYLES = `${XML}<styleSheet xmlns="${MAIN}"><numFmts count="2"><numFmt numFmtId="164" formatCode="mmm d, yyyy"/><numFmt numFmtId="165" formatCode="&quot;$&quot;#,##0.00"/></numFmts>`
  + `<fonts count="3">${FONT('<sz val="11"/>')}${FONT('<b/><sz val="14"/>')}${FONT('<b/><sz val="11"/>')}</fonts>`
  + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCE6EA"/></patternFill></fill></fills>'
  + '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
  + `<cellXfs count="5">${XF(0, 0, 0)}${XF(1, 0, 0)}${XF(2, 2, 0)}${XF(0, 0, 164)}${XF(0, 0, 165)}</cellXfs></styleSheet>`;

const CRC = Uint32Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; return c; });
const crc32 = (bytes) => { let c = -1; for (const b of bytes) c = CRC[(c ^ b) & 255] ^ (c >>> 8); return ~c >>> 0; };

/** An uncompressed zip. */
function zip(files) {
  const encoder = new TextEncoder();
  const parts = [];
  const index = [];
  let offset = 0;
  // Each value is [size in bytes, number], written little-endian.
  const pack = (...values) => {
    const view = new DataView(new ArrayBuffer(values.reduce((t, [size]) => t + size, 0)));
    let at = 0;
    for (const [size, n] of values) { if (size === 2) view.setUint16(at, n, true); else view.setUint32(at, n, true); at += size; }
    return new Uint8Array(view.buffer);
  };
  for (const [path, text] of files) {
    const name = encoder.encode(path);
    const body = encoder.encode(text);
    // version, flags, method, time, date (1980-01-01), checksum, sizes, name length, extra length
    const common = [[2, 20], [2, 0], [2, 0], [2, 0], [2, 33], [4, crc32(body)], [4, body.length], [4, body.length], [2, name.length], [2, 0]];
    const head = pack([4, 0x04034B50], ...common);
    parts.push(head, name, body);
    index.push(pack([4, 0x02014B50], [2, 20], ...common, [2, 0], [2, 0], [2, 0], [4, 0], [4, offset]), name);
    offset += head.length + name.length + body.length;
  }
  const size = index.reduce((t, b) => t + b.length, 0);
  return new Blob([...parts, ...index, pack([4, 0x06054B50], [2, 0], [2, 0], [2, files.length], [2, files.length], [4, size], [4, offset], [2, 0])], { type: `${DOC}.sheet` });
}

export function workbook(db) {
  const all = sheets(db);
  const each = (make) => all.map(([name], i) => make(name, i + 1)).join('');
  return zip([
    ['[Content_Types].xml', `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${DOC}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${DOC}.styles+xml"/>${each((_, n) => `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${DOC}.worksheet+xml"/>`)}</Types>`],
    ['_rels/.rels', `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${each((name, n) => `<sheet name="${name}" sheetId="${n}" r:id="rId${n}"/>`)}</sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PKG}/relationships">${each((_, n) => `<Relationship Id="rId${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`)}<Relationship Id="rId99" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', STYLES],
    ...all.map(([, xml], i) => [`xl/worksheets/sheet${i + 1}.xml`, xml]),
  ]);
}
