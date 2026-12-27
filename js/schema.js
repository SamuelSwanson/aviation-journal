// Field definitions shared by the server (validation, Excel, chat) and the browser (forms).
export const ENTRY_LISTS = [
  { key: 'done', label: 'Work done' },
  { key: 'unfinished', label: 'Unfinished work' },
  { key: 'planned', label: 'To-do' },
];

export const PART_FIELDS = [
  { key: 'date', label: 'Purchase date', type: 'date', required: true },
  { key: 'part', label: 'Part', required: true },
  { key: 'vendor', label: 'Purchased from' },
  { key: 'type', label: 'Purchase type' },
  { key: 'paid', label: 'Paid', type: 'money' },
  { key: 'q1Vendor', label: 'Quote 1 vendor' },
  { key: 'q1Base', label: 'Quote 1 base', type: 'money' },
  { key: 'q1Markup', label: 'Quote 1 markup %', type: 'number' },
  { key: 'q2Vendor', label: 'Quote 2 vendor' },
  { key: 'q2Total', label: 'Quote 2 total', type: 'money' },
  { key: 'notes', label: 'Notes', type: 'long' },
];

export const ITEM_FIELDS = [
  { key: 'date', label: 'Purchase date', type: 'date', required: true },
  { key: 'partNumber', label: 'Part number' },
  { key: 'description', label: 'Description', required: true },
  { key: 'alternate', label: 'Quoted alternate' },
  { key: 'qty', label: 'Qty purchased', type: 'number' },
  { key: 'onHand', label: 'On hand', type: 'number' },
  { key: 'unit', label: 'Unit' },
  { key: 'vendor', label: 'Vendor' },
  { key: 'unitPrice', label: 'Unit price', type: 'money' },
  { key: 'notes', label: 'Notes', type: 'long' },
];

export const round2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100;

const minus = (a, b) => (a == null || b == null ? null : round2(a - b));

export function partTotals(p) {
  const q1Total = p.q1Base == null ? null : round2(p.q1Base * (1 + (p.q1Markup ?? 0) / 100));
  return { q1Total, save1: minus(q1Total, p.paid), save2: minus(p.q2Total, p.paid) };
}

export const sum = (values) => round2(values.reduce((t, v) => t + (v ?? 0), 0));
