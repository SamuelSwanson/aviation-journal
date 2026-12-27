// Made-up records for trying the journal without signing in.
import { applyOp, emptyJournal } from './journal.js';

export function practiceJournal(date) {
  const steps = [
    ['addToEntry', { date, done: ['Checked tire pressures.', 'Serviced engine oil.'], unfinished: ['Waiting on a quote for a new battery'], planned: ['Restock safety wire'] }],
    ['addTask', { date, text: 'Update the parts shelf labels' }],
    ['savePart', { record: { date, part: 'Example wheel assembly', vendor: 'Example Parts Co.', type: 'Overhauled exchange', paid: 1000, q1Vendor: 'Sample Aviation', q1Base: 1200, q1Markup: 10 } }],
    ['saveItem', { record: { date, partNumber: 'EXAMPLE-1', description: 'Example packing', qty: 6, onHand: 6, unit: 'Each', vendor: 'Example Parts Co.', unitPrice: 5 } }],
  ];
  return steps.reduce((db, [op, args]) => applyOp(db, op, args), { ...emptyJournal(), title: 'Practice Aircraft' });
}
