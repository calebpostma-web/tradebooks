// ════════════════════════════════════════════════════════════════════
// PAYABLES JOURNAL + ACCOUNTANT HEADINGS (Andrea, Dec 7)
//
// Andrea asked for an accounts payable journal, and to group everything
// under the headings the accountant uses on the financial statements.
// Her own Bank / Amex columns stay as they are (they're finer); each one
// rolls up to one accountant heading here.
//
// Cash basis: the journal is every purchase paid from BMO or the Amex
// (statement lines), with TDG's invoice numbers and Prema's invoice numbers
// where the app knows them, plus TDG invoices whose card charge isn't on an
// uploaded statement yet.
// ════════════════════════════════════════════════════════════════════

import { CATS, partsLabel } from './_bank.js';

const r2 = n => Math.round(n * 100) / 100;
const daysTo = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);

/** Andrea's column → the accountant's heading. null = not an expense (money moving between accounts). */
export const HEADING = {
  tiresCogs: 'Cost of sales', parts: 'Cost of sales',
  advert: 'Advertising and promotion', onlineAds: 'Advertising and promotion',
  equipment: 'Amortization (fixed asset)', assets: 'Amortization (fixed asset)',
  conference: 'Conferences', dues: 'Dues and memberships', fuel: 'Fuel', insurance: 'Insurance',
  bank: 'Interest and bank charges', stripeFee: 'Interest and bank charges',
  wages: 'Management salary', meals: 'Meals and entertainment', prof: 'Professional fees',
  propTax: 'Property taxes', repairs: 'Repairs and maintenance', smallTools: 'Small tools',
  shopSupply: 'Supplies', water: 'Supplies', waiting: 'Supplies', general: 'Supplies',
  telephone: 'Telephone', travel: 'Travel', uniforms: 'Uniforms', utilities: 'Utilities',
  vehicle: 'Vehicle expenses', rental: 'Rent',
  amexPay: null, andreaLoan: null, shareholder: null, craTax: null,
};
export const HEADING_ORDER = ['Cost of sales', 'Advertising and promotion', 'Amortization (fixed asset)', 'Conferences', 'Dues and memberships', 'Fuel',
  'Insurance', 'Interest and bank charges', 'Management salary', 'Meals and entertainment', 'Professional fees', 'Property taxes',
  'Repairs and maintenance', 'Rent', 'Small tools', 'Supplies', 'Telephone', 'Travel', 'Uniforms', 'Utilities', 'Vehicle expenses'];
export const NOT_EXPENSE = { amexPay: 'Amex payment (transfer)', andreaLoan: 'Shareholder loan', shareholder: 'Shareholder (personal)', craTax: 'CRA payment' };

/**
 * Rows of the payables journal for [from, to].
 * bRows / aRows: bankRows() / amexRows() output. tdgDocs: tdg_docs rows. stmts: statements rows.
 */
export function payablesRows(bRows, aRows, tdgDocs, stmts, from, to) {
  const inR = d => d >= from && d <= to;
  const out = [];
  const add = (layout, r) => {
    if (!r.lineId || !r.cells[0] || !inR(r.date)) return;
    if (r.cat && HEADING[r.cat] === null && !(r.parts && r.parts.length > 1)) return;   // card payments, CRA, owner money: not purchases
    if (r.source === 'stripe' || r.cat === 'hstSalesSplit' || ['tireSales', 'consulting', 'lawn', 'keepChange', 'priorQuarter'].includes(r.cat)) return;   // money in, not a purchase
    const total = r.cash ? r.cashTotal : layout === 'bank' ? -r.cells[2] : r.cells[2];      // purchase = positive, refund = negative (cash: $0 through the bank)
    if (layout === 'bank' && r.cells[2] > 0 && !r.cat) return;       // money in with no category: not a purchase
    const hst = +(r.cells[layout === 'bank' ? CATS.hstPaid[1] : CATS.hstPaid[2]] || 0);
    const name = String(r.cells[1] || '');
    const inv = (name.match(/\b(INV\d+|CM\d+|AC0\d+)\b/) || (r.note || '').match(/\b(AC0\d+|INV\d+)\b/) || [])[1] || '';
    if (r.parts && r.parts.length > 1) {   // a split purchase: one journal line per business part; the HST goes with those parts
      const biz = r.parts.filter(p => HEADING[p.category]);
      const sum = biz.reduce((x, p) => x + p.amount, 0) || 1;
      let hLeft = hst;
      biz.forEach((p, i) => {
        const h = i === biz.length - 1 ? hLeft : r2(hst * p.amount / sum);
        hLeft = r2(hLeft - h);
        out.push({ date: r.date, supplier: name, invoice: inv, column: CATS[p.category] ? CATS[p.category][0] : '', heading: HEADING[p.category] || '',
          expense: true, before: r2(p.amount), hst: h, total: r2(p.amount + h),
          paid: r.cash ? 'Cash (owed back to whoever paid)' : layout === 'bank' ? 'BMO' : ('Amex' + (r.card && /ANDREA/i.test(r.card) ? " (Andrea's card)" : '')),
          note: `Part of one purchase of $${r2(total).toFixed(2)}: ${partsLabel(r.parts)}. ` + (r.note || ''), pick: false, lineId: r.lineId, receipt: r.cells[3] || '', account: layout === 'bank' ? 'BMO' : 'AMEX', cat: p.category });
      });
      return;
    }
    out.push({
      date: r.date, supplier: name.replace(/\s*\b(INV\d+|CM\d+)\b.*$/, '').trim() || name, invoice: inv,
      column: r.cat && CATS[r.cat] ? CATS[r.cat][0] : '', heading: r.cat ? (HEADING[r.cat] === null ? NOT_EXPENSE[r.cat] || 'Not an expense' : HEADING[r.cat] || '') : '',
      expense: !!(r.cat && HEADING[r.cat]), before: r2(total - hst), hst: r2(hst), total: r2(total),
      paid: r.cash ? 'Cash (owed back to whoever paid)' : r.pending ? ((layout === 'bank' ? 'BMO' : 'Amex') + (/\|RCPT\|/.test(r.lineId) ? ' (scanned receipt, statement to come)' : ' (statement to come)')) : layout === 'bank' ? 'BMO' : ('Amex' + (r.card && /ANDREA/i.test(r.card) ? " (Andrea's card)" : '')),
      note: (r.pick ? '❓ category not picked yet. ' : '') + (r.note || ''), pick: !!r.pick,
      lineId: r.lineId, receipt: r.cells[3] || '', account: layout === 'bank' ? 'BMO' : 'AMEX', cat: r.cat || '',
    });
  };
  bRows.forEach(r => add('bank', r));
  aRows.forEach(r => add('amex', r));

  // TDG invoices / credits whose card charge isn't on an uploaded Amex statement yet
  const seen = new Set(out.map(r => r.invoice).filter(Boolean));
  const amexEnd = (stmts || []).filter(s => s.account === 'AMEX').map(s => s.period_end).sort().slice(-1)[0] || '0000';
  const amexPeriods = (stmts || []).filter(s => s.account === 'AMEX' && s.period_start);
  // TDG charges the card when the order is placed, often days before the invoice: only judge invoices
  // whose order-time charge (up to 14 days earlier) would also fall inside an uploaded statement
  const covered = dt => amexPeriods.some(p => daysTo(p.period_start, dt) >= 14 && dt <= p.period_end);
  for (const d of tdgDocs || []) {
    if (d.source === 'archive') continue;   // old invoices kept only for their PDF
    if (!inR(d.doc_date) || seen.has(d.number)) continue;
    // In a month whose Amex statement is uploaded, but never charged to the card: TDG paid it from money it was holding
    if (covered(d.doc_date) && daysTo(d.doc_date, amexEnd) >= 4) {
      const sign = d.kind === 'credit' ? -1 : 1, total = sign * d.amount, hst = r2(total * 13 / 113);
      out.push({ date: d.doc_date, supplier: 'Tire Discounter Group', invoice: d.number, column: CATS.tiresCogs[0], heading: 'Cost of sales', expense: true,
        before: r2(total - hst), hst, total: r2(total), paid: 'TDG credit (not on the card)', note: 'No matching Amex charge: TDG probably paid it from a deposit it was holding (see the TDG account on the AR & AP tab).', pick: false });
      continue;
    }
    if (d.doc_date <= amexEnd) continue;
    const sign = d.kind === 'credit' ? -1 : 1;
    const total = sign * d.amount, hst = r2(total * 13 / 113);
    out.push({ date: d.doc_date, supplier: 'Tire Discounter Group', invoice: d.number, column: CATS.tiresCogs[0], heading: 'Cost of sales', expense: true,
      before: r2(total - hst), hst, total: r2(total), paid: 'Amex (next statement)', note: (d.so ? (/^SO/i.test(d.so) ? d.so : 'SO ' + d.so) + '. ' : '') + 'From TDG\'s email; the card charge will be on the next Amex statement.', pick: false });
  }
  return out.sort((a, b) => a.date.localeCompare(b.date) || a.supplier.localeCompare(b.supplier));
}

/** Sheet values: the journal, then totals by accountant heading. */
export function payablesTabValues(q, rows, syncedAt) {
  const v = [];
  v.push(['Payables journal', q.label]);
  v.push(['', `Every purchase paid from BMO or the Amex in this quarter (from the statements uploaded in the app), with TDG and Prema invoice numbers. Card payments, CRA payments and owner money are left out (they're not purchases). Headings are the accountant's. Updated ${syncedAt}.`]);
  v.push(['Date', 'Supplier', 'Invoice', 'Her column', "Accountant's heading", 'Before HST', 'HST (ITC)', 'Total', 'Paid from', 'Notes']);
  for (const r of rows) v.push([r.date, r.supplier, r.invoice, r.column, r.heading, r.before, r.hst, r.total, r.paid, r.note]);
  const exp = rows.filter(r => r.expense);
  v.push([]);
  v.push(['', `Totals (${rows.length} lines; ${exp.length} are expenses)`, '', '', '', r2(exp.reduce((a, r) => a + r.before, 0)), r2(exp.reduce((a, r) => a + r.hst, 0)), r2(exp.reduce((a, r) => a + r.total, 0))]);
  v.push([]);
  v.push(['', "By the accountant's headings", '', '', '', 'Before HST', 'HST (ITC)', 'Total']);
  for (const h of HEADING_ORDER) {
    const hs = exp.filter(r => r.heading === h);
    if (!hs.length) continue;
    v.push(['', h, '', '', '', r2(hs.reduce((a, r) => a + r.before, 0)), r2(hs.reduce((a, r) => a + r.hst, 0)), r2(hs.reduce((a, r) => a + r.total, 0))]);
  }
  const open = rows.filter(r => r.pick);
  if (open.length) v.push(['', `${open.length} line(s) marked ❓ ($${r2(open.reduce((a, r) => a + r.total, 0)).toFixed(2)}) are counted under the app's best guess until they're picked under Statements in the app.`]);
  return v;
}

export const PAYABLES_TAB_OPTS = { cols: 10, money: [[5, 8]], widths: [[1, 260], [3, 200], [4, 200], [9, 420]] };
