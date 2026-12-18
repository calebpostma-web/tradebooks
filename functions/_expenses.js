// ════════════════════════════════════════════════════════════════════
// EXPENSES PAGE (Dec 18 2026)
//
// Andrea asked the Ask box "Where do I look at all the expenses?". The
// answer used to be three tabs of a Google Sheet. This is the one place:
// every purchase in a period, under the accountant's headings, each line
// with who, how much, what it was paid from and whether a receipt is on
// file. Built from the same Bank / Amex rows as the sheet, the HST report
// and the Payables tab, so the numbers are the same everywhere.
// ════════════════════════════════════════════════════════════════════

import { CATS } from './_bank.js';
import { payablesRows, HEADING_ORDER } from './_payables.js';
import { receiptReport, NO_RECEIPT_EXPECTED } from './_receipts_report.js';

const r2 = n => Math.round(n * 100) / 100;
const UNSORTED = 'Not sorted yet';

/** "=HYPERLINK("url","label")" | "✓ on file" | "" → { have, url, label } */
export function receiptCell(v) {
  const s = String(v || '');
  if (!s) return { have: false, url: '', label: '' };
  const m = s.match(/^=HYPERLINK\("([^"]+)","([^"]*)"\)$/);
  if (m) return { have: true, url: /^https:\/\//.test(m[1]) ? m[1] : '', label: m[2] || 'Receipt' };
  return { have: true, url: '', label: s.replace(/^✓\s*/, '') || 'on file' };
}

/**
 * built: buildStatementTabs() output. data: loadBooksData() output.
 * Returns the lines, the totals under each heading, and what still needs a person.
 */
export function expensesReport(built, data, from, to) {
  const rows = payablesRows(built.bank, built.amex, data.tdgDocs || [], data.statements || [], from, to);
  const lines = rows.map(r => {
    const rc = receiptCell(r.receipt);
    return { date: r.date, supplier: r.supplier, invoice: r.invoice, column: r.column, heading: r.pick || !r.heading ? UNSORTED : r.heading,
      before: r.before, hst: r.hst, total: r.total, paid: r.paid, note: (r.note || '').replace(/^❓ category not picked yet\. /, ''),
      pick: !!r.pick, lineId: r.lineId || '', account: r.account || '', receipt: rc.have, receiptUrl: rc.url, receiptLabel: rc.label,
      // a purchase on a statement line that should have a receipt and has none (same rule as the Receipts tab)
      needsReceipt: !rc.have && !!r.lineId && r.total > 0 && (!!r.pick || (!!r.cat && !NO_RECEIPT_EXPECTED.has(r.cat))),
      canMark: /^(BMO|AMEX)\|/.test(r.lineId || '') };
  });

  // Card fees: Stripe keeps its fee before paying out, so it is on no purchase line. One line per payout.
  const feeCol = CATS.stripeFee[1];
  for (const r of built.bank) {
    if (r.source !== 'stripe' || !r.date || r.date < from || r.date > to) continue;
    const fee = r2(+r.cells[feeCol] || 0);
    if (!fee) continue;
    lines.push({ date: r.date, supplier: 'Stripe card fees', invoice: '', column: CATS.stripeFee[0], heading: 'Interest and bank charges',
      before: fee, hst: 0, total: fee, paid: 'Kept by Stripe from the payout', note: 'The fee on the card sales in this payout. Each sale is on the Stripe tab.',
      pick: false, lineId: '', account: 'BMO', receipt: false, receiptUrl: '', receiptLabel: '', needsReceipt: false, canMark: false, fee: true });
  }
  lines.sort((a, b) => a.date.localeCompare(b.date) || a.supplier.localeCompare(b.supplier));

  const sum = (ls, k) => r2(ls.reduce((s, l) => s + l[k], 0));
  const group = (name, ls) => {
    const cols = new Map();
    for (const l of ls) { const c = cols.get(l.column || '') || { column: l.column || '', before: 0, count: 0 }; c.before = r2(c.before + l.before); c.count++; cols.set(l.column || '', c); }
    return { heading: name, count: ls.length, before: sum(ls, 'before'), hst: sum(ls, 'hst'), total: sum(ls, 'total'),
      columns: [...cols.values()].sort((a, b) => b.before - a.before) };
  };
  const names = [...HEADING_ORDER, ...new Set(lines.map(l => l.heading).filter(h => h !== UNSORTED && !HEADING_ORDER.includes(h)))];
  const headings = names.map(h => group(h, lines.filter(l => l.heading === h))).filter(g => g.count);
  const loose = lines.filter(l => l.heading === UNSORTED);
  if (loose.length) headings.push(group(UNSORTED, loose));

  const later = lines.filter(l => !l.lineId && !l.fee);
  const rep = receiptReport(built.bank, built.amex, from, to);
  const ends = a => (data.statements || []).filter(s => s.account === a).map(s => s.period_end).sort().slice(-1)[0] || null;
  return {
    from, to, lines, headings,
    totals: { count: lines.length, before: sum(lines, 'before'), hst: sum(lines, 'hst'), total: sum(lines, 'total') },
    unsorted: { count: loose.length, total: sum(loose, 'total') },
    // The HST report counts HST only on statement lines (and scanned receipts). A TDG invoice whose card charge is
    // on the next statement is listed here already, so say how much of the HST the report has not counted yet.
    hstCheck: { counted: sum(lines.filter(l => l.lineId), 'hst'), later: sum(later, 'hst'), laterCount: later.length },
    noReceipt: { count: rep.total.missing, total: rep.total.missingTotal, purchases: rep.total.purchases },
    lastStatement: { BMO: ends('BMO'), AMEX: ends('AMEX') },
  };
}
