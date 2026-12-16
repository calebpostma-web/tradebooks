// ════════════════════════════════════════════════════════════════════
// HST REPORT per quarter — Andrea's "HST Report" sheet, built from the app's
// own Bank and Amex tabs, with the CRA return (GST34) line numbers.
//
// Her formulas (Q3 workbook):
//   Sales          = Bank F + G + H + I   (consulting, lawn, tire sales, other revenue)
//   HST collected  = Bank E + Amex E
//   HST paid       = Bank K + Amex J
//   (Refund)/Payable = collected − paid
// Cash basis: only money that went through BMO or the Amex counts, so the
// report is only complete when every month's statements are uploaded.
// ════════════════════════════════════════════════════════════════════

import { CATS } from './_bank.js';
import { shortDate } from './_stripe.js';

const r2 = n => Math.round(n * 100) / 100;
const addDays = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
const col = (layout, cat) => CATS[cat][layout === 'bank' ? 1 : 2];

/** Gaps in [from, to] not covered by the statements of one account. */
function gaps(stmts, account, from, to) {
  // Back-to-back statements (this one opens at the last one's closing balance) cover the days between them:
  // BMO's September statement ends Sep 29 and October's starts Oct 1, with nothing in between.
  const all = stmts.filter(s => s.account === account).map(s => ({ ...s })).sort((a, b) => a.period_end.localeCompare(b.period_end));
  for (let i = 1; i < all.length; i++) {
    const p = all[i - 1], s = all[i];
    if (p.closing != null && s.opening != null && Math.abs(p.closing - s.opening) < 0.005 && s.period_start > addDays(p.period_end, 1)) p.period_end = addDays(s.period_start, -1);
  }
  const ps = all.filter(s => s.period_end >= from && s.period_start <= to)
    .map(s => [s.period_start > from ? s.period_start : from, s.period_end < to ? s.period_end : to]).sort((a, b) => a[0].localeCompare(b[0]));
  const out = []; let cur = from;
  for (const [a, b] of ps) { if (a > cur) out.push([cur, addDays(a, -1)]); if (addDays(b, 1) > cur) cur = addDays(b, 1); }
  if (cur <= to) out.push([cur, to]);
  return { covered: ps, gaps: out };
}

/**
 * q: { label, start, end }. bRows / aRows: bankRows() / amexRows(). stmts: statements rows.
 * salesHst: HST on customer payments received in the quarter, from the sales journal (cross-check).
 * expensesBefore: purchases before HST from the payables journal.
 */
export function hstReport(q, bRows, aRows, stmts, today, opts = {}) {
  const inQ = r => r.date >= q.start && r.date <= q.end && r.cells[0];
  const b = bRows.filter(inQ), a = aRows.filter(inQ);
  const sumCol = (rows, c) => r2(rows.reduce((t, r) => t + (typeof r.cells[c] === 'number' ? r.cells[c] : 0), 0));
  const sales = {
    consulting: sumCol(b, col('bank', 'consulting')), lawn: sumCol(b, col('bank', 'lawn')),
    tires: sumCol(b, col('bank', 'tireSales')), other: sumCol(b, col('bank', 'keepChange')),
  };
  sales.total = r2(sales.consulting + sales.lawn + sales.tires + sales.other);
  const collected = { bank: sumCol(b, col('bank', 'hstSales')), amex: sumCol(a, col('amex', 'hstSales')) };
  collected.total = r2(collected.bank + collected.amex);
  const paid = { bank: sumCol(b, col('bank', 'hstPaid')), amex: sumCol(a, col('amex', 'hstPaid')) };
  paid.total = r2(paid.bank + paid.amex);
  const net = r2(collected.total - paid.total);
  const until = today < q.end ? today : q.end;
  const bmo = gaps(stmts, 'BMO', q.start, until), amex = gaps(stmts, 'AMEX', q.start, until);
  const picks = [...b, ...a].filter(r => r.pick);
  const pend = b.filter(r => r.pending);
  const pending = { lines: pend.length, sales: r2(pend.reduce((t, r) => t + [col('bank', 'consulting'), col('bank', 'lawn'), col('bank', 'tireSales'), col('bank', 'keepChange')].reduce((u, c) => u + (typeof r.cells[c] === 'number' ? r.cells[c] : 0), 0), 0)), from: pend.length ? pend[0].date : null };
  const complete = !bmo.gaps.length && !amex.gaps.length && today > q.end;
  return { q, sales, collected, paid, net, bmo, amex, picks: picks.length, pending, complete, until,
    salesHst: opts.salesHst ?? null, expensesBefore: opts.expensesBefore ?? null,
    profit: opts.expensesBefore != null ? r2(sales.total - opts.expensesBefore) : null };
}

const span = ([a, b]) => a === b ? shortDate(a) : `${shortDate(a)} – ${shortDate(b)}`;

/** HST on customer payments dated in the quarter (sales journal), in dollars. */
export function salesJournalHst(jobs, q) {
  let c = 0;
  for (const j of jobs) if (!j.test) for (const p of j.payments || []) if (p.date >= q.start && p.date <= q.end && typeof p.hst === 'number') c += p.hst;
  return r2(c / 100);
}

export function hstTabValues(x, syncedAt) {
  const v = [];
  const st = x.complete ? 'Complete: every statement for the quarter is in.' :
    'NOT COMPLETE YET: ' + [x.bmo.gaps.length ? 'BMO statement missing for ' + x.bmo.gaps.map(span).join(', ') : '', x.amex.gaps.length ? 'Amex statement missing for ' + x.amex.gaps.map(span).join(', ') : '', x.q.end > x.until ? 'the quarter isn\'t over (ends ' + shortDate(x.q.end) + ')' : ''].filter(Boolean).join('; ') + '.';
  v.push(['HST Report', '']);
  v.push(['Period', x.q.label]);
  v.push(['', `Built by AI Bookkeeper from the Bank and Amex tabs, the same way as your HST Report sheet. Updated ${syncedAt}.`]);
  v.push(['', st]);
  v.push([]);
  v.push(['', 'Sales (Bank: consulting + lawn + tire sales + other revenue)', x.sales.total, 'GST34 line 101']);
  v.push(['', '   Consulting revenue', x.sales.consulting]);
  v.push(['', '   Tire sales and install', x.sales.tires]);
  if (x.sales.lawn) v.push(['', '   Lawn care', x.sales.lawn]);
  if (x.sales.other) v.push(['', "   Other revenue, 'Keep the Change'", x.sales.other]);
  v.push([]);
  v.push(['', 'HST collected (Bank E + Amex E)', x.collected.total, 'GST34 line 105']);
  v.push(['', 'HST paid on expenses (Bank K + Amex J)', x.paid.total, 'GST34 line 108 (input tax credits)']);
  v.push([]);
  v.push(['', x.net >= 0 ? 'Payable' : '(Refund)', x.net, 'GST34 line 109 (net tax)']);
  v.push([]);
  v.push(['Checks']);
  v.push(['', `Statements in: BMO ${x.bmo.covered.map(span).join(', ') || 'none'}; Amex ${x.amex.covered.map(span).join(', ') || 'none'}.`]);
  if (x.pending && x.pending.lines) v.push(['', `Includes ${x.pending.lines} deposit(s) from ${shortDate(x.pending.from)} on that aren't on a BMO statement yet (Stripe payouts and e-transfers, $${x.pending.sales.toFixed(2)} of sales). They're replaced by the statement lines when it's uploaded.`]);
  if (x.picks) v.push(['', `${x.picks} statement line(s) still marked ❓ are counted under the app's best guess. Pick them under Statements in the app before filing.`]);
  if (x.salesHst != null) v.push(['', `HST on customer payments received this quarter, from the sales journal: $${x.salesHst.toFixed(2)}. HST collected above comes from what reached the bank, so the two differ by card sales not yet paid out, cash not yet deposited, and Postma Heating consulting (not in the sales journal).`]);
  if (x.profit != null) { v.push([]); v.push(['', 'Sales (from above)', x.sales.total]); v.push(['', 'Expenses before HST (Payables tab)', x.expensesBefore]); v.push(['', 'Quarter profit (rough: no home office, wages from BMO only)', x.profit]); }
  v.push([]);
  v.push(['', 'Not in here: home office HST (your Home Office sheet needs the invoices to confirm HST). Cash purchases count only when their receipt is scanned with "Cash".']);
  return v;
}

export const HST_TAB_OPTS = { cols: 4, money: [[2, 3]], widths: [[0, 120], [1, 460], [3, 260]] };
