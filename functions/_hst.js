// ════════════════════════════════════════════════════════════════════
// HST REPORT per quarter — Andrea's "HST Report" sheet, built from the app's
// own Bank and Amex tabs, with the CRA return (GST34) line numbers.
//
// Her formulas (Q3 workbook):
//   Sales          = Bank F + G + H + I   (consulting, lawn, tire sales, other revenue)
//   HST collected  = Bank E + Amex E
//   HST paid       = Bank K + Amex J
//   (Refund)/Payable = collected − paid
// The Bank / Amex tabs are cash basis (money that went through BMO or the Amex).
// HST on SALES is owed on the earlier of the invoice date and the day the money comes
// (ETA s.168(1); CRA: "remit the GST/HST for any invoice you include in your return, even
// if you have not yet been paid"). Andrea found this Dec 16. So from INVOICE_BASIS_FROM on,
// sales and HST collected = the cash figures + what was invoiced or paid but has not reached
// the bank by the quarter's end − the same at the last quarter's end (unbankedAt).
// The first quarter on this basis (Q3 Oct–Dec 2026) subtracts nothing: the quarters before were
// filed cash basis, so money for their invoices that came in later is reported once, here.
// HST paid (ITCs) stays cash basis: an ITC may be claimed in the period paid or a later one.
// ════════════════════════════════════════════════════════════════════

import { CATS } from './_bank.js';
import { shortDate } from './_stripe.js';

const r2 = n => Math.round(n * 100) / 100;
const addDays = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
const col = (layout, cat) => CATS[cat][layout === 'bank' ? 1 : 2];
export const INVOICE_BASIS_FROM = '2026-10-01';

/**
 * Sales invoiced (or paid) by day D whose money has not reached BMO by D, from the sales journal.
 * Per sale: owed = whole sale if its date ≤ D, else the payments made by D; minus payments that
 * reached the bank by D (bankDate: Stripe payout day, e-transfer day, deposit day).
 * Dollars. items: the sales that make it up, for the report's check list.
 */
export function unbankedAt(jobs, D) {
  let hst = 0, sales = 0; const items = [];
  for (const j of jobs || []) {
    if (j.test || j.moved || j.voided) continue;
    const pays = j.payments || [];
    const invoiced = j.date && j.date <= D;
    let dueH = 0, dueS = 0;
    if (invoiced) { dueH = j.hst || 0; dueS = (j.total || 0) - (j.hst || 0); }
    else for (const p of pays) if (p.date && p.date <= D) { dueH += p.hst || 0; dueS += (p.amount || 0) - (p.hst || 0); }
    let bankH = 0, bankS = 0;
    // Cash / e-transfers recorded on the website or by hand are in the bank only once a deposit or an Interac email ties them
    // Money that came before INVOICE_BASIS_FROM is in a return already filed (those were done when the money came),
    // even where the books never tied it to its deposit (Andrea's old 3422xx invoices).
    const banked = p => (p.date && p.date < INVOICE_BASIS_FROM && p.date <= D) ||
      (p.bankDate && p.bankDate <= D && (!(p.source === 'website' || p.source === 'manual') || p.depositLine || p.etRef));
    for (const p of pays) if (banked(p)) { bankH += p.hst || 0; bankS += (p.amount || 0) - (p.hst || 0); }
    // Paid more than the sale (keep the change, tips): the extra was never this sale's HST
    if (invoiced && bankH > dueH) { bankS -= bankH - dueH; bankH = dueH; }
    const h = dueH - bankH, sl = dueS - bankS;
    if (Math.abs(h) < 1 && Math.abs(sl) < 1) continue;
    hst += h; sales += sl;
    const open = pays.filter(p => p.date && p.date <= D && !banked(p));
    const why = invoiced && (j.balance || 0) > 0 && !open.length ? 'not paid yet' : open.length ? open.map(p => (p.method || 'payment') + ' ' + p.date).join(', ') + ' not in the bank yet' : 'not paid yet';
    items.push({ key: j.key, inv: j.invoiceNo || '', pct: j.pct || '', name: j.name || '', date: j.date, hst: r2(h / 100), sales: r2(sl / 100), why });
  }
  items.sort((a, b) => b.hst - a.hst);
  return { hst: r2(hst / 100), sales: r2(sales / 100), items };
}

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
  // Invoice basis (see the top of this file)
  let invoiceBasis = null;
  if (opts.jobs && q.start >= INVOICE_BASIS_FROM) {
    const endD = today < q.end ? today : q.end;
    const atEnd = unbankedAt(opts.jobs, endD);
    const prevD = addDays(q.start, -1);
    const atStart = q.start > INVOICE_BASIS_FROM ? unbankedAt(opts.jobs, prevD) : { hst: 0, sales: 0, items: [] };
    invoiceBasis = { cashSales: sales.total, cashCollected: collected.total, end: endD, atEnd, start: prevD, atStart, first: q.start === INVOICE_BASIS_FROM,
      salesAdj: r2(atEnd.sales - atStart.sales), hstAdj: r2(atEnd.hst - atStart.hst) };
    sales.invoiced = invoiceBasis.salesAdj;
    sales.total = r2(sales.total + invoiceBasis.salesAdj);
    collected.invoiced = invoiceBasis.hstAdj;
    collected.total = r2(collected.total + invoiceBasis.hstAdj);
  }
  const paid = { bank: sumCol(b, col('bank', 'hstPaid')), amex: sumCol(a, col('amex', 'hstPaid')) };
  paid.total = r2(paid.bank + paid.amex);
  const net = r2(collected.total - paid.total);
  const until = today < q.end ? today : q.end;
  const bmo = gaps(stmts, 'BMO', q.start, until), amex = gaps(stmts, 'AMEX', q.start, until);
  const picks = [...b, ...a].filter(r => r.pick);
  const pend = b.filter(r => r.pending);
  const pending = { lines: pend.length, sales: r2(pend.reduce((t, r) => t + [col('bank', 'consulting'), col('bank', 'lawn'), col('bank', 'tireSales'), col('bank', 'keepChange')].reduce((u, c) => u + (typeof r.cells[c] === 'number' ? r.cells[c] : 0), 0), 0)), from: pend.length ? pend[0].date : null };
  const complete = !bmo.gaps.length && !amex.gaps.length && today > q.end;
  return { q, sales, collected, paid, net, bmo, amex, picks: picks.length, pending, complete, until, invoiceBasis,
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
  const ib = x.invoiceBasis;
  v.push(['', ib ? 'Sales: everything invoiced or paid this quarter, paid yet or not' : 'Sales (Bank: consulting + lawn + tire sales + other revenue)', x.sales.total, 'GST34 line 101']);
  v.push(['', '   Consulting revenue', x.sales.consulting]);
  v.push(['', '   Tire sales and install', x.sales.tires]);
  if (x.sales.lawn) v.push(['', '   Lawn care', x.sales.lawn]);
  if (x.sales.other) v.push(['', "   Other revenue, 'Keep the Change'", x.sales.other]);
  if (ib) v.push(['', `   Invoiced or paid, not in the bank by ${shortDate(ib.end)}` + (ib.first ? '' : ` (less the same at ${shortDate(ib.start)})`), ib.salesAdj]);
  v.push([]);
  v.push(['', ib ? 'HST on those sales (Bank E + Amex E + HST on what is invoiced but not in the bank)' : 'HST collected (Bank E + Amex E)', x.collected.total, 'GST34 line 103']);
  if (ib) { v.push(['', '   from the Bank and Amex tabs', ib.cashCollected]); v.push(['', `   invoiced or paid, not in the bank by ${shortDate(ib.end)}` + (ib.first ? '' : ` (less ${shortDate(ib.start)})`), ib.hstAdj]); }
  v.push(['', 'HST paid on expenses (Bank K + Amex J)', x.paid.total, 'GST34 line 106 (input tax credits)']);
  v.push([]);
  v.push(['', x.net >= 0 ? 'Payable' : '(Refund)', x.net, 'GST34 line 109 (net tax)']);
  v.push([]);
  v.push(['Checks']);
  if (ib) {
    v.push(['', 'HST is owed on the earlier of the invoice date and the day the money comes, so an invoice not paid yet still counts this quarter. ' + (ib.first ? 'This is the first quarter done that way: money that came in for invoices from before Oct 1 is in too, because those quarters were filed when the money came, so every sale is reported once.' : '')]);
    if (ib.atEnd.items.length) { v.push(['', `Invoiced or paid but not in the bank by ${shortDate(ib.end)}:`]); for (const it of ib.atEnd.items.slice(0, 40)) v.push(['', `   ${it.inv ? '#' + it.inv + ' ' : ''}${it.pct ? it.pct + ' ' : ''}${it.name} (${shortDate(it.date)}): ${it.why}`, it.hst]); }
  }
  v.push(['', `Statements in: BMO ${x.bmo.covered.map(span).join(', ') || 'none'}; Amex ${x.amex.covered.map(span).join(', ') || 'none'}.`]);
  if (x.pending && x.pending.lines) v.push(['', `Includes ${x.pending.lines} deposit(s) from ${shortDate(x.pending.from)} on that aren't on a BMO statement yet (Stripe payouts and e-transfers, $${x.pending.sales.toFixed(2)} of sales). They're replaced by the statement lines when it's uploaded.`]);
  if (x.picks) v.push(['', `${x.picks} statement line(s) still marked ❓ are counted under the app's best guess. Pick them under Statements in the app before filing.`]);
  if (x.salesHst != null && !ib) v.push(['', `HST on customer payments received this quarter, from the sales journal: $${x.salesHst.toFixed(2)}. HST collected above comes from what reached the bank, so the two differ by card sales not yet paid out, cash not yet deposited, and Postma Heating consulting (not in the sales journal).`]);
  if (x.profit != null) { v.push([]); v.push(['', 'Sales (from above)', x.sales.total]); v.push(['', 'Expenses before HST (Payables tab)', x.expensesBefore]); v.push(['', 'Quarter profit (rough: no home office, wages from BMO only)', x.profit]); }
  v.push([]);
  v.push(['', 'Not in here: home office HST (your Home Office sheet needs the invoices to confirm HST). Cash purchases count only when their receipt is scanned with "Cash".']);
  return v;
}

export const HST_TAB_OPTS = { cols: 4, money: [[2, 3]], widths: [[0, 120], [1, 460], [3, 260]] };
