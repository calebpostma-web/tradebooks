// ════════════════════════════════════════════════════════════════════
// CURRENT AR AND AP (Caleb, Dec 7: "a current AR and current AP")
//
// As of today, from the same job records as the other tabs.
//   AR (owed to us)  customers with a balance owing · Stripe money on its way
//                    to BMO · TDG orders with no invoice (to check: a refund
//                    may be owed on the card)
//   AP (we owe)      Amex balance on the last uploaded statement · TDG
//                    invoices / credits since then (from TDG's emails)
// The books are cash basis; this is the "who owes what today" view the
// accountant asks for at year end (it feeds the Adjusting Entries too).
// ════════════════════════════════════════════════════════════════════

import { buildJobs } from './_jobs.js';
import { salesLog } from './_reports.js';

const r2 = n => Math.round(n * 100) / 100;
const days = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);

export function arapFrom(data, from, today) {
  const { jobs, tdg } = buildJobs(data);

  // ── AR: customers
  const customers = salesLog(jobs, from, today)
    .filter(r => r.balance > 0.004)
    .map(r => ({ date: r.date, invoice: r.invoice || '', order: r.order || '', customer: r.customer || '', what: String(r.description || r.type || '').slice(0, 80),
      total: r.total, paid: r.paid, owing: r.balance, age: days(r.date, today), deposit: r.deposit || 0, saleKey: r.key, notes: r.notes || [] }))
    .sort((a, b) => a.date.localeCompare(b.date));
  const byKey = new Map(jobs.map(j => [j.pct || ('#' + j.invoiceNo), j]));
  for (const c of customers) {
    const j = byKey.get(c.order) || byKey.get('#' + String(c.invoice).replace(/^#/, ''));
    c.key = c.order || (c.invoice ? '#' + String(c.invoice).replace(/^#/, '') : '');   // order number first: corrections saved earlier are keyed that way
    if (j && j.adjust && j.adjust.action === 'ok') { c.note = 'Checked: ' + (j.adjust.note || 'correct as it is.'); c.checked = true; }
  }
  for (const c of customers) {
    if (c.checked) continue;
    const twin = customers.find(o => o !== c && !o.checked && o.customer && o.customer.toLowerCase() === c.customer.toLowerCase() && Math.abs(o.total - c.total) < 0.01 && Math.abs(days(o.date, c.date)) <= 21);
    c.note = twin ? `Same customer and amount as ${twin.order || twin.invoice} (${twin.date}): a duplicate order? If both are real, mark it checked.`
      : c.age > 30 ? 'Over 30 days. If it was paid in cash, by cheque or at the counter before Nov 10, the app can\'t see it: confirm and record the payment on the website.'
      : c.paid > 0 ? 'Deposit paid; balance due at install.' : '';
  }

  // ── AR: Stripe payouts not in the bank yet
  const stripe = (data.payouts || []).filter(p => p.status !== 'paid' || p.arrival_date > today)
    .map(p => ({ date: p.arrival_date, amount: r2(p.amount / 100), status: p.status }))
    .sort((a, b) => a.date.localeCompare(b.date));

  // ── AR (to check): TDG orders with no TDG invoice after a week
  const tdgCheck = jobs.filter(j => j.tdgOpen && j.date >= from && j.date <= today)
    .map(j => ({ date: j.date, order: j.pct || '', customer: j.name || '', waiting: !!(j.adjust && j.adjust.action === 'ok'), waitNote: j.adjust && j.adjust.note || '', tdgCost: j.tdgTotal != null ? r2(j.tdgTotal / 100) : null, so: j.tdgSo || '',
      // TDG invoices no sale claims, from the order date to 3 weeks after: the likely replacement if the tires were swapped
      candidates: ((tdg && tdg.purchases) || []).filter(d => days(j.date, d.doc_date) >= -1 && days(j.date, d.doc_date) <= 21)
        .map(d => ({ number: d.number, date: d.doc_date, amount: r2(d.amount), so: d.so || '' })) }));

  // ── TDG account (their monthly statement): negative = TDG owes us. Customer Deposits = TDG charged the
  //    card for an order it hasn't invoiced. Recent ones are orders on their way; old ones are money TDG is holding.
  const ts = data.tdgStatement || null;
  let tdgAccount = null;
  if (ts) {
    const docs = ts.docs.map(d => {
      const job = tdgCheck.find(t => t.tdgCost != null && Math.abs(t.tdgCost + d.owing) < 0.01) || null;
      // Caleb marked the order "checked" (e.g. tires only just arrived): TDG's invoice will use the deposit, nothing owed back
      return { ...d, age: days(d.date, ts.stmt_date), order: job ? job.order : '', customer: job ? job.customer : '', waiting: !!(job && job.waiting), waitNote: job ? job.waitNote : '' };
    });
    for (const d of docs) if (d.order) { const t = tdgCheck.find(x => x.order === d.order); t.heldByTdg = `${d.number} on TDG's ${ts.stmt_date} statement`; }
    tdgAccount = { date: ts.stmt_date, balance: r2(ts.balance), docs, held: r2(-docs.filter(d => d.owing < 0 && d.age > 7 && !d.waiting).reduce((a, d) => a + d.owing, 0)) };
  }

  // ── AP: Amex
  const amexSt = (data.statements || []).filter(s => s.account === 'AMEX').sort((a, b) => a.period_end.localeCompare(b.period_end)).slice(-1)[0] || null;
  const since = amexSt ? amexSt.period_end : null;
  const tdgSince = (data.tdgDocs || []).filter(d => since && d.doc_date > since && d.doc_date <= today)
    .map(d => ({ date: d.doc_date, number: d.number, kind: d.kind, amount: r2((d.kind === 'credit' ? -1 : 1) * d.amount) }))
    .sort((a, b) => a.date.localeCompare(b.date));
  // Amex payments made from BMO after the statement, if that BMO statement is in
  const paidSince = (data.statementLines || []).filter(l => since && l.account === 'BMO' && l.line_date > since && l.amount < 0 && /AMEX|AMERICAN EXPRESS/i.test(l.description))
    .map(l => ({ date: l.line_date, amount: r2(-l.amount) }));
  const bmoEnd = (data.statements || []).filter(s => s.account === 'BMO').map(s => s.period_end).sort().slice(-1)[0] || null;

  const sum = (a, f) => r2(a.reduce((t, x) => t + (+f(x) || 0), 0));
  const ar = { customers, customersTotal: sum(customers, x => x.owing), stripe, stripeTotal: sum(stripe, x => x.amount), tdgCheck, tdgAccount, tdgHeld: tdgAccount ? tdgAccount.held : 0 };
  const ap = {
    amex: amexSt ? { statementEnd: amexSt.period_end, balance: amexSt.closing, paidSince, paidSinceTotal: sum(paidSince, x => x.amount), bmoEnd } : null,
    tdgSince, tdgSinceTotal: sum(tdgSince, x => x.amount),
  };
  ap.amexOwing = ap.amex ? r2(ap.amex.balance - ap.amex.paidSinceTotal + ap.tdgSinceTotal) : null;
  // A balance typed in from the Amex app beats the statement estimate when it's newer
  const cb = data.cardBalance;
  if (cb && (!amexSt || cb.as_of > amexSt.period_end)) {
    const after = (data.tdgDocs || []).filter(d => d.doc_date > cb.as_of && d.doc_date <= today)
      .map(d => ({ date: d.doc_date, number: d.number, kind: d.kind, amount: r2((d.kind === 'credit' ? -1 : 1) * d.amount) }));
    ap.cardApp = { asOf: cb.as_of, balance: r2(cb.balance), tdgAfter: after, tdgAfterTotal: sum(after, x => x.amount) };
    ap.amexOwing = r2(cb.balance + ap.cardApp.tdgAfterTotal);
  }
  // A positive TDG balance is money owed to TDG (AP)
  if (tdgAccount && tdgAccount.balance > 0) ap.tdgOwing = tdgAccount.balance;
  return { asOf: today, from, ar, ap, arTotal: r2(ar.customersTotal + ar.stripeTotal + ar.tdgHeld), apTotal: ap.amexOwing == null ? null : r2(ap.amexOwing + (ap.tdgOwing || 0)) };
}

const fmtD = ymd => ymd;

/** Sheet values for the 📌 AR & AP tab. */
export function arapTabValues(x, syncedAt) {
  const v = [];
  const blank = () => v.push([]);
  v.push(['AR and AP', `as of ${x.asOf}`]);
  v.push(['', `Who owes PC Tires money, and what PC Tires owes, today. Built from the website orders and invoices, Stripe, the e-transfer emails, TDG's emails and the statements uploaded in the app. Updated ${syncedAt}.`]);
  blank();
  v.push(['OWED TO US (AR)', '', '', '', '', 'Total', x.arTotal]);
  blank();
  v.push(['Customers with a balance owing', '', '', '', '', '', x.ar.customersTotal]);
  v.push(['Date', 'Invoice / order', 'Customer', 'What', 'Sale total', 'Paid', 'Owing', 'Days', 'Note']);
  if (!x.ar.customers.length) v.push(['', 'None']);
  for (const c of x.ar.customers) v.push([fmtD(c.date), [c.invoice && '#' + String(c.invoice).replace(/^#/, ''), c.order].filter(Boolean).join(' / '), c.customer, c.what, c.total, c.paid, c.owing, c.age, c.note]);
  blank();
  v.push(['Stripe card sales on their way to BMO', '', '', '', '', '', x.ar.stripeTotal]);
  if (!x.ar.stripe.length) v.push(['', 'None: every Stripe payout has reached the bank.']);
  for (const s of x.ar.stripe) v.push([fmtD(s.date), 'Stripe payout', s.status.replace('_', ' '), '', '', '', s.amount]);
  if (x.ar.tdgAccount) {
    const t = x.ar.tdgAccount;
    blank();
    v.push([`TDG account (their statement of ${t.date}): ${t.balance < 0 ? 'TDG owes us $' + (-t.balance).toFixed(2) : t.balance > 0 ? 'we owe TDG $' + t.balance.toFixed(2) : 'nothing owing'}`, '', '', '', '', '', x.ar.tdgHeld || '']);
    v.push(['Date', 'TDG document', 'Type', 'Order (if matched)', 'Amount', '', '', 'Days', 'Note']);
    for (const d of t.docs) v.push([fmtD(d.date), d.number, d.type, [d.order, d.customer].filter(Boolean).join(' '), d.owing, '', '', d.age,
      d.owing < 0 ? (d.waiting ? 'Order on its way (checked' + (d.waitNote ? ': ' + d.waitNote : '') + '): TDG\'s invoice will use this up.' : d.age > 7 ? 'TDG charged the card and is holding the money: ask for a refund to the Amex, or use it on the next order. Counted as owed to us.' : 'Order on its way: TDG\'s invoice will use this up.') : '']);
  }
  if (x.ar.tdgCheck.length) {
    blank();
    v.push(['To check: TDG orders with no TDG invoice after a week (if the order was cancelled, TDG owes a refund on the Amex)']);
    v.push(['Date', 'Order', 'Customer', 'TDG SO', 'TDG cost', '', '', '', 'Unlinked TDG invoices from around then (link the right one in the app: Reports, AR and AP)']);
    for (const t of x.ar.tdgCheck) v.push([fmtD(t.date), t.order, t.customer, t.so, t.tdgCost == null ? '' : t.tdgCost, '', '', '', t.heldByTdg ? 'TDG is holding this money as a credit: ' + t.heldByTdg : (t.candidates.map(d => `${d.number} ${d.date} $${d.amount.toFixed(2)}${d.so ? ' ' + d.so : ''}`).join('; ') || 'none')]);
  }
  blank();
  v.push(['WE OWE (AP)', '', '', '', '', 'Total', x.apTotal == null ? 'No Amex statement uploaded yet' : x.apTotal]);
  blank();
  if (x.ap.cardApp) {
    const a = x.ap.cardApp;
    v.push(['Amex', '', '', '', '', '', x.apTotal]);
    v.push([fmtD(a.asOf), 'Current balance in the Amex app (typed in)', '', '', '', '', a.balance]);
    for (const t of a.tdgAfter) v.push([fmtD(t.date), t.number, t.kind === 'credit' ? 'TDG credit since' : 'TDG invoice since', '', '', '', t.amount]);
    v.push(['', 'Update it any time on the Reports page (AR and AP card) with the Amex app\'s Current Balance.']);
  } else if (x.ap.amex) {
    const a = x.ap.amex;
    v.push(['Amex', '', '', '', '', '', x.apTotal]);
    v.push([fmtD(a.statementEnd), 'Balance on the last Amex statement uploaded', '', '', '', '', a.balance]);
    for (const p of a.paidSince) v.push([fmtD(p.date), 'Paid from BMO', '', '', '', '', -p.amount]);
    if (!a.paidSince.length) v.push(['', a.bmoEnd && a.bmoEnd > a.statementEnd ? 'No Amex payment on the BMO statements since then.' : 'Any payment since then will show once the next BMO statement is uploaded.']);
    v.push(['', `TDG charges and credits since ${a.statementEnd} (from TDG's emails)`, '', '', '', '', x.ap.tdgSinceTotal]);
    for (const t of x.ap.tdgSince) v.push([fmtD(t.date), t.number, t.kind === 'credit' ? 'credit' : 'invoice', '', '', '', t.amount]);
    v.push(['', 'Other Amex purchases since the last statement (gas, Amazon…) show once the next Amex statement is uploaded.']);
  }
  blank();
  v.push(['', 'Not in here yet: HST owing to CRA for the quarter, Prema invoices not yet paid (Prema is paid by e-transfer when it delivers), and anything paid in cash.']);
  return v;
}

export const ARAP_TAB_OPTS = { cols: 9, money: [[4, 7]], widths: [[1, 220], [2, 200], [3, 260], [8, 460]] };
