// ════════════════════════════════════════════════════════════════════
// GET /api/reports/phone → Caleb's phone page (aibookkeeper.ca/money)
//
// Money: tire-shop sales this quarter, margin after TDG + Stripe, net after
// shop costs (advertising, wages and fixed assets left out), and net again
// after the shop's share of the house. Plus AR.
// Cash: money in over the last 7 days (e-transfers, Stripe payouts), Stripe
// payouts on the way, TDG holding, Amex owing.
// Built from the same job records and statement rows as the sheet tabs.
// ════════════════════════════════════════════════════════════════════

import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate, quarterOf } from '../../_stripe.js';
import { buildStatementTabs } from '../../_statements.js';
import { salesLog } from '../../_reports.js';
import { payablesRows } from '../../_payables.js';
import { CATS } from '../../_bank.js';
import { arapFrom } from '../../_arap.js';
import { homeSummary } from '../../_home.js';
import { fiscalStart } from '../../_books_tabs.js';

const r2 = n => Math.round(n * 100) / 100;
const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;
const addDays = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
// Not a running cost of the shop: tires (counted per sale from TDG's invoices), wages, advertising (stopped), fixed assets
const LEFT_OUT = new Set(['Advertising and promotion', 'Management salary', 'Amortization (fixed asset)']);

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  const q = quarterOf(today);
  const prevQ = quarterOf(addDays(q.start, -1));
  try {
    const from = fiscalStart(today) < prevQ.start ? fiscalStart(today) : prevQ.start;
    const data = await loadBooksData(env, from, today);
    data.today = today;
    const t = buildStatementTabs(data);

    // ── Tire shop this quarter
    const log = salesLog(t.jobs, q.start, today).filter(r => r.type !== 'Consulting');   // the tire shop only
    const sum = (a, f) => r2(a.reduce((s, x) => s + (+f(x) || 0), 0));
    const sales = sum(log, r => r.subtotal), gross = sum(log, r => r.profit);
    const pay = payablesRows(t.bank, t.amex, data.tdgDocs || [], data.statements || [], q.start, q.end)
      .filter(r => r.column !== CATS.tiresCogs[0] && !LEFT_OUT.has(r.heading) && (r.expense || r.pick));
    const byHeading = new Map();
    for (const r of pay) { const k = r.pick ? 'Not sorted yet' : (r.heading || 'Other'); byHeading.set(k, (byHeading.get(k) || 0) + r.before); }
    const costs = sum(pay, r => r.before);
    const net = r2(gross - costs);

    // Shop's share of the house: this quarter's bills, or last quarter's while this one isn't entered
    let house = { amount: 0, from: '' };
    try {
      const rate = +((await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'home_office_rate'").first()) || {}).value || 0.2;
      const bills = (await env.DB.prepare('SELECT * FROM home_bills WHERE bill_date BETWEEN ?1 AND ?2').bind(prevQ.start, q.end).all()).results || [];
      const cur = homeSummary(bills, rate, q.start, q.end), prev = homeSummary(bills, rate, prevQ.start, prevQ.end);
      house = cur.rows.length ? { amount: cur.allocated, from: q.label } : { amount: prev.allocated, from: prevQ.label, estimate: true };
    } catch (e) { /* home_bills not migrated */ }
    const netAfterHouse = r2(net - house.amount);

    const end = acct => (data.statements || []).filter(s => s.account === acct).map(s => s.period_end).sort().slice(-1)[0] || null;

    // ── Cash in, last 7 days
    const weekAgo = addDays(today, -6);
    const etIn = (t.etransfers || []).filter(r => r.e && r.e.direction === 'in' && r.e.done && r.e.et_date >= weekAgo && r.e.et_date <= today)
      .map(r => ({ date: r.e.et_date, what: 'E-transfer', name: r.e.name, amount: r2(r.e.amount),
        note: r.job ? [r.job.pct || r.job.key, r.job.name].filter(Boolean).join(' ') : (r.kind === 'owner' ? 'Owner money' : r.kind === 'unmatched-in' ? 'Not matched to a sale' : (r.note || '')) }));
    const payouts = (data.payouts || []).filter(p => p.arrival_date >= weekAgo && p.arrival_date <= today && p.status === 'paid')
      .map(p => ({ date: p.arrival_date, what: 'Stripe payout', name: 'Card sales', amount: r2(p.amount / 100), note: '' }));
    const cashIn = [...etIn, ...payouts].sort((a, b) => b.date.localeCompare(a.date));

    // ── Waiting: who owes us, Stripe on the way, TDG holding, Amex
    const x = arapFrom(data, fiscalStart(today), today);

    return json({
      asOf: today,
      quarter: q.label, quarterStart: q.start, quarterEnd: q.end,
      shop: {
        jobs: log.length, tires: log.reduce((s, r) => s + (r.tires || 0), 0), sales, tdg: sum(log, r => r.tdgCost), fees: sum(log, r => r.stripeFee),
        gross, grossPct: pct(gross, sales), costs, costLines: [...byHeading].map(([k, v]) => ({ heading: k, amount: r2(v) })).sort((a, b) => b.amount - a.amount),
        net, netPct: pct(net, sales), house, netAfterHouse, netAfterHousePct: pct(netAfterHouse, sales),
        costsThrough: { bmo: end('BMO'), amex: end('AMEX') },
      },
      ar: { total: x.arTotal, customers: x.ar.customers.map(c => ({ customer: c.customer, invoice: c.invoice, order: c.order, owing: c.owing, age: c.age, note: c.note || '' })),
        customersTotal: x.ar.customersTotal, stripe: x.ar.stripe, stripeTotal: x.ar.stripeTotal, tdgHeld: x.ar.tdgHeld },
      cashIn, cashInTotal: sum(cashIn, r => r.amount),
      amexOwing: x.ap.amexOwing, amexAsOf: x.ap.cardApp ? x.ap.cardApp.asOf : (x.ap.amex ? x.ap.amex.statementEnd : null),
    });
  } catch (e) { return json({ error: 'Could not load the books: ' + e.message }, 500); }
}
