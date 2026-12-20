// ════════════════════════════════════════════════════════════════════
// WHAT THE COMPANY OWES ANDREA AND CALEB (Caleb, Dec 19: "when should we pay
// that back?" — the home share, and everything else that runs through the
// "Andrea Loan" column). The accountant's name for it: due to shareholder.
//
// One running account for the fiscal year, built from what is already in
// the books (nothing typed twice):
//   + the home office share (rate × each household bill before HST, as on
//     her Home Office sheet's "Due to Shareholder")
//   + money they put into the company; company bills they paid themselves
//     (cash receipts); tips banked with the shop's deposits
//   − money the company paid them that is not wages; personal things the
//     company paid for (Bank "Andrea Loan", Amex "Shareholder")
// A positive balance = the company owes them: it can be paid out at any
// time, and it is not income. Negative = they owe the company.
//
// The balance on the first day of the fiscal year comes from last year's
// financial statements ("Due to shareholder"). Until it is typed in, the
// honest answer is "what has built up since the lowest point of the year".
// ════════════════════════════════════════════════════════════════════

import { CATS } from './_bank.js';

const r2 = n => Math.round(n * 100) / 100;
const FQ = ['Apr to Jun', 'Jul to Sep', 'Oct to Dec', 'Jan to Mar'];
const quarterOf = ymd => { const y = +ymd.slice(0, 4), m = +ymd.slice(5, 7); const i = m >= 4 ? Math.floor((m - 4) / 3) : 3; return { i, label: `${FQ[i]} ${y}` }; };

export const OWNER_KINDS = {
  home: 'Home office share (house bills you paid)',
  paidForCo: 'Company bills you paid yourselves (cash)',
  putIn: 'Money you put into the company',
  tip: 'Tips banked with the shop\'s money (yours, not the shop\'s)',
  tookOut: 'Paid to you, or personal things the company paid for',
};

/**
 * bank / amex: tab rows (buildStatementTabs). homeBills: home_bills rows. rate: home office rate.
 * opening: balance on `from` (number) or null when not entered. Amounts: + the company owes them more.
 */
export function ownerAccount({ bank = [], amex = [], homeBills = [], rate = 0.2, from, to, opening = null }) {
  const lines = [];
  const colB = CATS.andreaLoan[1], colA = CATS.shareholder[2];
  const inRange = r => r.date && r.date >= from && r.date <= to;
  for (const r of bank) {
    if (!inRange(r)) continue;
    const v = +r.cells[colB] || 0; if (!v) continue;
    const amount = r2(-v), name = String(r.cells[1] || '');
    const kind = amount < 0 ? 'tookOut' : r.cash ? 'paidForCo' : /\btip\b/i.test(name) ? 'tip' : 'putIn';
    lines.push({ date: r.date, what: name, amount, kind, account: r.cash ? 'Cash' : 'BMO', lineId: r.lineId || null, confirm: !!r.pick });
  }
  for (const r of amex) {
    if (!inRange(r)) continue;
    const v = +r.cells[colA] || 0; if (!v) continue;
    const amount = r2(-v);
    lines.push({ date: r.date, what: String(r.cells[1] || ''), amount, kind: amount < 0 ? 'tookOut' : 'putIn', account: 'AMEX', lineId: r.lineId || null, confirm: !!r.pick });
  }

  // Home office: each bill's share on the day it was paid; shown by quarter
  const quarters = new Map();
  for (const b of homeBills) {
    if (!b.bill_date || b.bill_date < from || b.bill_date > to) continue;
    const q = quarterOf(b.bill_date), share = (b.total - (b.hst || 0)) * rate;
    if (!quarters.has(q.label)) quarters.set(q.label, { label: q.label, order: b.bill_date.slice(0, 4) + q.i, bills: 0, total: 0, raw: 0, hstShare: 0, kinds: new Set() });
    const g = quarters.get(q.label);
    g.bills++; g.total = r2(g.total + b.total); g.raw += share; g.hstShare = r2(g.hstShare + (b.hst || 0) * rate); g.kinds.add(b.kind);
    lines.push({ date: b.bill_date, what: `Home office: ${b.kind}`, amount: r2(share), kind: 'home', account: 'Home', billId: b.id, hidden: true });
  }
  const home = [...quarters.values()].sort((a, b) => a.order.localeCompare(b.order)).map(g => ({
    label: g.label, bills: g.bills, total: g.total, share: r2(g.raw), hstShare: g.hstShare,
    // Her sheet has mortgage interest and home insurance every quarter: without them the share is still short
    missing: ['Interest on Mortgage', 'Home insurance'].filter(k => !g.kinds.has(k)),
  }));
  // per-bill rounding vs her sheet's "rate × the quarter's total": keep the quarter figure, put the cents on the last bill
  for (const g of home) {
    const mine = lines.filter(l => l.kind === 'home' && quarterOf(l.date).label === g.label);
    const diff = r2(g.share - r2(mine.reduce((t, l) => t + l.amount, 0)));
    if (diff && mine.length) mine[mine.length - 1].amount = r2(mine[mine.length - 1].amount + diff);
  }

  lines.sort((a, b) => a.date.localeCompare(b.date) || b.amount - a.amount);
  const groups = {};
  for (const k of Object.keys(OWNER_KINDS)) groups[k] = 0;
  let run = 0, low = null;
  for (const l of lines) {
    groups[l.kind] = r2(groups[l.kind] + l.amount);
    run = r2(run + l.amount); l.running = run;
    if (run < 0 && (!low || run < low.running)) low = { date: l.date, what: l.what, amount: l.amount, running: run };
  }
  const movement = run;
  const known = opening != null && isFinite(+opening);
  const out = {
    from, to, rate, opening: known ? r2(+opening) : null, movement,
    groups, home,
    lines: lines.filter(l => !l.hidden).map(({ hidden, ...l }) => l),
    toConfirm: lines.filter(l => l.confirm).length,
    low,
  };
  if (known) {
    out.balance = r2(+opening + movement);
    // lowest the account has been this year: below zero = they had been paid more than the company owed
    const lowest = low ? r2(+opening + low.running) : r2(+opening);
    out.lowest = lowest < 0 ? { date: low.date, amount: lowest } : null;
  } else {
    out.balance = null;
    // Built up since the lowest point of the year (usually a repayment of what was owed from before the year)
    out.since = low ? { date: low.date, amount: r2(movement - low.running) } : { date: from, amount: movement };
    // the biggest single payment to them before that point: usually the repayment of what was owed from before the year
    const big = lines.filter(l => l.amount < 0 && l.date <= out.since.date).sort((x, y) => x.amount - y.amount)[0];
    if (low && big) out.since.after = { date: big.date, what: big.what, amount: r2(-big.amount) };
  }
  return out;
}

/** Plain text for the Ask box. */
export function ownerText(o) {
  const m = n => (n < 0 ? '-' : '') + '$' + Math.abs(n).toFixed(2);
  const out = [`WHAT THE COMPANY OWES ANDREA AND CALEB (due to shareholder; also on Reports → "What the company owes you two"). ${o.from} to ${o.to}. + = the company owes them more.`];
  out.push(o.balance != null ? `Balance on ${o.from}: ${m(o.opening)} (typed in from last year's financial statements). Balance today: ${m(o.balance)}.`
    : `The balance on ${o.from} has NOT been entered (it is the "Due to shareholder" line on last year's financial statements), so the true total is not known. Built up since ${o.since.date}, the lowest point of the account this year${o.since.after ? ' (after ' + m(o.since.after.amount) + ' was paid to them on ' + o.since.after.date + ': ' + o.since.after.what + ')' : ''}: ${m(o.since.amount)}. That is what is safe to take, as long as they had not been paid more than the company owed at that point.`);
  out.push(Object.entries(OWNER_KINDS).map(([k, label]) => `${label}: ${m(o.groups[k])}`).join('; ') + '.');
  out.push('Home office share by quarter: ' + (o.home.map(h => `${h.label} ${m(h.share)} (${h.bills} bills${h.missing.length ? '; not in yet: ' + h.missing.join(', ') : ''})`).join('; ') || 'none') + '.');
  if (o.lines.length) out.push('date\twhat\tamount\taccount\n' + o.lines.map(l => `${l.date}\t${String(l.what).replace(/[\t\n]+/g, ' ').slice(0, 70)}\t${m(l.amount)}\t${l.account}${l.confirm ? ' (to confirm)' : ''}`).join('\n'));
  out.push('Paying this balance to them is not pay and not a dividend: no tax, no CPP, not income. A transfer for it is picked as "Andrea Loan" in Statements; a transfer of take-home pay is picked as "Wages". If more is taken than the balance, they owe the company and it has to go back within a year of the company\'s year-end.');
  return out.join('\n');
}

/** Apr 1 that starts the fiscal year containing ymd. */
export function ownerYearStart(ymd) { const y = +ymd.slice(0, 4), m = +ymd.slice(5, 7); return `${m >= 4 ? y : y - 1}-04-01`; }

/** What ownerAccount needs besides the tab rows: this year's home bills, the rate, and the typed-in opening balance. */
export async function loadOwnerInputs(env, fyStart) {
  const out = { homeBills: [], rate: 0.2, opening: null, openingNote: '' };
  try { out.homeBills = (await env.DB.prepare('SELECT id, bill_date, kind, total, hst FROM home_bills WHERE bill_date >= ?1 ORDER BY bill_date').bind(fyStart).all()).results || []; } catch (e) { /* table not there */ }
  try {
    const rows = (await env.DB.prepare("SELECT key, value FROM app_settings WHERE key IN ('home_office_rate', ?1, ?2)").bind('owner_opening:' + fyStart, 'owner_opening_note:' + fyStart).all()).results || [];
    for (const r of rows) {
      if (r.key === 'home_office_rate' && +r.value > 0) out.rate = +r.value;
      else if (r.key === 'owner_opening:' + fyStart && r.value !== '' && isFinite(+r.value)) out.opening = +r.value;
      else if (r.key === 'owner_opening_note:' + fyStart) out.openingNote = r.value || '';
    }
  } catch (e) { /* settings are extra */ }
  return out;
}
