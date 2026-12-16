// ════════════════════════════════════════════════════════════════════
// MONEY IN WITH NO INVOICE
//
// Andrea, Dec 15: three questions in one morning were the same question —
// "who is this deposit, and is there an invoice?" (Postma $3,817.50, Alex $55,
// Krystle Dillon's extra $123.45). This is the one list that answers it:
// every amount that reached BMO, is booked as a sale, and has no sale record
// behind it. From here she makes the invoice in one tap (name, amount and the
// day the money came are already known), ties it to an invoice that exists,
// or says no invoice is wanted. Read-only: nothing here changes the books.
// ════════════════════════════════════════════════════════════════════

import { nameScore } from './_etransfer.js';
import { jobKeyOf, jobLabel } from './_jobs.js';

const r2 = n => Math.round(n * 100) / 100;
const daysApart = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);
const shift = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
const title = s => String(s || '').toLowerCase().replace(/(^|[\s\-'])\S/g, c => c.toUpperCase());

/**
 * built = buildStatementTabs(data): { jobs, etransfers, deposits, bank }.
 * Returns { items, hidden, total }. An item's `source` is 'et:<e-transfer id>' when the Interac
 * email is known, else 'line:<statement line id>'.
 */
export function moneyNoInvoice(data, built, from, to) {
  const etRows = built.etransfers || [];
  const used = new Set(built.bank.filter(r => r.et).map(r => r.et));     // emails already paired with a statement line
  const links = new Map((data.moneyLinks || []).map(l => [l.source, l]));
  const byId = new Map((data.statementLines || []).map(l => [l.id, l]));
  const jobs = (built.jobs || []).filter(j => !j.test && !j.moved && !j.voided && j.date);
  const items = [], hidden = [];
  for (const r of built.bank) {
    const amt = r.cells[2];
    if (!r.lineId || !r.cells[0] || !(amt > 0) || r.date < from || r.date > to) continue;
    if (r.source === 'stripe' || r.cat !== 'hstSalesSplit' || r.revCat === 'keepChange') continue;   // not booked as a sale
    if (r.job || built.deposits.has(r.lineId)) continue;                                              // a sale already holds it
    const src = byId.get(r.lineId) || { description: /\|ET\|/.test(r.lineId) ? 'INTERAC e-Transfer Received' : '' };
    const D = String(src.description || '').toUpperCase();
    if (/STRIPE/.test(D)) continue;
    // The Interac email behind this line (a line Andrea categorized herself was never paired by the Bank tab)
    let e = r.et || null;
    if (!e && /E-?TRANSFER/.test(D)) {
      const row = etRows.filter(x => !used.has(x.e) && x.e.direction === 'in' && x.kind !== 'notice' && Math.abs(x.e.amount - amt) < 0.005
        && daysApart(x.e.et_date, r.date) >= -1 && daysApart(x.e.et_date, r.date) <= 5)
        .sort((a, b) => Math.abs(daysApart(a.e.et_date, r.date)) - Math.abs(daysApart(b.e.et_date, r.date)))[0];
      if (row) { used.add(row.e); e = row.e; if (row.kind === 'sale' && row.job) continue; }
    }
    const typed = String(r.lineId).match(/^PENDING\|DEP\|(\d+)$/);
    const source = e ? 'et:' + e.id : typed ? 'dep:' + typed[1] : (src.typedDep != null ? 'dep:' + src.typedDep : 'line:' + r.lineId);
    if (!e && !typed && String(r.lineId).startsWith('PENDING|')) continue;      // not on a statement yet and no email: nothing stable to tie to
    const lk = links.get(source) || links.get('line:' + r.lineId);
    const who = e ? title(e.name) : /POSTMA/.test(D) ? 'Postma Heating & Cooling' : '';
    const date = e ? e.et_date : r.date;
    const item = {
      source, date, bankDate: r.date, amount: r2(amt), who, memo: (e && e.memo) || '',
      how: e ? 'E-transfer' : typed ? 'Deposit typed in from the BMO app' : /E-?TRANSFER/.test(D) ? 'E-transfer' : /ABM|ATM/.test(D) ? 'Cash or cheque at the bank machine' : /POSTMA|DIRECT DEPOSIT|BILL PAYMENT/.test(D) ? 'Direct deposit' : 'Deposit',
      label: String(r.cells[1] || src.description || ''), kind: r.revCat || 'tireSales',
      bookedAs: r.revCat === 'consulting' ? 'Consulting' : r.revCat === 'lawn' ? 'Lawn care' : 'Tire sale',
      pending: !!r.pending, typed: !!typed || src.typedDep != null, canSplit: !e && !/E-?TRANSFER|POSTMA/.test(D),
    };
    if (lk && !lk.job_key) { hidden.push({ ...item, reason: lk.reason || '' }); continue; }
    // Sales this money could belong to: same name, or the same total, in the three months around it
    const c = Math.round(amt * 100);
    const lo = shift(date, -90), hi = shift(date, 90);          // plain string compares: this runs for every sale
    item.suggest = jobs.filter(j => j.date >= lo && j.date <= hi)
      .map(j => ({ j, sc: who ? nameScore(j.name, who) : 0, same: Math.abs(j.total - c) <= 500 }))
      .filter(x => x.sc >= 2 || x.same)
      .sort((a, b) => (b.sc + (b.same ? 2 : 0)) - (a.sc + (a.same ? 2 : 0)) || Math.abs(daysApart(a.j.date, date)) - Math.abs(daysApart(b.j.date, date)))
      .slice(0, 5).map(x => ({ key: jobKeyOf(x.j), label: jobLabel(x.j), date: x.j.date, total: r2(x.j.total / 100), owing: r2(Math.max(0, x.j.balance) / 100) }));
    items.push(item);
  }
  items.sort((a, b) => b.date.localeCompare(a.date) || b.amount - a.amount);
  // Deposits already split across sales by hand: listed so a split can be looked at or taken back
  const splits = [];
  for (const r of built.bank) {
    if (!r.split || !r.date || r.date < from || r.date > to) continue;
    const src = byId.get(r.lineId) || {};
    const t = String(r.lineId).match(/^PENDING\|DEP\|(\d+)$/);
    splits.push({ source: t ? 'dep:' + t[1] : src.typedDep != null ? 'dep:' + src.typedDep : 'line:' + r.lineId, date: r.date, amount: r2(r.cells[2]),
      pending: !!r.pending, parts: r.split.map(p => ({ amount: p.amount, label: p.job ? jobLabel(p.job) : p.kind === 'sale' ? (p.missing || '?') + ' (not found)' : p.kind === 'keep' ? 'Keep the Change' : (p.note || 'tip') })) });
  }
  splits.sort((a, b) => b.date.localeCompare(a.date));
  return { items, hidden, splits, total: r2(items.reduce((t, i) => t + i.amount, 0)) };
}
