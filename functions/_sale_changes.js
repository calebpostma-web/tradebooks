// ════════════════════════════════════════════════════════════════════
// CHANGES TO A SALE made by a person: a note, a payment the website didn't record,
// money in the bank tied to its invoice, an invoice made for money that came with none.
// One place, so the app's buttons, the phone app, the Ask box and email replies all do
// exactly the same thing and check the same things first.
// ════════════════════════════════════════════════════════════════════

import { loadBooksData, findJobIn, jobKeyOf, jobLabel, longDate, normJobKey } from './_jobs.js';
import { buildStatementTabs, rebuildTabs } from './_statements.js';
import { moneyNoInvoice } from './_noinvoice.js';
import { saveInvoice } from './_invoice_save.js';
import { localDate } from './_stripe.js';

const r2 = n => Math.round(Number(n || 0) * 100) / 100;
const cents = n => Math.round(Number(n || 0) * 100);
const YMD = /^\d{4}-\d{2}-\d{2}$/;
const money = n => '$' + r2(n).toLocaleString('en-CA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const daysApart = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);
const clean = (s, n) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, n);

export const PAY_METHODS = ['Cash', 'Cheque', 'E-transfer', 'Debit', 'Card', 'Direct deposit'];
export function payMethod(m) {
  m = String(m || '').toLowerCase();
  if (/e-?transfer|interac|etransfer|emt/.test(m)) return 'E-transfer';
  if (/direct|eft|bill pay/.test(m)) return 'Direct deposit';
  if (/cash/.test(m)) return 'Cash';
  if (/che(que|ck)/.test(m)) return 'Cheque';
  if (/debit/.test(m)) return 'Debit';
  if (/card|visa|master|amex|credit/.test(m)) return 'Card';
  return null;
}

/** Apr 1 of the fiscal year that was current 120 days ago (the same window the Ask box reads). */
export function booksFrom(today) {
  const d = new Date(today + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() - 120);
  const y = d.getUTCMonth() >= 3 ? d.getUTCFullYear() : d.getUTCFullYear() - 1;
  return `${y}-04-01`;
}

/** The books as they stand: { data, built, from, today }. */
export async function loadBuilt(env, from, to) {
  const today = localDate(new Date().toISOString());
  from = from || booksFrom(today); to = to || today;
  const data = await loadBooksData(env, from, to);
  data.today = today;
  return { data, built: buildStatementTabs(data), from, to, today };
}

const usable = j => j && !j.test && !j.moved && !j.voided;
const cantUse = j => !j ? null : j.moved ? `was moved to ${j.moved.into}` : j.voided ? 'is a void invoice' : j.test ? 'is a test charge' : null;

/** A payment to record on a sale. Returns { ok: {...display + save fields} } or { error }. */
export function checkPayment(jobs, input, today) {
  const j = findJobIn(jobs, input.sale);
  if (!j) return { error: `I can't find a sale numbered "${clean(input.sale, 40)}".` };
  if (!usable(j)) return { error: `${jobLabel(j)} ${cantUse(j)}, so a payment can't go on it.` };
  const amount = r2(input.amount);
  if (!(amount > 0)) return { error: 'How much did they pay?' };
  const method = payMethod(input.method);
  if (!method) return { error: 'How did they pay: cash, cheque, e-transfer, debit, card or direct deposit?' };
  const date = YMD.test(input.date || '') ? input.date : today;
  if (date > today) return { error: 'The payment date is in the future.' };
  const owing = r2(Math.max(0, j.balance) / 100);
  if (owing <= 0) return { error: `${jobLabel(j)} is already paid in full (${j.status}).` };
  if (amount > owing + 5) return { error: `${jobLabel(j)} only owes ${money(owing)}; ${money(amount)} is more than that.` };
  const dup = j.payments.find(p => p.amount === cents(amount) && p.date && Math.abs(daysApart(p.date, date)) <= 3);
  if (dup) return { error: `${jobLabel(j)} already has a ${money(amount)} payment on ${longDate(dup.date)} (${dup.method}).` };
  return { ok: { kind: 'payment', key: jobKeyOf(j), label: jobLabel(j), amount, date, method, owingBefore: owing, owingAfter: r2(Math.max(0, owing - amount)), note: clean(input.note, 200) || null } };
}

/** A note to keep on a sale. Returns { ok } or { error }. */
export function checkNote(jobs, input) {
  const j = findJobIn(jobs, input.sale);
  if (!j) return { error: `I can't find a sale numbered "${clean(input.sale, 40)}".` };
  const note = clean(input.note, 500);
  if (note.length < 2) return { error: 'What should the note say?' };
  return { ok: { kind: 'note', key: jobKeyOf(j), label: jobLabel(j), note } };
}

/**
 * Does a sale with this number exist? Asked straight of the tables (a few indexed reads), without building the
 * whole books: saving a note must stay light (Cloudflare's CPU allowance per request is small).
 * Returns the key to save under, or null.
 */
export async function saleKeyLight(env, key) {
  const k = normJobKey(key);
  if (!k) return null;
  const one = async (db, sql, ...b) => { try { return db ? await db.prepare(sql).bind(...b).first() : null; } catch (e) { return null; } };
  if (k.startsWith('PCT-')) {
    return (await one(env.DB, 'SELECT 1 x FROM web_orders WHERE order_no = ?1', k)) || (await one(env.WEBSITE_DB, 'SELECT 1 x FROM invoices WHERE order_number = ?1', k)) ? k : null;
  }
  if (!k.startsWith('#')) return null;
  const n = k.slice(1);
  if (/^\d+$/.test(n) && (await one(env.WEBSITE_DB, 'SELECT 1 x FROM invoices WHERE seq = ?1', +n))) return k;
  const dated = /^(\S+) \((\d{4}-\d{2}-\d{2})\)$/.exec(n);
  if (dated) return (await one(env.DB, 'SELECT 1 x FROM old_invoices WHERE upper(number) = ?1 AND inv_date = ?2', dated[1], dated[2])) ? k : null;
  const olds = await one(env.DB, 'SELECT COUNT(*) c FROM old_invoices WHERE upper(number) = ?1', n);
  return olds && olds.c === 1 ? k : null;      // a number used twice needs its date: the heavy check sorts that out
}

export function paymentStmt(env, p, author) {
  return env.DB.prepare('INSERT INTO manual_payments (job_key, pay_date, method, amount, note) VALUES (?1,?2,?3,?4,?5)')
    .bind(p.key, p.date, p.method, p.amount, clean((author ? author + (p.note ? ': ' : '') : '') + (p.note || ''), 300) || null);
}
export function noteStmt(env, n, author) {
  return env.DB.prepare('INSERT INTO job_notes (job_key, note, author) VALUES (?1,?2,?3)').bind(n.key, clean(n.note, 500), author || 'app');
}

/** Money in the bank, booked as a sale, with no invoice: for [from, to]. */
export async function unbilledList(env, from, to) {
  const b = await loadBuilt(env, from, to);
  return { from: b.from, to: b.to, websiteOk: !!b.data.websiteOk, ...moneyNoInvoice(b.data, b.built, b.from, b.to) };
}

async function findMoney(env, source) {
  if (!/^(et|line):.{3,200}$/.test(String(source || ''))) return { error: 'Which deposit?' };
  const b = await loadBuilt(env);
  const list = moneyNoInvoice(b.data, b.built, b.from, b.to);
  const item = list.items.find(i => i.source === source) || list.hidden.find(i => i.source === source);
  return item ? { item, ...b } : { error: 'That money is already on a sale, or is too old to change here. Refresh the list.' };
}

/** Make the invoice for money that came with none: number from the shared series, dated the day the money came, paid by that money. */
export async function invoiceForMoney(env, userId, input, ctx) {
  const f = await findMoney(env, input.source);
  if (f.error) return { status: 409, body: { error: f.error } };
  const item = f.item;
  const client = clean(input.client, 120) || item.who;
  const desc = clean(input.desc, 200);
  if (!client) return { status: 400, body: { error: 'Who paid? Type the customer name.' } };
  if (!desc) return { status: 400, body: { error: 'What was it for? (tire swap, flat repair, tires…)' } };
  const total = input.total != null && input.total !== '' ? r2(input.total) : item.amount;
  if (!(total > 0) || total < item.amount - 5 || total > 100000) return { status: 400, body: { error: `The invoice total can't be less than the ${money(item.amount)} that came in (a round-up of up to $5 is fine).` } };
  const consulting = item.kind === 'consulting';
  const sub = r2(total / 1.13), hstAmt = r2(total - sub);
  const r = await saveInvoice(env, userId, {
    company: consulting ? 'Postma Contracting Inc.' : 'PC Tires', invNum: '', dateVal: item.date, dueVal: item.date, client, email: '', desc,
    sub, hstAmt, total, hst: 'Yes', category: consulting ? 'Consulting Revenue' : 'Tire sales', sheetRow: null,
    notes: `Paid by ${item.how.toLowerCase()} on ${longDate(item.date)}.`, lines: [{ desc, qty: 1, rate: sub, amt: sub }],
    paidBy: { date: item.date, method: item.how.toLowerCase(), amount: Math.min(item.amount, total) },
  });
  if (!r.ok) return { status: r.http || 500, body: { error: r.error || 'Could not save the invoice' } };
  const key = '#' + String(r.invNum).replace(/^#/, '');
  await env.DB.batch([
    env.DB.prepare(`INSERT INTO money_links (source, job_key, reason) VALUES (?1,?2,'invoice made for it')
      ON CONFLICT(source) DO UPDATE SET job_key = excluded.job_key, reason = excluded.reason, created_at = datetime('now')`).bind(item.source, key),
    noteStmt(env, { key, note: `Invoice made ${longDate(f.today)} for the ${money(item.amount)} ${item.how.toLowerCase()} that came on ${longDate(item.date)}${item.who ? ' from ' + item.who : ''}. No invoice was made at the time.` }, 'auto'),
  ]);
  rebuildTabs(ctx, item.date);
  return { status: 200, body: { ok: true, invNum: String(r.invNum).replace(/^#/, ''), total, client, date: item.date } };
}

/** Tie money in the bank to the invoice it paid, say no invoice is wanted, or undo either. */
export async function linkMoney(env, input, ctx) {
  const source = String(input.source || '');
  if (input.undo) {
    if (!/^(et|line):.{3,200}$/.test(source)) return { status: 400, body: { error: 'Which deposit?' } };
    await env.DB.prepare('DELETE FROM money_links WHERE source = ?1').bind(source).run();
    rebuildTabs(ctx);
    return { status: 200, body: { ok: true, undone: true } };
  }
  const f = await findMoney(env, source);
  if (f.error) return { status: 409, body: { error: f.error } };
  const item = f.item;
  if (input.none) {
    await env.DB.prepare(`INSERT INTO money_links (source, job_key, reason) VALUES (?1,NULL,?2)
      ON CONFLICT(source) DO UPDATE SET job_key = NULL, reason = excluded.reason, created_at = datetime('now')`).bind(source, clean(input.reason, 200) || 'no invoice wanted').run();
    return { status: 200, body: { ok: true, hidden: true } };
  }
  const j = findJobIn(f.built.jobs, input.key);
  if (!j) return { status: 404, body: { error: `I can't find a sale numbered "${clean(input.key, 40)}".` } };
  if (!usable(j)) return { status: 409, body: { error: `${jobLabel(j)} ${cantUse(j)}.` } };
  // The money must have somewhere to land: a balance still owing, or the same payment already typed on the sale
  const c = cents(item.amount), et = source.startsWith('et:');
  const typed = j.payments.some(p => !p.etRef && !p.depositLine && (p.source === 'website' || p.source === 'manual') && p.amount > 0 && p.amount <= c && c - p.amount <= 500
    && (et ? /e-?transfer|cash/i.test(p.method || '') : !/card|stripe|visa|mastercard|amex|debit/i.test(p.method || '')));
  if (!typed && !(j.balance > 0 && c <= j.balance + 500))
    return { status: 409, body: { error: j.balance > 0 ? `${jobLabel(j)} only owes ${money(j.balance / 100)}; this is ${money(item.amount)}.` : `${jobLabel(j)} is already paid in full by other money (${j.methods || 'paid'}). Pick another invoice, or make a new one for this.` } };
  const key = jobKeyOf(j);
  await env.DB.prepare(`INSERT INTO money_links (source, job_key, reason) VALUES (?1,?2,'tied by hand')
    ON CONFLICT(source) DO UPDATE SET job_key = excluded.job_key, reason = excluded.reason, created_at = datetime('now')`).bind(source, key).run();
  rebuildTabs(ctx, item.date);
  return { status: 200, body: { ok: true, key, label: jobLabel(j) } };
}
