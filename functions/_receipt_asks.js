// ════════════════════════════════════════════════════════════════════
// "IS THIS THE E-TRANSFER? SEND THE RECEIPT."  (Caleb, Dec 19)
//
// Darren Hogan's order #5067 was paid by an e-transfer (from Diana Hogan, memo "Tires") that the books matched
// on their own. The reader showed it paid; nobody told the customer. The website only emails a receipt when a
// payment is recorded on its reader page, and an order the books already marked paid can't be recorded there.
//
// Caleb did not want receipts going out on a name-and-amount guess. So every e-transfer the books put on a
// website order by themselves becomes a question in the phone app (and on Reports, and one email to the books
// inbox): "E-transfer from X: is it for #NNNN? Yes, email the receipt / Yes, no receipt / Not this one".
// Nothing reaches a customer until a person taps.
//
//  - send: the books write a row in the website's D1 (receipt_requests: only the books can write there, so the
//    row itself is the permission) and call POST pctires.ca/terminal { action: 'books_receipt', id }. The
//    website builds its normal receipt for the order and sends it once (its own dedupe).
//  - yes:  right sale, no receipt wanted.
//  - no:   not this sale. The matcher never puts that e-transfer on that sale again (data.receiptNos →
//          matchEtransfers), so the money goes to "Money with no invoice" to be tied to the right one.
//
// Website orders only (invoices.kind = 'order'): they are the ones with a receipt on the website.
// ════════════════════════════════════════════════════════════════════

import { rebuildTabs } from './_statements.js';
import { localDate } from './_stripe.js';
import { normJobKey } from './_jobs.js';

/** E-transfers from this day on are asked about. Earlier ones are not: no burst of old questions. */
export const RECEIPT_ASKS_FROM = '2026-12-19';
const WEBSITE_TERMINAL = 'https://pctires.ca/terminal';
const EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/;
const r2 = n => Math.round(n * 100) / 100;
const clean = (s, n) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, n);
const shift = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);

/** The asks the finished sale records call for: one per e-transfer the books attached to a website order. Pure. */
export function receiptAsksFrom(jobs, today) {
  const lo = [RECEIPT_ASKS_FROM, shift(today, -21)].sort()[1];
  const out = [];
  for (const j of jobs) {
    if (j.test || j.moved || j.voided || j.cancelled) continue;
    const inv = j.invoice;
    if (!inv || inv.kind !== 'order' || !inv.order_number || inv.old) continue;
    for (const p of j.payments || []) {
      if (p.source !== 'etransfer' || !p.etRef || !(p.amount > 0) || !p.date || p.date < lo) continue;
      const key = '#' + inv.seq;
      out.push({
        id: 'ref:' + p.etRef + '|' + key, et_id: 'ref:' + p.etRef, et_ref: p.etRef, job_key: key,
        invoice_no: String(inv.seq), order_no: inv.order_number, customer: j.name || '',
        email: clean((j.order && j.order.email) || inv.email || '', 200),
        amount: r2(p.amount / 100), et_name: p.from || '', et_date: p.date, memo: clean(p.note, 200), how: p.how || '',
        sale_total: r2(j.total / 100), owing_after: r2(Math.max(0, j.balance) / 100),
      });
    }
  }
  return out;
}

/**
 * Called by the tabs rebuild. New matches become questions; a question whose match is gone (tied elsewhere,
 * the order cancelled) is closed as 'gone' and comes back if the match does. Answered ones are left alone.
 */
export async function syncReceiptAsks(env, jobs, today) {
  const want = receiptAsksFrom(jobs, today);
  const have = (await env.DB.prepare("SELECT id, status FROM receipt_asks WHERE status IN ('ask','gone') OR et_date >= ?1").bind(shift(today, -30)).all()).results || [];
  const byId = new Map(have.map(h => [h.id, h]));
  const stmts = [];
  let added = 0;
  for (const w of want) {
    const h = byId.get(w.id);
    if (!h) added++;
    else if (h.status !== 'ask' && h.status !== 'gone') continue;
    stmts.push(env.DB.prepare(`INSERT INTO receipt_asks (id, et_id, et_ref, job_key, invoice_no, order_no, customer, email, amount, et_name, et_date, memo, how, sale_total, owing_after, status)
        VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11,?12,?13,?14,?15,'ask')
        ON CONFLICT(id) DO UPDATE SET customer = excluded.customer, email = excluded.email, amount = excluded.amount, sale_total = excluded.sale_total,
          owing_after = excluded.owing_after, how = excluded.how, status = 'ask'`)
      .bind(w.id, w.et_id, w.et_ref, w.job_key, w.invoice_no, w.order_no, w.customer, w.email, w.amount, w.et_name, w.et_date, w.memo, w.how, w.sale_total, w.owing_after));
  }
  const wanted = new Set(want.map(w => w.id));
  let gone = 0;
  for (const h of have) if (h.status === 'ask' && !wanted.has(h.id)) { stmts.push(env.DB.prepare("UPDATE receipt_asks SET status = 'gone' WHERE id = ?1 AND status = 'ask'").bind(h.id)); gone++; }
  if (stmts.length) await env.DB.batch(stmts);
  return { ok: true, open: want.filter(w => { const h = byId.get(w.id); return !h || h.status === 'ask' || h.status === 'gone'; }).length, added, gone };
}

const shape = r => ({
  id: r.id, amount: r.amount, from: r.et_name || '', date: r.et_date, memo: r.memo || '', how: r.how || '',
  key: r.job_key, invoice: r.invoice_no, order: r.order_no, customer: r.customer || '', email: r.email || '',
  total: r.sale_total, owingAfter: r.owing_after, status: r.status, sentTo: r.sent_to || '', answeredAt: r.answered_at || '',
});

/** For the app: the questions still open, and the last few that were answered (so a tap can be seen to have landed). */
export async function listReceiptAsks(env) {
  const [a, d] = await env.DB.batch([
    env.DB.prepare("SELECT * FROM receipt_asks WHERE status = 'ask' ORDER BY et_date DESC, created_at DESC LIMIT 20"),
    env.DB.prepare("SELECT * FROM receipt_asks WHERE status IN ('sent','yes','no') ORDER BY answered_at DESC LIMIT 5"),
  ]);
  return { asks: (a.results || []).map(shape), done: (d.results || []).map(shape) };
}

/** Questions not yet emailed to the books inbox. One email covers all of them; mark them told once it is sent. */
export async function receiptAsksToTell(env) {
  const rows = (await env.DB.prepare("SELECT * FROM receipt_asks WHERE status = 'ask' AND notified_at IS NULL ORDER BY et_date, created_at LIMIT 10").all()).results || [];
  return rows.map(shape);
}
export async function markReceiptAsksTold(env, asks) {
  if (asks.length) await env.DB.batch(asks.map(a => env.DB.prepare("UPDATE receipt_asks SET notified_at = datetime('now') WHERE id = ?1").bind(a.id)));
}

const money = n => '$' + (+n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
const title = s => String(s || '').toLowerCase().replace(/(^|[\s\-'])\S/g, c => c.toUpperCase());

/** The email to the books inbox (never to a customer). Markdown: sendAlert turns it into a readable email. */
export function receiptAskEmail(asks) {
  const one = asks.length === 1 ? asks[0] : null;
  const subject = one
    ? `E-transfer ${money(one.amount)} from ${title(one.from) || 'a customer'}: is it for #${one.invoice} ${one.customer}?`
    : `${asks.length} e-transfers came in: are these the right invoices?`;
  const lines = asks.map(a => `- **${money(a.amount)}** from ${title(a.from) || '(no name)'} on ${a.date}${a.memo ? ` (message: "${a.memo}")` : ''} → **#${a.invoice} ${a.customer}**, invoice ${money(a.total)}, `
    + (a.owingAfter > 0 ? `${money(a.owingAfter)} still owing after it` : 'paid in full with it')
    + (a.email ? '. Receipt would go to ' + a.email : '. No email address on the order'));
  const text = [
    asks.length === 1 ? 'An e-transfer came in and the books matched it to an order:' : 'E-transfers came in and the books matched them to orders:',
    '', ...lines, '',
    'Open the phone app (aibookkeeper.ca/go) and tap one of:',
    '',
    '- **Yes, email the receipt**: the customer gets the normal PC Tires receipt.',
    '- **Yes, no receipt**: right invoice, nothing is sent.',
    '- **Not this one**: the money comes off that invoice and goes to "Money with no invoice".',
    '',
    'Nothing is sent to the customer until one of you taps.',
  ].join('\n');
  return { subject, text };
}

/**
 * POST /api/money/receipt { id, answer: 'send' | 'yes' | 'no', email? }
 * Returns { status, body }.
 */
export async function answerReceiptAsk(env, input, ctx, who) {
  const id = clean(input.id, 200), answer = String(input.answer || '');
  if (!id || !/^(send|yes|no)$/.test(answer)) return { status: 400, body: { error: 'Which e-transfer, and what is the answer?' } };
  const row = await env.DB.prepare('SELECT * FROM receipt_asks WHERE id = ?1').bind(id).first();
  if (!row) return { status: 404, body: { error: 'That question is not on the list any more. Refresh the page.' } };
  if (row.status === 'sent') return { status: 200, body: { ok: true, already: true, sent: true, to: row.sent_to } };
  if (row.status !== 'ask') return { status: 409, body: { error: 'That one was already answered. Refresh the page.' } };
  const stamp = (status, to) => env.DB.prepare("UPDATE receipt_asks SET status = ?2, sent_to = ?3, answered_at = datetime('now'), answered_by = ?4 WHERE id = ?1 AND status = 'ask'")
    .bind(id, status, to || null, who || 'app');

  if (answer === 'yes') { await stamp('yes').run(); return { status: 200, body: { ok: true } }; }

  if (answer === 'no') {
    // Not this sale: the matcher is told (receiptNos), a tie made by hand to this sale is taken off, the tabs rebuild
    await env.DB.batch([
      stamp('no'),
      env.DB.prepare("DELETE FROM money_links WHERE source = ?1 AND (UPPER(job_key) = ?2 OR UPPER(job_key) = ?3)").bind('et:' + row.et_id, normJobKey(row.job_key), String(row.order_no || '').toUpperCase()),
    ]);
    rebuildTabs(ctx, row.et_date);
    return { status: 200, body: { ok: true, off: true, label: `#${row.invoice_no} ${row.customer || ''}`.trim() } };
  }

  // send: the website's own receipt for the order, to the address on the order (or the one typed in)
  if (!env.WEBSITE_DB) return { status: 500, body: { error: 'The website database is not connected.' } };
  const typed = clean(input.email, 200);
  if (typed && !EMAIL_RE.test(typed)) return { status: 400, body: { error: "That email address doesn't look right." } };
  const to = typed || row.email;
  if (!to) return { status: 400, body: { error: 'There is no email address on this order. Type one in.', needEmail: true } };
  const payId = 'books:et:' + row.et_ref;
  const pay = await env.WEBSITE_DB.prepare('SELECT invoice_seq FROM payments WHERE id = ?1').bind(payId).first();
  if (!pay || String(pay.invoice_seq) !== String(row.invoice_no))
    return { status: 409, body: { error: 'The website does not show this e-transfer on that order yet. Try again in a few minutes.' } };
  await env.WEBSITE_DB.prepare(`INSERT INTO receipt_requests (payment_id, invoice_seq, email, requested_at) VALUES (?1,?2,?3,?4)
      ON CONFLICT(payment_id) DO UPDATE SET email = excluded.email, requested_at = excluded.requested_at`)
    .bind(payId, +row.invoice_no, typed && typed.toLowerCase() !== String(row.email || '').toLowerCase() ? typed : null, new Date().toISOString()).run();
  let out = {}, okHttp = false;
  try {
    const res = await fetch(WEBSITE_TERMINAL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ action: 'books_receipt', id: payId }) });
    okHttp = res.ok; out = await res.json().catch(() => ({}));
  } catch (e) { out = { error: 'The website did not answer: ' + e.message }; }
  if (!okHttp || !out.sent) return { status: 502, body: { error: out.error || 'The receipt was not sent. Try again.' } };
  const sentTo = out.to || to;
  await env.DB.batch([
    stamp('sent', sentTo),
    env.DB.prepare('INSERT INTO job_notes (job_key, note, author) VALUES (?1,?2,?3)')
      .bind(row.job_key, `Receipt emailed to ${sentTo} on ${localDate(new Date().toISOString())} for the ${money(row.amount)} e-transfer${row.et_name ? ' from ' + title(row.et_name) : ''}.`, 'auto'),
  ]);
  return { status: 200, body: { ok: true, sent: true, to: sentTo } };
}
