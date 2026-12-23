// POST /api/receipts/log { date, vendor, total, hst, category, account, driveUrl, refund }
// refund: true = a return / credit memo: total and HST are stored below zero, and the books take them off the expense.
// Called by the Receipt Scanner after it saves a receipt; the books match it to a statement line.
import { authenticateRequest, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const total = Math.round(Math.abs(+b.total) * 100) / 100;
  if (!(total > 0)) return json({ error: 'No total on the receipt' }, 400);
  const date = /^\d{4}-\d{2}-\d{2}$/.test(b.date || '') ? b.date : null;
  const hst = b.hst !== '' && b.hst != null && isFinite(+b.hst) ? Math.round(Math.abs(+b.hst) * 100) / 100 : null;
  const s = (x, n) => x ? String(x).slice(0, n) : null;
  const sign = b.refund === true ? -1 : 1;
  if (sign < 0) {   // the same return slip twice would take the money off twice
    const dup = await env.DB.prepare('SELECT id FROM receipts WHERE total = ?1 AND rcpt_date IS ?2 AND account IS ?3 LIMIT 1').bind(-total, date, s(b.account, 60)).first();
    if (dup) return json({ ok: true, duplicatesBlocked: 1 });
  }
  await env.DB.prepare('INSERT INTO receipts (rcpt_date, vendor, total, hst, category, account, drive_url) VALUES (?1,?2,?3,?4,?5,?6,?7)')
    .bind(date, s(b.vendor, 120), sign * total, hst == null ? null : sign * hst, s(b.category, 80), s(b.account, 60), s(b.driveUrl, 400)).run();
  return json({ ok: true });
}
