// POST /api/jobs/payment  { id, amount?, date?, method? }   fix a payment typed in the app (manual_payments)
//                         { id, remove: true }              take it off the sale
// Andrea, Dec 17: she typed $100 where she meant $160 and had no way to change it.
// Nothing is deleted: a payment taken off is re-keyed 'REPLACED:<sale>' and a change keeps what it was in the note.
// Only payments typed in the app (the website's own payments are changed on the reader). The reader follows (site sync).
import { authenticateRequest, json, options } from '../../_shared.js';
import { mirrorPayments } from '../../_site_sync.js';
import { rebuildTabs } from '../../_statements.js';

const METHODS = ['Cash', 'Cheque', 'E-transfer', 'Debit', 'Card', 'Direct deposit'];
const today = () => new Date(Date.now() - 5 * 3600e3).toISOString().slice(0, 10);
const money = n => '$' + (+n).toFixed(2);

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const id = parseInt(b.id, 10);
  if (!(id > 0)) return json({ error: 'Which payment?' }, 400);
  const row = await env.DB.prepare('SELECT id, job_key, pay_date, method, amount, note FROM manual_payments WHERE id = ?1').bind(id).first();
  if (!row || String(row.job_key).startsWith('REPLACED:')) return json({ error: 'That payment is not on a sale any more. Reload the page.' }, 409);
  const was = `${money(row.amount)} ${String(row.method || '').toLowerCase()} dated ${row.pay_date}`;
  const add = t => ((row.note ? row.note + ' | ' : '') + t).slice(0, 600);
  let out;
  if (b.remove) {
    await env.DB.prepare('UPDATE manual_payments SET job_key = ?2, note = ?3 WHERE id = ?1')
      .bind(id, 'REPLACED:' + row.job_key, add(`Taken off ${row.job_key} in the app on ${today()} (was ${was}). Kept, not deleted.`)).run();
    out = { ok: true, removed: true, key: row.job_key };
  } else {
    const amount = b.amount != null && b.amount !== '' ? Math.round(+b.amount * 100) / 100 : +row.amount;
    const date = b.date || row.pay_date;
    const method = b.method || row.method;
    if (!(amount > 0) || amount > 1e6) return json({ error: 'Type the amount that was paid' }, 400);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date > today()) return json({ error: 'Pick the day it was paid (not in the future)' }, 400);
    if (!METHODS.includes(method)) return json({ error: 'How was it paid?' }, 400);
    if (Math.abs(amount - row.amount) < 0.005 && date === row.pay_date && method === row.method) return json({ ok: true, same: true, key: row.job_key });
    await env.DB.prepare('UPDATE manual_payments SET amount = ?2, pay_date = ?3, method = ?4, note = ?5 WHERE id = ?1')
      .bind(id, amount, date, method, add(`Changed in the app on ${today()}: was ${was}.`)).run();
    out = { ok: true, key: row.job_key, amount, date, method };
  }
  try { out.site = await mirrorPayments(env); } catch (e) { out.site = { ok: false }; }
  rebuildTabs({ waitUntil }, row.pay_date);
  return json(out);
}
