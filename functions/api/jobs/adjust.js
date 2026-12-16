// POST /api/jobs/adjust  { key: 'PCT-…' | '#5001', action: 'cancel' | 'price' | 'ok' | 'merge' | 'clear', kept?, note?, into? }
// merge: key is a walk-in invoice (#5056) that was really part of order `into` (PCT-…)
// payment: { key, action: 'payment', date, method, amount, note? } records money the website missed
// Corrections to a sale the website and Stripe can't know about (functions/_jobs.js applies them).
import { authenticateRequest, json, options } from '../../_shared.js';
import { normJobKey } from '../../_jobs.js';
import { syncToSite } from '../../_site_sync.js';

// PCT-XXXXXX, #5070, and the old numbers: #342287B, #342282 (2026-11-23), #PCI-OCT2026
const KEY_RE = /^(PCT-[A-Z0-9]{4,}|#[A-Z0-9][A-Z0-9 ()\-]{2,40})$/;

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const key = normJobKey(b.key);
  if (!KEY_RE.test(key)) return json({ error: 'Give an order number (PCT-…) or invoice number (#5…)' }, 400);
  if (b.action === 'clear') {
    await env.DB.prepare('DELETE FROM job_adjustments WHERE job_key = ?1').bind(key).run();
  } else if (b.action === 'cancel' || b.action === 'ok' || b.action === 'price') {
    if (b.action === 'price' && !(+b.kept > 0)) return json({ error: 'What was the price?' }, 400);
    const kept = b.action !== 'ok' && b.kept !== '' && b.kept != null && isFinite(+b.kept) ? Math.round(+b.kept * 100) / 100 : null;
    await env.DB.prepare(`INSERT INTO job_adjustments (job_key, action, kept, note) VALUES (?1,?2,?3,?4)
      ON CONFLICT(job_key) DO UPDATE SET action = excluded.action, kept = excluded.kept, note = excluded.note, created_at = datetime('now')`)
      .bind(key, b.action, kept, b.note ? String(b.note).slice(0, 300) : null).run();
  } else if (b.action === 'merge') {
    const into = normJobKey(b.into);
    if (!KEY_RE.test(into) || into === key) return json({ error: 'Which order was it part of? (PCT-…)' }, 400);
    await env.DB.prepare(`INSERT INTO job_adjustments (job_key, action, kept, note) VALUES (?1,'merge',NULL,?2)
      ON CONFLICT(job_key) DO UPDATE SET action = 'merge', kept = NULL, note = excluded.note, created_at = datetime('now')`).bind(key, into).run();
  } else if (b.action === 'payment') {
    const amount = Math.round(+b.amount * 100) / 100;
    if (!(amount > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(b.date || '')) return json({ error: 'Give a date and an amount' }, 400);
    const method = ['Cash', 'Cheque', 'E-transfer', 'Debit', 'Card', 'Direct deposit'].includes(b.method) ? b.method : 'Cash';
    await env.DB.prepare('INSERT INTO manual_payments (job_key, pay_date, method, amount, note) VALUES (?1,?2,?3,?4,?5)').bind(key, b.date, method, amount, b.note ? String(b.note).slice(0, 300) : null).run();
  } else return json({ error: 'Unknown action' }, 400);
  // The pctires.ca reader shows the same payment / price (functions/_site_sync.js)
  const site = b.action === 'payment' || b.action === 'price' || b.action === 'cancel' ? await syncToSite(env, key) : null;
  // Rebuild the books tabs (the Worker throttles itself to once a minute)
  const p = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
  if (waitUntil) waitUntil(p);
  return json({ ok: true, key, site });
}
