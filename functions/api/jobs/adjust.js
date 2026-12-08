// POST /api/jobs/adjust  { key: 'PCT-…' | '#5001', action: 'cancel' | 'ok' | 'clear', kept?, note? }
// Corrections to a sale the website and Stripe can't know about (functions/_jobs.js applies them).
import { authenticateRequest, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const key = String(b.key || '').trim().toUpperCase().replace(/^#?(\d+)$/, '#$1');
  if (!/^(PCT-[A-Z0-9]{4,}|#\d{4,})$/.test(key)) return json({ error: 'Give an order number (PCT-…) or invoice number (#5…)' }, 400);
  if (b.action === 'clear') {
    await env.DB.prepare('DELETE FROM job_adjustments WHERE job_key = ?1').bind(key).run();
  } else if (b.action === 'cancel' || b.action === 'ok') {
    const kept = b.action === 'cancel' && b.kept !== '' && b.kept != null && isFinite(+b.kept) ? Math.round(+b.kept * 100) / 100 : null;
    await env.DB.prepare(`INSERT INTO job_adjustments (job_key, action, kept, note) VALUES (?1,?2,?3,?4)
      ON CONFLICT(job_key) DO UPDATE SET action = excluded.action, kept = excluded.kept, note = excluded.note, created_at = datetime('now')`)
      .bind(key, b.action, kept, b.note ? String(b.note).slice(0, 300) : null).run();
  } else return json({ error: 'Unknown action' }, 400);
  // Rebuild the books tabs (the Worker throttles itself to once a minute)
  const p = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
  if (waitUntil) waitUntil(p);
  return json({ ok: true, key });
}
