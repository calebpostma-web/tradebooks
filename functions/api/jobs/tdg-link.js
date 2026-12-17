// POST /api/jobs/tdg-link { doc: 'INV…', key: 'PCT-…' | '#5073' }  or  { doc, clear: true }
// Ties a TDG invoice to a sale by hand (tires swapped, so the SO and amount changed).
import { authenticateRequest, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const doc = String(b.doc || '').trim().toUpperCase();
  if (!/^(INV|CM)\d{4,}$/.test(doc)) return json({ error: 'Give a TDG invoice number (INV…)' }, 400);
  if (b.clear) await env.DB.prepare('DELETE FROM tdg_links WHERE doc_number = ?1').bind(doc).run();
  else {
    const key = String(b.key || '').trim().toUpperCase();
    // An order (PCT-…) or any sale by its invoice number (#5073, #342282 (2026-11-23), #342287B)
    if (!/^(PCT-[A-Z0-9]{4,}|#\d{4,6}[A-Z]?( \(\d{4}-\d{2}-\d{2}\))?)$/.test(key)) return json({ error: 'Give an order number (PCT-…) or an invoice number (#5073)' }, 400);
    await env.DB.prepare('INSERT INTO tdg_links (doc_number, job_key) VALUES (?1,?2) ON CONFLICT(doc_number) DO UPDATE SET job_key = excluded.job_key, created_at = datetime(\'now\')').bind(doc, key).run();
  }
  const p = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
  if (waitUntil) waitUntil(p);
  return json({ ok: true });
}
