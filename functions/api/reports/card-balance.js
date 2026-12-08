// POST /api/reports/card-balance { balance, asOf? }  — the Amex app's "Current Balance", for AP between statements.
import { authenticateRequest, json, options } from '../../_shared.js';
import { localDate } from '../../_stripe.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const balance = Math.round(+String(b.balance).replace(/[$,\s]/g, '') * 100) / 100;
  if (!isFinite(balance)) return json({ error: 'Type the balance, e.g. 8239.58' }, 400);
  const asOf = /^\d{4}-\d{2}-\d{2}$/.test(b.asOf || '') ? b.asOf : localDate(new Date().toISOString());
  await env.DB.prepare(`INSERT INTO card_balances (account, as_of, balance) VALUES ('AMEX', ?1, ?2)
    ON CONFLICT(account, as_of) DO UPDATE SET balance = excluded.balance, created_at = datetime('now')`).bind(asOf, balance).run();
  const p = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
  if (waitUntil) waitUntil(p);
  return json({ ok: true, asOf, balance });
}
