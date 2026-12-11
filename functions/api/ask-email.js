// POST /api/ask-email  { ticket }
// Called only by the order-intake Worker when someone replies to the weekly email. The ticket is a random id
// the Worker has just written to D1 (email_asks) for one of the allowed senders: single use, five minutes.
// 'ask' runs the Ask box for that question; 'apply' / 'cancel' settles a parked proposal after a YES / NO reply.
import { json, options } from '../_shared.js';
import { runAsk } from './ask.js';
import { applyProposal } from './ask-apply.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const id = String(b.ticket || '');
  if (!/^[0-9a-f-]{36}$/.test(id)) return json({ error: 'No ticket' }, 400);
  const claim = await env.DB.prepare("UPDATE email_asks SET used_at = datetime('now') WHERE id = ?1 AND used_at IS NULL AND created_at >= datetime('now','-5 minutes')").bind(id).run();
  if (!claim.meta || !claim.meta.changes) return json({ error: 'Ticket not valid' }, 403);
  const t = await env.DB.prepare('SELECT * FROM email_asks WHERE id = ?1').bind(id).first();
  if (!t) return json({ error: 'Ticket not valid' }, 403);
  if (t.kind === 'ask') {
    if (!env.ANTHROPIC_API_KEY) return json({ error: 'AI key not set on the server' }, 500);
    const r = await runAsk(env, t.user_id, String(t.question || '').slice(0, 4000), []);
    return json(r.body, r.status);
  }
  if (t.kind === 'apply' || t.kind === 'cancel') {
    const r = await applyProposal(env, t.user_id, t.proposal_id, t.kind === 'cancel', waitUntil);
    return json(r.body, r.status);
  }
  return json({ error: 'Unknown ticket' }, 400);
}
