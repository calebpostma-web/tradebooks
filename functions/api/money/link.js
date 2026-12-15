// POST /api/money/link  { source, key }            this money paid that invoice
//                       { source, none: true }     no invoice wanted for this one (hides it from the list)
//                       { source, undo: true }     take either back
import { authenticateRequest, json, options } from '../../_shared.js';
import { linkMoney } from '../../_sale_changes.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  try {
    const r = await linkMoney(env, b, { waitUntil });
    return json(r.body, r.status);
  } catch (e) { return json({ error: 'Could not save: ' + e.message }, 500); }
}
