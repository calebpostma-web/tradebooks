// POST /api/money/invoice  { source, client?, desc, total? }
// Makes the invoice for money that came in with none. The amount, the day it came and (for an e-transfer)
// the name are read from the books, never typed. The new invoice is paid by that money.
import { authenticateRequest, json, options } from '../../_shared.js';
import { invoiceForMoney } from '../../_sale_changes.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  try {
    const r = await invoiceForMoney(env, auth.userId, b, { waitUntil });
    return json(r.body, r.status);
  } catch (e) { return json({ error: 'Could not make the invoice: ' + e.message }, 500); }
}
