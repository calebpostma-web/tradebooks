// GET  /api/money/receipt                                   e-transfers the books matched to an order, waiting for a yes or no
// POST /api/money/receipt { id, answer: 'send', email? }     yes: email the customer the website's receipt
//                         { id, answer: 'yes' }              yes, but no receipt
//                         { id, answer: 'no' }               not this sale: the money comes off it
// functions/_receipt_asks.js. Light on purpose: one small table, no books build (the Pages plan's CPU limit).
import { authenticateRequest, json, options } from '../../_shared.js';
import { listReceiptAsks, answerReceiptAsk } from '../../_receipt_asks.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  try { return json(await listReceiptAsks(env)); }
  catch (e) { return json({ asks: [], done: [], error: e.message }); }
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  try {
    const r = await answerReceiptAsk(env, b || {}, { waitUntil }, b && b.from === 'phone' ? 'phone' : 'app');
    return json(r.body, r.status);
  } catch (e) { return json({ error: 'Could not save: ' + e.message }, 500); }
}
