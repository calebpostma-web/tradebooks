// GET  /api/money/deposit?date=YYYY-MM-DD   cash / cheques recorded on sales and not deposited yet, and sales owing (the form's lists)
// POST /api/money/deposit                   a deposit typed in from the BMO app, or one deposit split across sales (_sale_changes.js saveDeposit)
import { authenticateRequest, json, options } from '../../_shared.js';
import { depositChoices, saveDeposit } from '../../_sale_changes.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  try { return json(await depositChoices(env, new URL(request.url).searchParams.get('date'))); }
  catch (e) { return json({ error: 'Could not build the list: ' + e.message }, 500); }
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  try { const r = await saveDeposit(env, b, { waitUntil }); return json(r.body, r.status); }
  catch (e) { return json({ error: 'Could not save: ' + e.message }, 500); }
}
