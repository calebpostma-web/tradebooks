// GET /api/statements/review?from=&to=  → statement lines as the Bank / Amex tabs show them,
// with the ones that need Andrea's pick marked, plus the category list.
import { authenticateRequest, json, options } from '../../_shared.js';
import { statementRows } from '../../_statements.js';
import { localDate } from '../../_stripe.js';

const YMD = /^\d{4}-\d{2}-\d{2}$/;
export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const u = new URL(request.url);
  const today = localDate(new Date().toISOString());
  const from = YMD.test(u.searchParams.get('from') || '') ? u.searchParams.get('from') : today.slice(0, 5) + '01-01';
  const to = YMD.test(u.searchParams.get('to') || '') ? u.searchParams.get('to') : today;
  try { return json({ from, to, ...(await statementRows(env, from, to)) }); }
  catch (e) { return json({ error: 'Could not load statements: ' + e.message }, 500); }
}
