// GET /api/money/unbilled?from=YYYY-MM-DD&to=YYYY-MM-DD
// Money that reached BMO, is booked as a sale, and has no invoice behind it (functions/_noinvoice.js).
// Default: this fiscal quarter to today.
import { authenticateRequest, json, options } from '../../_shared.js';
import { unbilledList } from '../../_sale_changes.js';
import { localDate, quarterOf } from '../../_stripe.js';
import { nextInvoiceNumber } from '../../_invnum.js';

const YMD = /^\d{4}-\d{2}-\d{2}$/;
export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const url = new URL(request.url);
  const today = localDate(new Date().toISOString());
  const from = YMD.test(url.searchParams.get('from') || '') ? url.searchParams.get('from') : quarterOf(today).start;
  const to = YMD.test(url.searchParams.get('to') || '') ? url.searchParams.get('to') : today;
  try {
    const list = await unbilledList(env, from, to);
    let next = null;
    try { next = await nextInvoiceNumber(env); } catch (e) {}
    return json({ ...list, nextNumber: next });
  } catch (e) { return json({ error: 'Could not build the list: ' + e.message }, 500); }
}
