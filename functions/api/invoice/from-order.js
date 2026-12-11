// ════════════════════════════════════════════════════════════════════
// GET /api/invoice/from-order?inv=5005&order=PCT-3322TG
// A new invoice for the Invoice Wizard, filled in from a pctires.ca sale, so
// Caleb can edit it from the "Edit invoice" link in the order email (add a TPMS,
// take off install, change a price) and save + send it.
// Website invoice (WEBSITE_DB) = number, customer, email, totals. Order email
// (web_orders) = the items and the install. The website stores no price per
// item, so install is worked out from the price list by rim size
// (pctires.ca service-pricing.js "mountnew") and the tires are the rest.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../../_shared.js';


import { draftFromOrder } from '../../_invoice_draft.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  const u = new URL(request.url);
  const r = await draftFromOrder(env, u.searchParams.get('inv'), u.searchParams.get('order'));
  const http = r.http; delete r.http;
  return json(r, http || 200);
}
