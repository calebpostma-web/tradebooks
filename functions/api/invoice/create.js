// ════════════════════════════════════════════════════════════════════
// POST /api/invoice/create
// Create an invoice row in 🧾 Invoices — or UPDATE an existing one in place
// when body.invoice.sheetRow is given (the wizard reopened it).
//
// CASH BASIS: creating/updating an invoice does NOT write to the ledger.
// Revenue reaches 📒 Transactions either when a bank deposit is imported
// and matched (/api/import/confirm-match) or when a cash payment is
// recorded (/api/invoice/pay). Updating an invoice never touches payments
// already recorded; it recomputes status/balance from them.
//
// Stored per row: the header fields (B..Q), the line items as JSON (R)
// so the invoice can be reopened and edited, and payments as JSON (S).
// ════════════════════════════════════════════════════════════════════

import { authenticateRequest, json, options } from '../../_shared.js';
import { saveInvoice } from '../../_invoice_save.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  let body;
  try { body = await request.json(); } catch { return json({ ok: false, error: 'Invalid JSON' }, 400); }
  const r = await saveInvoice(env, auth.userId, body.invoice || {});
  const http = r.http; delete r.http;
  return json(r, http || 200);
}
