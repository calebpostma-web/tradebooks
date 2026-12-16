// ════════════════════════════════════════════════════════════════════
// GET /api/invoice/get?num=PCT-10377   (or ?row=45)
// One invoice with its lines and payments, so the wizard can reopen it.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../../_shared.js';
import { findInvoice } from '../../_invoices.js';
import { websiteNumbersForOrders } from '../../_invnum.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  const url = new URL(request.url);
  const invNum = (url.searchParams.get('num') || '').trim();
  const sheetRow = parseInt(url.searchParams.get('row') || '', 10) || 0;
  if (!invNum && !sheetRow) return json({ ok: false, error: 'num or row is required' }, 400);
  const res = await findInvoice(env, auth.userId, { invNum, sheetRow });
  if (!res.ok) return json({ ok: false, error: res.error });
  if (!res.invoice) return json({ ok: false, error: `Invoice ${invNum || '#' + sheetRow} not found` }, 404);
  // A website order's row is shown under its website invoice number (#5061), not the order number
  const inv = res.invoice, seq = (await websiteNumbersForOrders(env, [inv.invNum]))[String(inv.invNum || '').toUpperCase()];
  if (seq) return json({ ok: true, invoice: { ...inv, orderNo: inv.invNum, invNum: String(seq) } });
  return json({ ok: true, invoice: inv });
}
