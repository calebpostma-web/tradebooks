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

export const onRequestOptions = () => options();

const INSTALL = rim => rim >= 20 ? 40 : rim === 19 ? 36 : rim === 18 ? 33 : rim === 17 ? 29 : 25;
const r2 = n => Math.round(n * 100) / 100;
const ymd = d => new Date(d).toISOString().slice(0, 10);
const plus30 = s => { const d = new Date(s + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + 30); return ymd(d); };

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  const u = new URL(request.url);
  const seq = parseInt(String(u.searchParams.get('inv') || '').replace(/\D/g, ''), 10) || 0;
  let orderNo = String(u.searchParams.get('order') || '').trim().toUpperCase();
  let inv = null;
  if (seq && env.WEBSITE_DB) inv = await env.WEBSITE_DB.prepare('SELECT * FROM invoices WHERE seq = ?1').bind(seq).first().catch(() => null);
  if (!orderNo && inv && inv.order_number) orderNo = String(inv.order_number).toUpperCase();
  const o = /^PCT-[A-Z0-9]{4,}$/.test(orderNo) ? await env.DB.prepare('SELECT * FROM web_orders WHERE order_no = ?1').bind(orderNo).first().catch(() => null) : null;
  if (!inv && !o) return json({ ok: false, error: `No website sale found for invoice ${seq || ''} ${orderNo}`.trim() }, 404);

  const date = o && o.order_date ? o.order_date : inv && inv.created_at ? ymd(inv.created_at) : ymd(Date.now());
  const preTax = o && o.subtotal != null ? +o.subtotal : inv && inv.pre_tax != null ? +inv.pre_tax : inv && inv.total != null ? r2(inv.total / 1.13) : 0;
  const lines = [];
  if (o && o.items) {
    const tires = +o.tires || 0;
    const rim = +((/R(\d{2})\b/i.exec(o.items) || [])[1] || 0);
    const mounted = tires && /mount|install|balance/i.test(o.install || '');
    const installEach = mounted ? INSTALL(rim) : 0;
    const installTotal = r2(tires * installEach);
    const itemsDesc = String(o.items).replace(/;\s*/g, ' + ');
    lines.push({ desc: itemsDesc + ' (order ' + o.order_no + ')', qty: 1, rate: r2(preTax - installTotal) });
    if (installTotal) lines.push({ desc: `Install: mount & balance${rim ? ' (' + rim + '")' : ''}`, qty: tires, rate: installEach });
  } else {
    lines.push({ desc: (inv && inv.description) || 'PC Tires sale', qty: 1, rate: r2(preTax) });
  }
  return json({ ok: true, invoice: {
    invNum: seq ? String(seq) : '',
    client: (inv && inv.customer) || (o && o.customer) || '',
    email: (inv && inv.email) || (o && o.email) || '',
    date, due: plus30(date),
    notes: orderNo ? 'Order ' + orderNo : '',
    hstFlag: 'Yes', category: 'Tire sales', lines,
    website: { seq, orderNo, total: inv ? inv.total : o ? o.total : null },
  } });
}
