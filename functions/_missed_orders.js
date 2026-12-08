// ════════════════════════════════════════════════════════════════════
// MISSED-ORDER ALARM (Caleb, Dec 8 2026)
//
// Since Dec 8 only the Stripe webhook on pctires.ca places card orders (the
// browser path no longer does, which ended the double emails). The risk that
// leaves: if the webhook ever breaks, a customer pays and no order is placed.
// Every 15 minutes (order-intake Worker cron) this lists the website's
// succeeded PaymentIntents from the last 6 hours and checks that each one
// older than 15 minutes has its order invoice in the website's own database
// (invoices.ref 'order:<orderNumber>', or a payment with that stripe_pi).
// processOrder writes that invoice before it sends any email, so a missing
// invoice = the order was never placed. Each PaymentIntent is alerted once.
// ════════════════════════════════════════════════════════════════════

const GRACE_MIN = 15;
const LOOKBACK_H = 6;

export async function findMissedOrders(env, nowMs = Date.now()) {
  const key = env.STRIPE_READ_KEY;
  if (!key || !env.WEBSITE_DB) return { ok: false, reason: 'no Stripe key or website database' };
  const since = Math.floor(nowMs / 1000) - LOOKBACK_H * 3600;
  const r = await fetch(`https://api.stripe.com/v1/payment_intents?limit=100&created[gte]=${since}&expand[]=data.latest_charge`,
    { headers: { Authorization: 'Bearer ' + key } });
  const body = await r.json().catch(() => ({}));
  if (r.status !== 200) return { ok: false, reason: 'Stripe: ' + (body.error && body.error.message || r.status) };

  const due = (body.data || []).filter(pi => pi.status === 'succeeded' && pi.metadata && pi.metadata.source === 'pctires-web'
    && pi.metadata.kind !== 'paylink'
    && ((pi.latest_charge && pi.latest_charge.created) || pi.created) * 1000 <= nowMs - GRACE_MIN * 60e3);
  const all = body.data || [];
  const stats = { seen: all.length, succeeded: all.filter(p => p.status === 'succeeded').length, ours: all.filter(p => p.metadata && p.metadata.source === 'pctires-web').length };
  const missed = [];
  for (const pi of due) {
    const order = String(pi.metadata.orderNumber || '').replace(/-DEP$/i, '');
    const found = await env.WEBSITE_DB.prepare(
      "SELECT 1 FROM invoices WHERE ref = ?1 UNION SELECT 1 FROM payments WHERE stripe_pi = ?2 LIMIT 1")
      .bind('order:' + order, pi.id).first().catch(() => ({ unknown: true }));
    if (!found) missed.push({ pi: pi.id, order, amount: pi.amount_received / 100, at: new Date(((pi.latest_charge && pi.latest_charge.created) || pi.created) * 1000).toISOString() });
  }
  if (!missed.length) return { ok: true, checked: due.length, stats, missed: [] };

  // Alert each PaymentIntent once
  await env.DB.prepare('CREATE TABLE IF NOT EXISTS missed_order_alerts (pi TEXT PRIMARY KEY, order_no TEXT, alerted_at TEXT NOT NULL)').run();
  const fresh = [];
  for (const m of missed) {
    const res = await env.DB.prepare("INSERT OR IGNORE INTO missed_order_alerts (pi, order_no, alerted_at) VALUES (?1, ?2, datetime('now'))").bind(m.pi, m.order).run();
    if (res.meta && res.meta.changes > 0) fresh.push(m);
  }
  return { ok: true, checked: due.length, stats, missed, fresh };
}

export function missedOrdersEmail(fresh) {
  const toronto = iso => new Date(iso).toLocaleString('en-CA', { timeZone: 'America/Toronto', dateStyle: 'medium', timeStyle: 'short' });
  const lines = [
    `Stripe took payment for ${fresh.length === 1 ? 'an order' : fresh.length + ' orders'} on pctires.ca, but after ${GRACE_MIN} minutes the website still hasn't placed ${fresh.length === 1 ? 'it' : 'them'} (no TDG order, no order emails).`, '',
  ];
  for (const m of fresh) lines.push(`  ${m.order || '(no order number)'}  $${m.amount.toFixed(2)}  paid ${toronto(m.at)}  Stripe ${m.pi}`);
  lines.push('', 'What to do:',
    '  1. Stripe dashboard → Developers → Webhooks → the pctires.ca endpoint: look for failed deliveries and the error.',
    '  2. Once it is fixed, press "Resend" on the failed payment_intent.succeeded event; the website then places the order and sends the emails.',
    '  3. If the customer needs the tires today, place the TDG order by hand.',
    '', 'Each payment is reported once. This email comes from the order-intake Worker on aibookkeeper.ca.');
  return { subject: `PC Tires: paid order not placed (${fresh.map(m => m.order || m.pi).join(', ')})`, text: lines.join('\n') };
}
