// ════════════════════════════════════════════════════════════════════
// BOOKS → WEBSITE: what is recorded in AI Bookkeeper also counts on the pctires.ca reader
// (Caleb, Dec 16: "anything on one should happen on the other").
//
// The website keeps each order's balance in its own KV; it also reads its D1 (WEBSITE_DB,
// pctires-invoices) for two things the books write there (pctires functions/terminal.js fromBooks):
//  - payments: every manual_payments row on a website ORDER is copied as payments.id = 'books:<id>'
//    on that order's invoice. Removed or re-keyed (REPLACED:…) rows are taken off again.
//    The books skip 'books:' rows when they read the website's payments (_jobs.js), so nothing counts twice.
//  - price: a `price` adjustment on a website order sets the invoice's pre_tax / tax / total, with a
//    note segment starting "[books]". The reader takes that total the next time the order is opened.
// The other direction (reader → books) is the website's own payments / invoice amounts, which the
// books already read. A price changed at the counter after the books' change wins in the books (_jobs.js).
// Only website orders (invoices.kind = 'order'): walk-ins, app invoices and old 3422xx invoices have no
// balance on the reader.
// ════════════════════════════════════════════════════════════════════

const r2 = n => Math.round(n * 100) / 100;
const money = n => '$' + (+n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
const today = () => new Date(Date.now() - 5 * 3600e3).toISOString().slice(0, 10);

/** Website order invoices by books job key ('PCT-…' and '#5xxx' both map). */
async function orderInvoices(env) {
  const rows = (await env.WEBSITE_DB.prepare("SELECT seq, ref, order_number, pre_tax, tax, total, note, status FROM invoices WHERE kind = 'order'").all()).results || [];
  const by = new Map();
  for (const r of rows) {
    if (/^void/i.test(r.status || '')) continue;
    by.set('#' + r.seq, r);
    if (r.order_number) by.set(String(r.order_number).toUpperCase(), r);
  }
  return by;
}

/**
 * Copy what the books know was paid on a website order to the website; take off what is gone.
 * Without jobs: the manual payments only (ids 'books:<id>'), right after one is saved.
 * With jobs (the tabs rebuild): also e-transfers and deposits the books matched to the sale
 * ('books:et:<Interac ref>', 'books:dep:<statement line>'). Never the website's own payments (they are already there).
 */
export async function mirrorPayments(env, jobs, dry) {
  if (!env.WEBSITE_DB) return { ok: false, why: 'no WEBSITE_DB' };
  if (!jobs && !dry) { try { const on = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'site_sync'").first(); if (!on || on.value !== 'on') return { off: true }; } catch (e) { return { off: true }; } }
  const inv = await orderInvoices(env);
  const want = new Map();
  const add = (key, id, at, method, amount, note) => {
    const i = inv.get(String(key || '').toUpperCase());
    if (!i || !(amount > 0)) return;
    want.set(id, { id, seq: i.seq, at: String(at).slice(0, 10) + 'T17:00:00Z', method: method || 'Payment', amount: r2(amount), note: String(note || '').slice(0, 300) || null });
  };
  if (jobs) {
    for (const j of jobs) {
      if (j.test || j.moved || j.voided || j.cancelled) continue;
      const key = j.pct || (j.invoiceNo ? '#' + j.invoiceNo : j.key);
      for (const p of j.payments || []) {
        if (p.source === 'manual' && p.mid) add(key, 'books:' + p.mid, p.date, p.method, p.amount / 100, p.note);
        else if (p.source === 'etransfer' && p.etRef) add(key, 'books:et:' + p.etRef, p.date, 'E-transfer', p.amount / 100, p.note);
        else if (p.source === 'deposit' && p.depositLine) add(key, 'books:dep:' + p.depositLine, p.date, p.method || 'Deposit', p.amount / 100, p.note);
      }
    }
  } else {
    const mp = (await env.DB.prepare('SELECT id, job_key, pay_date, method, amount, note FROM manual_payments').all()).results || [];
    for (const m of mp) add(m.job_key, 'books:' + m.id, m.pay_date, m.method, +m.amount, m.note);
  }
  const mine = id => jobs ? /^books:/.test(id) : /^books:\d+$/.test(id);
  const have = ((await env.WEBSITE_DB.prepare("SELECT id, invoice_seq, at, method, amount, note FROM payments WHERE id LIKE 'books:%'").all()).results || []).filter(h => mine(h.id));
  const stmts = [];
  let added = 0, changed = 0, removed = 0;
  for (const h of have) {
    const w = want.get(h.id);
    if (!w) { stmts.push(env.WEBSITE_DB.prepare('DELETE FROM payments WHERE id = ?1').bind(h.id)); removed++; continue; }
    if (w.seq === h.invoice_seq && w.at === h.at && w.method === h.method && Math.abs(w.amount - h.amount) < 0.005 && (w.note || null) === (h.note || null)) want.delete(h.id);
    else changed++;
  }
  for (const w of want.values()) {
    if (!have.some(h => h.id === w.id)) added++;
    stmts.push(env.WEBSITE_DB.prepare('INSERT OR REPLACE INTO payments (id, invoice_seq, at, method, amount, stripe_pi, note) VALUES (?1,?2,?3,?4,?5,NULL,?6)')
      .bind(w.id, w.seq, w.at, w.method, w.amount, w.note));
  }
  if (dry) return { ok: true, dry: true, added, changed, removed, want: [...want.values()], remove: have.filter(h => !want.has(h.id) && !(new Set([...want.keys()])).has(h.id)).map(h => h.id) };
  if (stmts.length) await env.WEBSITE_DB.batch(stmts);
  return { ok: true, added, changed, removed };
}

/** Every price change / cancellation made in the books, onto the website invoices (skips ones the counter changed later). */
export async function mirrorPrices(env, dry) {
  if (!env.WEBSITE_DB) return { ok: false };
  const adj = (await env.DB.prepare("SELECT job_key, action, kept, note, created_at FROM job_adjustments WHERE action IN ('price','cancel') AND kept IS NOT NULL").all()).results || [];
  const inv = await orderInvoices(env);
  const out = [];
  for (const a of adj) {
    const i = inv.get(String(a.job_key).toUpperCase());
    if (!i || i.total == null || Math.abs(+i.total - +a.kept) < 0.005 || counterLater(i, a)) continue;
    if (dry) { out.push({ key: a.job_key, seq: i.seq, from: i.total, to: a.kept }); continue; }
    out.push(await pushPrice(env, a.job_key, a.kept, (a.action === 'cancel' ? 'cancelled, kept ' + money(a.kept) : '') + (a.note ? (a.action === 'cancel' ? ': ' : '') + a.note : ''), inv));
  }
  return { ok: true, pushed: out.length, list: out };
}

function counterLater(i, adj) {
  const segs = String(i.note || '').split(' | ');
  const lastBooks = segs.map(x => /^\[books\]/.test(x)).lastIndexOf(true);
  const lastCounter = segs.map(x => /^Changed at the counter/.test(x)).lastIndexOf(true);
  if (lastCounter < 0 || lastCounter < lastBooks) return false;
  if (lastBooks >= 0) return true;
  const d = (/^Changed at the counter (\d{4}-\d{2}-\d{2})/.exec(segs[lastCounter]) || [])[1] || '';
  return !!d && d >= String(adj.created_at || '').slice(0, 10);
}

/**
 * A price changed in the books on a website order → the website invoice's amounts.
 * Tax keeps the invoice's own rate (5% status-card sales stay 5%). Nothing happens when the total already agrees.
 */
export async function pushPrice(env, key, kept, why, invMap) {
  if (!env.WEBSITE_DB || !(+kept >= 0)) return { ok: false };
  const inv = invMap || await orderInvoices(env);
  const i = inv.get(String(key || '').toUpperCase());
  if (!i) return { ok: false, why: 'not a website order' };
  const total = r2(+kept);
  if (i.total != null && Math.abs(+i.total - total) < 0.005) return { ok: true, same: true };
  const rate = i.total > 0 && i.tax > 0 ? +i.tax / (+i.total - +i.tax) : 0.13;
  const tax = r2(total * rate / (1 + rate)), pre = r2(total - tax);
  const note = `[books] Changed in AI Bookkeeper ${today()}: total ${money(i.total || 0)} → ${money(total)}${why ? ' — ' + String(why).slice(0, 120) : ''}`;
  await env.WEBSITE_DB.prepare("UPDATE invoices SET pre_tax = ?2, tax = ?3, total = ?4, note = CASE WHEN note IS NULL OR note = '' THEN ?5 ELSE note || ' | ' || ?5 END WHERE seq = ?1")
    .bind(i.seq, pre, tax, total, note).run();
  return { ok: true, seq: i.seq, from: i.total, to: total };
}

/** Both, for one sale or all of them; never throws (the books' own save already happened). */
export async function syncToSite(env, key) {
  const out = {};
  try { const on = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'site_sync'").first(); if (!on || on.value !== 'on') return { off: true }; } catch (e) { return { off: true }; }
  try { out.payments = await mirrorPayments(env); } catch (e) { out.payments = { ok: false, error: e.message }; }
  if (key) {
    try {
      const a = await env.DB.prepare("SELECT action, kept, note FROM job_adjustments WHERE job_key = ?1").bind(key).first();
      if (a && (a.action === 'price' || (a.action === 'cancel' && a.kept != null))) out.price = await pushPrice(env, key, a.kept, (a.action === 'cancel' ? 'cancelled, kept ' + money(a.kept) + (a.note ? ': ' : '') : '') + (a.note || ''));
    } catch (e) { out.price = { ok: false, error: e.message }; }
  }
  return out;
}
