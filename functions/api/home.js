// /api/home — home office bills (Andrea's Home Office sheet).
// GET ?from&to → { rate, bills, summary }
// POST { action: 'add', date, kind, total, hst, note } | { action: 'delete', id } | { action: 'rate', rate }
//      | { action: 'copy', from, to, days } → copies the bills in [from, to] forward by `days` (next quarter's drafts)
import { authenticateRequest, json, options } from '../_shared.js';
import { HOME_KINDS, homeSummary } from '../_home.js';

const YMD = /^\d{4}-\d{2}-\d{2}$/;
export const onRequestOptions = () => options();

async function rateOf(env) {
  const r = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'home_office_rate'").first().catch(() => null);
  return r ? +r.value : 0.2;
}
function rebuild(waitUntil) {
  const p = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
  if (waitUntil) waitUntil(p);
}

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const u = new URL(request.url);
  const from = YMD.test(u.searchParams.get('from') || '') ? u.searchParams.get('from') : '2000-01-01';
  const to = YMD.test(u.searchParams.get('to') || '') ? u.searchParams.get('to') : '2999-12-31';
  const rate = await rateOf(env);
  const bills = (await env.DB.prepare('SELECT * FROM home_bills WHERE bill_date BETWEEN ?1 AND ?2 ORDER BY bill_date').bind(from, to).all()).results || [];
  return json({ rate, kinds: HOME_KINDS, bills, summary: homeSummary(bills, rate, from, to) });
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const money = x => Math.round((+String(x ?? '').replace(/[$,\s]/g, '') || 0) * 100) / 100;
  if (b.action === 'add') {
    if (!YMD.test(b.date || '') || !HOME_KINDS.includes(b.kind) || !(money(b.total) > 0)) return json({ error: 'Give a date, the bill and the total' }, 400);
    if (money(b.hst) >= money(b.total)) return json({ error: 'HST must be less than the total' }, 400);
    await env.DB.prepare('INSERT INTO home_bills (bill_date, kind, total, hst, note) VALUES (?1,?2,?3,?4,?5)').bind(b.date, b.kind, money(b.total), money(b.hst), b.note ? String(b.note).slice(0, 200) : null).run();
  } else if (b.action === 'delete') {
    await env.DB.prepare('DELETE FROM home_bills WHERE id = ?1').bind(+b.id).run();
  } else if (b.action === 'rate') {
    const r = +b.rate > 1 ? +b.rate / 100 : +b.rate;
    if (!(r > 0 && r <= 1)) return json({ error: 'Rate between 1% and 100%' }, 400);
    await env.DB.prepare("INSERT INTO app_settings (key, value) VALUES ('home_office_rate', ?1) ON CONFLICT(key) DO UPDATE SET value = excluded.value").bind(String(r)).run();
  } else if (b.action === 'copy') {
    if (!YMD.test(b.from || '') || !YMD.test(b.to || '')) return json({ error: 'Which quarter to copy?' }, 400);
    const months = +b.months || 3;
    const src = (await env.DB.prepare('SELECT * FROM home_bills WHERE bill_date BETWEEN ?1 AND ?2').bind(b.from, b.to).all()).results || [];
    const shift = d => { const [y, m, day] = d.split('-').map(Number); const t = new Date(Date.UTC(y, m - 1 + months, 1)); const last = new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 0)).getUTCDate(); return `${t.getUTCFullYear()}-${String(t.getUTCMonth() + 1).padStart(2, '0')}-${String(Math.min(day, last)).padStart(2, '0')}`; };
    const ops = src.map(x => env.DB.prepare('INSERT INTO home_bills (bill_date, kind, total, hst, note) VALUES (?1,?2,?3,?4,?5)').bind(shift(x.bill_date), x.kind, x.total, x.hst, 'copied from ' + x.bill_date + ': check the amount'));
    if (ops.length) await env.DB.batch(ops);
    rebuild(waitUntil);
    return json({ ok: true, copied: ops.length });
  } else return json({ error: 'Unknown action' }, 400);
  rebuild(waitUntil);
  return json({ ok: true });
}
