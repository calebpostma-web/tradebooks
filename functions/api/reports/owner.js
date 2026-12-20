// GET  /api/reports/owner → what the company owes Andrea and Caleb (due to shareholder) this fiscal year: the home
//      office share, money they put in or paid for the company, less what the company paid them or paid for them
//      (functions/_owner.js). One build of the year's Bank / Amex rows, like /api/reports/t2.
// POST /api/reports/owner { opening, note? } → the balance on the first day of the fiscal year, from last year's
//      financial statements ("Due to shareholder"; type a minus if they owed the company). { opening: null } clears it.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate } from '../../_stripe.js';
import { buildStatementTabs } from '../../_statements.js';
import { ownerAccount, ownerYearStart, loadOwnerInputs, OWNER_KINDS } from '../../_owner.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  const from = ownerYearStart(today);
  try {
    const [data, inp] = await Promise.all([loadBooksData(env, from, today), loadOwnerInputs(env, from)]);
    data.today = today;
    const t = buildStatementTabs(data);
    const o = ownerAccount({ bank: t.bank, amex: t.amex, homeBills: inp.homeBills, rate: inp.rate, from, to: today, opening: inp.opening });
    const months = (data.statements || []).reduce((a, s) => { if (!a[s.account] || s.period_end > a[s.account]) a[s.account] = s.period_end; return a; }, {});
    return json({ ...o, openingNote: inp.openingNote, kinds: OWNER_KINDS, lastStatement: { BMO: months.BMO || null, AMEX: months.AMEX || null } });
  } catch (e) { return json({ error: 'Could not work out what the company owes you: ' + e.message }, 500); }
}

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const from = ownerYearStart(localDate(new Date().toISOString()));
  const kO = 'owner_opening:' + from, kN = 'owner_opening_note:' + from;
  if (b.opening === null || b.opening === '') {
    await env.DB.batch([env.DB.prepare('DELETE FROM app_settings WHERE key = ?1').bind(kO), env.DB.prepare('DELETE FROM app_settings WHERE key = ?1').bind(kN)]);
    return json({ ok: true, opening: null });
  }
  const raw = String(b.opening).replace(/[$,\s]/g, '').replace(/^\((.*)\)$/, '-$1');
  const v = Math.round(+raw * 100) / 100;
  if (raw === '' || !isFinite(v) || Math.abs(v) > 5e6) return json({ error: 'Type the amount from last year\'s statements, e.g. 14250.00 (with a minus if you owed the company).' }, 400);
  const up = 'INSERT INTO app_settings (key, value) VALUES (?1, ?2) ON CONFLICT(key) DO UPDATE SET value = excluded.value';
  await env.DB.batch([env.DB.prepare(up).bind(kO, String(v)), env.DB.prepare(up).bind(kN, String(b.note || '').slice(0, 200))]);
  return json({ ok: true, opening: v, from });
}
