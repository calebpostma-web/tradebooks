// ════════════════════════════════════════════════════════════════════
// /api/hours/review — the parents' side of the kids' hours page (signed in).
//
// GET  → { link, pending:[…], kids:[{id,name,rate}], counts }
// POST { approve:[ids], rates?:{employeeId:rate} }  → copies them into the 📝 Work Log tab
// POST { refuse:[ids], reason? }                     → kept, marked refused, the child sees why
// POST { newLink:true }                              → a new private link; the old one stops working
//
// An OK writes one Work Log row per entry: Date, Employee, PCTires, what
// they did, hours, rate, a note, and an audit string carrying BOTH times
// (when the child entered it, when a parent OK'd it).
// ════════════════════════════════════════════════════════════════════

import { appendRows } from '../../_sheets.js';
import { authenticateRequest, json, options } from '../../_shared.js';
import { WORK_LOG_TAB, safeText } from '../../_payroll_sheet.js';
import { hoursToken, rosterFor, kidsOf, firstName } from '../../_hours.js';

export const onRequestOptions = () => options();

const iso = t => (t ? String(t).replace(' ', 'T') + (/[zZ]$/.test(t) ? '' : 'Z') : '');

async function view(env, userId, origin) {
  const roster = await rosterFor(env, userId);
  const kids = kidsOf(roster);
  const rs = await env.DB.prepare(
    "SELECT id, employee_id, employee_name, work_date, hours, tasks, entered_at FROM kid_hours WHERE user_id = ?1 AND status = 'pending' ORDER BY employee_name, work_date, id"
  ).bind(userId).all();
  const done = await env.DB.prepare(
    "SELECT COUNT(*) AS n, COALESCE(SUM(hours), 0) AS h FROM kid_hours WHERE user_id = ?1 AND status = 'approved'"
  ).bind(userId).first();
  const pending = (rs.results || []).map(r => ({
    id: r.id, who: r.employee_id, name: r.employee_name, date: r.work_date, hours: r.hours, tasks: r.tasks, enteredAt: iso(r.entered_at),
  }));
  return {
    ok: true,
    link: origin + '/hours?k=' + (await hoursToken(env, userId)),
    pending,
    kids: kids.map(k => ({ id: k.id, name: k.name, first: firstName(k.name), rate: Number(k.defaultRate) || 0 })),
    counts: { pending: pending.length, pendingHours: Math.round(pending.reduce((s, p) => s + p.hours, 0) * 100) / 100, approved: done ? done.n : 0, approvedHours: done ? done.h : 0 },
  };
}

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  return json(await view(env, auth.userId, new URL(request.url).origin));
}

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Unauthorized' }, 401);
  const userId = auth.userId;
  const origin = new URL(request.url).origin;
  let body;
  try { body = await request.json(); } catch (e) { return json({ ok: false, error: 'Invalid JSON' }, 400); }

  if (body.newLink) {
    await hoursToken(env, userId, true);
    return json(await view(env, userId, origin));
  }

  const ids = list => [...new Set((Array.isArray(list) ? list : []).map(x => parseInt(x, 10)).filter(Number.isFinite))].slice(0, 200);

  if (body.refuse) {
    const want = ids(body.refuse);
    const reason = String(body.reason || '').replace(/\s+/g, ' ').trim().slice(0, 160);
    for (const id of want) {
      await env.DB.prepare(
        "UPDATE kid_hours SET status = 'refused', decided_at = datetime('now'), decided_by = ?1, reason = ?2 WHERE id = ?3 AND user_id = ?4 AND status = 'pending'"
      ).bind(userId, reason, id, userId).run();
    }
    return json(await view(env, userId, origin));
  }

  const want = ids(body.approve);
  if (!want.length) return json({ ok: false, error: 'Nothing was picked.' }, 400);

  const roster = await rosterFor(env, userId);
  const rs = await env.DB.prepare(
    `SELECT id, employee_id, employee_name, work_date, hours, tasks, entered_at FROM kid_hours
     WHERE user_id = ?1 AND status = 'pending' AND id IN (${want.map(() => '?').join(',')}) ORDER BY work_date, id`
  ).bind(userId, ...want).all();
  const rows = rs.results || [];
  if (!rows.length) return json({ ok: false, error: 'Those hours were already checked.' }, 409);

  // Rate per child: what was typed on the screen, else the rate on their employee record.
  const typed = body.rates && typeof body.rates === 'object' ? body.rates : {};
  const rateOf = {};
  for (const r of rows) {
    if (rateOf[r.employee_id] != null) continue;
    const emp = roster.find(e => e.id === r.employee_id);
    const rate = Math.round((parseFloat(typed[r.employee_id]) || Number(emp && emp.defaultRate) || 0) * 100) / 100;
    if (!(rate > 0) || rate > 200) {
      return json({ ok: false, needRate: r.employee_id, error: `Type the hourly rate for ${firstName(r.employee_name)} first.` }, 400);
    }
    rateOf[r.employee_id] = rate;
  }

  const now = new Date().toISOString();
  const sheetRows = rows.map(r => [
    r.work_date,
    r.employee_name,
    'PCTires',
    safeText(r.tasks),
    r.hours,
    rateOf[r.employee_id],
    safeText(`Entered by ${firstName(r.employee_name)} on the hours page`),
    `entered:${iso(r.entered_at)}|by:hours-page|approved:${now}|by:${userId}`,
  ]);
  const res = await appendRows(env, userId, `'${WORK_LOG_TAB}'!B12:I`, sheetRows);
  if (!res.ok) return json({ ok: false, error: 'Could not write to the Work Log: ' + res.error + ' Nothing was changed; try again.' }, 502);

  for (const r of rows) {
    await env.DB.prepare(
      "UPDATE kid_hours SET status = 'approved', decided_at = datetime('now'), decided_by = ?1, rate = ?2 WHERE id = ?3 AND user_id = ?4 AND status = 'pending'"
    ).bind(userId, rateOf[r.employee_id], r.id, userId).run();
  }

  // A rate typed here becomes that child's rate from now on, so nobody types it twice.
  let changed = false;
  for (const e of roster) {
    if (rateOf[e.id] != null && Math.abs((Number(e.defaultRate) || 0) - rateOf[e.id]) > 0.001) { e.defaultRate = rateOf[e.id]; changed = true; }
  }
  if (changed) {
    try { await env.DB.prepare("UPDATE profiles SET employees = ?1, updated_at = datetime('now') WHERE user_id = ?2").bind(JSON.stringify(roster), userId).run(); } catch (e) { /* the hours are saved either way */ }
  }

  const out = await view(env, userId, origin);
  out.approved = rows.length;
  out.approvedHours = Math.round(rows.reduce((s, r) => s + r.hours, 0) * 100) / 100;
  out.approvedPay = Math.round(rows.reduce((s, r) => s + r.hours * rateOf[r.employee_id], 0) * 100) / 100;
  return json(out);
}
