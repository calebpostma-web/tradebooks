// ════════════════════════════════════════════════════════════════════
// /api/hours — the kids' hours page. No sign-in: `k` (the private link's
// key) says whose books. It can only list the children's first names, show
// one child their own recent entries, add an entry that WAITS for a parent's
// OK, and take back an entry that is still waiting. See functions/_hours.js.
//
// GET  /api/hours?k=…[&who=<employeeId>]
// POST /api/hours { k, who, date, minutes, tasks:[key…], other? }
// POST /api/hours { k, who, remove: <id> }
// ════════════════════════════════════════════════════════════════════

import { json, options } from '../../_shared.js';
import {
  HOUR_TASKS, HOURS_BACK_DAYS, HOURS_MAX_DAY, torontoToday, addDays,
  userForHoursToken, rosterFor, kidsOf, firstName, checkHoursEntry,
} from '../../_hours.js';

export const onRequestOptions = () => options();

const BAD_LINK = { ok: false, badLink: true, error: 'This link does not work any more. Ask Dad or Mom for the new one.' };

async function mine(env, userId, who, today) {
  const rs = await env.DB.prepare(
    `SELECT id, work_date, hours, tasks, status, reason FROM kid_hours
     WHERE user_id = ?1 AND employee_id = ?2 AND work_date >= ?3 AND status != 'removed'
     ORDER BY work_date DESC, id DESC LIMIT 60`
  ).bind(userId, who, addDays(today, -35)).all();
  return (rs.results || []).map(r => ({ id: r.id, date: r.work_date, hours: r.hours, tasks: r.tasks, status: r.status, reason: r.reason || '' }));
}

export async function onRequestGet({ request, env }) {
  const url = new URL(request.url);
  const userId = await userForHoursToken(env, url.searchParams.get('k'));
  if (!userId) return json(BAD_LINK, 404);
  const kids = kidsOf(await rosterFor(env, userId));
  const today = torontoToday();
  const who = url.searchParams.get('who') || '';
  const out = {
    ok: true, today, backDays: HOURS_BACK_DAYS,
    kids: kids.map(k => ({ id: k.id, name: firstName(k.name) })),
    tasks: HOUR_TASKS.map(([key, label]) => ({ key, label })),
  };
  if (who && kids.some(k => k.id === who)) out.mine = await mine(env, userId, who, today);
  return json(out);
}

export async function onRequestPost({ request, env }) {
  let body;
  try { body = await request.json(); } catch (e) { return json({ ok: false, error: 'That did not send. Try again.' }, 400); }
  const userId = await userForHoursToken(env, body.k);
  if (!userId) return json(BAD_LINK, 404);
  const kid = kidsOf(await rosterFor(env, userId)).find(k => k.id === body.who);
  if (!kid) return json({ ok: false, error: 'Tap your name first.' }, 400);
  const today = torontoToday();

  if (body.remove != null) {
    const id = parseInt(body.remove, 10);
    const r = await env.DB.prepare(
      "UPDATE kid_hours SET status = 'removed', decided_at = datetime('now'), reason = 'Taken back on the hours page' WHERE id = ?1 AND user_id = ?2 AND employee_id = ?3 AND status = 'pending'"
    ).bind(id, userId, kid.id).run();
    if (!r.meta || !r.meta.changes) return json({ ok: false, error: 'That one has already been checked, so it stays. Ask Dad or Mom if it is wrong.' }, 409);
    return json({ ok: true, mine: await mine(env, userId, kid.id, today) });
  }

  const e = checkHoursEntry(body, today);
  if (!e.ok) return json(e, 400);

  // What this child already has for that day, and how much they have entered today.
  const day = await env.DB.prepare(
    "SELECT hours, tasks FROM kid_hours WHERE user_id = ?1 AND employee_id = ?2 AND work_date = ?3 AND status IN ('pending','approved')"
  ).bind(userId, kid.id, e.date).all();
  const rows = day.results || [];
  if (rows.some(r => Math.abs(r.hours - e.hours) < 0.001 && r.tasks === e.tasks)) {
    return json({ ok: false, error: 'You already saved that one. It is in your list below.' }, 409);
  }
  const total = rows.reduce((s, r) => s + r.hours, 0) + e.hours;
  if (total > HOURS_MAX_DAY + 0.001) {
    return json({ ok: false, error: `That makes more than ${HOURS_MAX_DAY} hours in one day. Check the day, or ask Dad or Mom.` }, 400);
  }
  const busy = await env.DB.prepare(
    "SELECT COUNT(*) AS n FROM kid_hours WHERE user_id = ?1 AND employee_id = ?2 AND entered_at >= datetime('now', '-1 day')"
  ).bind(userId, kid.id).first();
  if (busy && busy.n >= 25) return json({ ok: false, error: 'That is a lot of entries for one day. Ask Dad or Mom to help.' }, 429);

  await env.DB.prepare(
    'INSERT INTO kid_hours (user_id, employee_id, employee_name, work_date, hours, tasks) VALUES (?1, ?2, ?3, ?4, ?5, ?6)'
  ).bind(userId, kid.id, kid.name, e.date, e.hours, e.tasks).run();
  return json({ ok: true, saved: { date: e.date, hours: e.hours, tasks: e.tasks }, mine: await mine(env, userId, kid.id, today) });
}
