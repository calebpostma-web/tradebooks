// POST /api/household/choose
// Body: { lineId, category, person?, note?, vendorKey?, remember?: boolean, clear?: boolean }
// One household line's category (and whose tax return it goes on), or "always for this vendor".
import { authenticateRequest, json, options } from '../../_shared.js';
import { HH_CATS } from '../../_household.js';
import { refreshHousehold } from '../../_household_sheet.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (!b.lineId || typeof b.lineId !== 'string') return json({ error: 'lineId is needed' }, 400);
  if (b.clear) {
    await env.DB.prepare('DELETE FROM hh_choices WHERE line_id = ?1').bind(b.lineId).run();
    refreshHousehold(env, { waitUntil });
    return json({ ok: true, cleared: true });
  }
  if (!HH_CATS[b.category]) return json({ error: 'Unknown category' }, 400);
  const person = b.person ? String(b.person).slice(0, 40) : null;
  const up = (id, p, note) => env.DB.prepare(`INSERT INTO hh_choices (line_id, category, person, note) VALUES (?1,?2,?3,?4)
    ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, person = excluded.person, note = excluded.note, chosen_at = datetime('now')`)
    .bind(id, b.category, p, note);
  const ops = [up(b.lineId, person, b.note ? String(b.note).slice(0, 300) : null)];
  if (b.remember && b.vendorKey) ops.push(up('vendor:' + String(b.vendorKey).slice(0, 60), null, null));
  await env.DB.batch(ops);
  refreshHousehold(env, { waitUntil });
  return json({ ok: true });
}
