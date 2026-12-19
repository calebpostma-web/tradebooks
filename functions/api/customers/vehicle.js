// POST /api/customers/vehicle { key, vin, date?, kind: 'yes' | 'no' }   → this sale was / was not this vehicle
// POST /api/customers/vehicle { key, none: [vin, …] }                    → none of the vehicles offered
// POST /api/customers/vehicle { key, vin, undo: true }                   → forget what was said
// Only what a person says is stored (vehicle_links); automatic matches are worked out each time.
import { authenticateRequest, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();
const VIN = /^[A-Z0-9-]{5,40}$/, YMD = /^\d{4}-\d{2}-\d{2}$/;

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b; try { b = await request.json(); } catch (e) { return json({ error: 'Bad request' }, 400); }
  const key = String(b.key || '').trim().slice(0, 80);
  if (!key) return json({ error: 'Which sale?' }, 400);
  const up = (vin, kind, date) => env.DB.prepare(
    `INSERT INTO vehicle_links (job_key, vin, scan_date, kind) VALUES (?1, ?2, ?3, ?4)
     ON CONFLICT(job_key, vin) DO UPDATE SET kind = excluded.kind, scan_date = excluded.scan_date, created_at = datetime('now')`).bind(key, vin, date, kind);
  try {
    if (Array.isArray(b.none)) {
      const vins = b.none.map(v => String(v || '').toUpperCase()).filter(v => VIN.test(v)).slice(0, 12);
      if (!vins.length) return json({ error: 'No vehicles given' }, 400);
      await env.DB.batch(vins.map(v => up(v, 'no', null)));
      return json({ ok: true, saved: vins.length });
    }
    const vin = String(b.vin || '').toUpperCase().trim();
    if (!VIN.test(vin)) return json({ error: 'That is not a VIN' }, 400);
    if (b.undo) { await env.DB.prepare('DELETE FROM vehicle_links WHERE job_key = ?1 AND vin = ?2').bind(key, vin).run(); return json({ ok: true, undone: true }); }
    const kind = b.kind === 'no' ? 'no' : 'yes';
    await up(vin, kind, YMD.test(b.date || '') ? b.date : null).run();
    return json({ ok: true, kind });
  } catch (e) { return json({ error: 'Could not save that: ' + e.message }, 500); }
}
