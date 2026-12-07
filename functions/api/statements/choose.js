// POST /api/statements/choose
// Body: { lineId, category, hstMode: 'auto'|'none'|'<amount>', name?, note?, vendorKey?, remember?: boolean, clear?: boolean }
// Saves Andrea's pick for one line, and (remember) for every line from the same vendor.
import { authenticateRequest, json, options } from '../../_shared.js';
import { CATS } from '../../_bank.js';
import { rebuildTabs } from '../../_statements.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (!b.lineId || typeof b.lineId !== 'string') return json({ error: 'lineId is needed' }, 400);
  if (b.clear) {
    await env.DB.prepare('DELETE FROM line_choices WHERE line_id = ?1').bind(b.lineId).run();
    rebuildTabs({ waitUntil });
    return json({ ok: true, cleared: true });
  }
  if (!CATS[b.category]) return json({ error: 'Unknown category' }, 400);
  const mode = b.hstMode === 'none' || b.hstMode === 'auto' ? b.hstMode : (isFinite(+b.hstMode) ? String(+b.hstMode) : 'auto');
  const up = (id, name) => env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note) VALUES (?1,?2,?3,?4,?5)
    ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, hst_mode = excluded.hst_mode, name = excluded.name, note = excluded.note, chosen_at = datetime('now')`)
    .bind(id, b.category, mode, name || null, b.note ? String(b.note).slice(0, 300) : null);
  const ops = [up(b.lineId, b.name ? String(b.name).slice(0, 120) : null)];
  // A vendor-wide pick never carries a fixed HST amount (that belongs to one receipt)
  if (b.remember && b.vendorKey) ops.push(env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note) VALUES (?1,?2,?3,?4,NULL)
    ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, hst_mode = excluded.hst_mode, name = excluded.name, chosen_at = datetime('now')`)
    .bind('vendor:' + String(b.vendorKey).slice(0, 60), b.category, mode === 'none' ? 'none' : 'auto', b.name ? String(b.name).slice(0, 120) : null));
  await env.DB.batch(ops);
  rebuildTabs({ waitUntil });
  return json({ ok: true });
}
