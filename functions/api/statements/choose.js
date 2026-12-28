// POST /api/statements/choose
// Body: { lineId, category, hstMode: 'auto'|'none'|'<amount>', name?, note?, vendorKey?, remember?: boolean, clear?: boolean,
//         parts?: [{category, amount}] (one purchase split across columns; amounts before HST) }
// Saves Andrea's pick for one line, and (remember) for every line from the same vendor.
import { authenticateRequest, json, options } from '../../_shared.js';
import { CATS, checkParts } from '../../_bank.js';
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
  let mode = b.hstMode === 'none' || b.hstMode === 'auto' ? b.hstMode : (isFinite(+b.hstMode) ? String(+b.hstMode) : 'auto');
  let parts = null;
  if (Array.isArray(b.parts) && b.parts.length) {
    let line = await env.DB.prepare('SELECT id, account, amount FROM statement_lines WHERE id = ?1').bind(b.lineId).first();
    // A scanned receipt that is a line of its own until the statement comes can be split too
    const rm = /^PENDING\|RCPT\|(\d+)$/.exec(b.lineId);
    if (!line && rm) {
      const x = await env.DB.prepare('SELECT id, total, account FROM receipts WHERE id = ?1').bind(+rm[1]).first();
      if (x && x.total > 0) { const amex = /amex|american express/i.test(x.account || ''); line = { id: b.lineId, account: amex ? 'AMEX' : 'BMO', amount: amex ? x.total : -x.total }; }
    }
    if (!line) return json({ error: 'Only a line from an uploaded statement, or a scanned receipt, can be split.' }, 400);
    const c = checkParts(line, b.parts, mode);
    if (!c.ok) return json({ error: c.error }, 400);
    parts = c.parts; b.category = parts[0].category; mode = String(c.hst); b.remember = false;
  }
  if (!CATS[b.category]) return json({ error: 'Unknown category' }, 400);
  const up = (id, name) => env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note, parts) VALUES (?1,?2,?3,?4,?5,?6)
    ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, hst_mode = excluded.hst_mode, name = excluded.name, note = excluded.note, parts = excluded.parts, chosen_at = datetime('now')`)
    .bind(id, b.category, mode, name || null, b.note ? String(b.note).slice(0, 300) : null, parts ? JSON.stringify(parts) : null);
  const ops = [up(b.lineId, b.name ? String(b.name).slice(0, 120) : null)];
  // A vendor-wide pick never carries a fixed HST amount (that belongs to one receipt)
  if (b.remember && b.vendorKey) ops.push(env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note) VALUES (?1,?2,?3,?4,NULL)
    ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, hst_mode = excluded.hst_mode, name = excluded.name, chosen_at = datetime('now')`)
    .bind('vendor:' + String(b.vendorKey).slice(0, 60), b.category, mode === 'none' ? 'none' : 'auto', b.name ? String(b.name).slice(0, 120) : null));
  await env.DB.batch(ops);
  rebuildTabs({ waitUntil });
  return json({ ok: true });
}
