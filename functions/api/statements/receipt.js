// POST /api/statements/receipt  { lineId | lineIds: [...], have: true|false, mark?: 'paper'|'pdf'|'on file' }
// "I have the receipt for this line." Andrea keeps her own receipts (paper and PDFs); this records that she
// has it, so the line stops showing as missing. Unticking removes the mark. Receipts filed in Drive by the
// scanner or by email link themselves (receipts table) and need no mark.
import { authenticateRequest, json, options } from '../../_shared.js';
import { rebuildTabs } from '../../_statements.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const ids = (Array.isArray(b.lineIds) ? b.lineIds : [b.lineId]).filter(x => typeof x === 'string' && /^(BMO|AMEX)\|/.test(x)).slice(0, 400);
  if (!ids.length) return json({ error: 'Which line?' }, 400);
  const mark = ['paper', 'pdf', 'on file'].includes(b.mark) ? b.mark : 'on file';
  const ops = ids.map(id => b.have === false
    ? env.DB.prepare('DELETE FROM line_receipts WHERE line_id = ?1').bind(id)
    : env.DB.prepare(`INSERT INTO line_receipts (line_id, mark) VALUES (?1, ?2) ON CONFLICT(line_id) DO UPDATE SET mark = excluded.mark, noted_at = datetime('now')`).bind(id, mark));
  for (let i = 0; i < ops.length; i += 50) await env.DB.batch(ops.slice(i, i + 50));
  rebuildTabs({ waitUntil });
  return json({ ok: true, lines: ids.length, have: b.have !== false });
}
