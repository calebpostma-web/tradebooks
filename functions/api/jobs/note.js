// POST /api/jobs/note  { key: '#5070' | 'PCT-…', note }   add a note to a sale
//                      { id, remove: true }               take one off
// Notes show in the sales journal (app, 🧾 Sales tab, CSV) and the Ask box reads them.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBuilt, checkNote, noteStmt } from '../../_sale_changes.js';
import { rebuildTabs } from '../../_statements.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (b.remove) {
    if (!(+b.id > 0)) return json({ error: 'Which note?' }, 400);
    await env.DB.prepare('DELETE FROM job_notes WHERE id = ?1').bind(+b.id).run();
  } else {
    const { built } = await loadBuilt(env);
    const c = checkNote(built.jobs, { sale: b.key, note: b.note });
    if (c.error) return json({ error: c.error }, 400);
    await noteStmt(env, c.ok, b.from === 'phone' ? 'phone' : 'app').run();
  }
  rebuildTabs({ waitUntil });
  return json({ ok: true });
}
