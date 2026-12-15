// POST /api/jobs/note  { key: '#5070' | 'PCT-…', note }   add a note to a sale
//                      { id, remove: true }               take one off
// Notes show in the sales journal (app, 🧾 Sales tab, CSV) and the Ask box reads them.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBuilt, checkNote, noteStmt, saleKeyLight } from '../../_sale_changes.js';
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
    const note = String(b.note == null ? '' : b.note).replace(/\s+/g, ' ').trim().slice(0, 500);
    if (note.length < 2) return json({ error: 'What should the note say?' }, 400);
    // The light check first; only an unusual number (an old one used twice, a card charge with no invoice) builds the books
    let key = await saleKeyLight(env, b.key);
    if (!key) {
      const { built } = await loadBuilt(env);
      const c = checkNote(built.jobs, { sale: b.key, note });
      if (c.error) return json({ error: c.error }, 400);
      key = c.ok.key;
    }
    const r = await noteStmt(env, { key, note }, b.from === 'phone' ? 'phone' : 'app').run();
    rebuildTabs({ waitUntil });
    return json({ ok: true, id: r.meta && r.meta.last_row_id, key, note, date: new Date().toISOString().slice(0, 10) });
  }
  rebuildTabs({ waitUntil });
  return json({ ok: true });
}
