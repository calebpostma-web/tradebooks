// POST /api/statements/problem  { page, file, size, type, message, head }
// The Statements and Household pages call this whenever an upload ends in a red message, so the reason is on
// record (table upload_problems) and can be fixed without Andrea having to describe what she saw.
import { authenticateRequest, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const t = (v, n) => (v == null ? null : String(v).slice(0, n));
  try {
    await env.DB.prepare(`INSERT INTO upload_problems (user_id, page, file, size, type, message, head, agent) VALUES (?1,?2,?3,?4,?5,?6,?7,?8)`)
      .bind(auth.userId ?? auth.user_id ?? auth.id ?? null, t(b.page, 40), t(b.file, 200), Number.isFinite(+b.size) ? Math.round(+b.size) : null, t(b.type, 80),
        t(b.message, 700), t(b.head, 500), t(request.headers.get('user-agent'), 300)).run();
  } catch (e) { return json({ ok: false }, 200); }
  return json({ ok: true });
}
