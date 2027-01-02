// POST /api/statements/file  { id: 'AMEX|2026-12-28', pdf: { base64 } }
// Keeps the statement PDF itself (Andrea, Jan 1 2027: "how do i look at the amex statements you have saved";
// until then the app kept only the lines it read out of each PDF, so her own copy was the only copy).
// Filed in the books' own Google Drive at  AI Bookkeeper Year-End / FY2027 / Statements / AMEX_2026-12.pdf
// (the same place and name the Year-End page uses, so its checklist sees the month as uploaded).
// NOT link-shared: a bank statement is opened signed in to the books' Google account, by nobody else.
// The Statements page calls this after a PDF is saved; a failure here never undoes or blocks the save.
import { getGoogleAccessToken } from '../../_google.js';
import { authenticateRequest, json, options, fiscalYearOf } from '../../_shared.js';
import { findOrCreateFolder, uploadFile, listFolderFiles } from '../../_drive.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const id = String(b.id || '');
  const st = await env.DB.prepare('SELECT id, account, period_end, filename, drive_url FROM statements WHERE id = ?1').bind(id).first();
  if (!st) return json({ error: 'That statement is not in the books' }, 404);
  if (/^provisional:/.test(st.filename || '')) return json({ error: 'A bank download is not a statement: nothing to file' }, 400);
  if (st.drive_url) return json({ ok: true, url: st.drive_url, already: true });
  const raw = b.pdf && b.pdf.base64 ? String(b.pdf.base64) : '';
  if (!raw) return json({ error: 'No PDF sent' }, 400);
  let binary;
  try { binary = Uint8Array.from(atob(raw.includes(',') ? raw.split(',').pop() : raw), c => c.charCodeAt(0)); } catch { return json({ error: 'The PDF could not be read' }, 400); }
  if (binary.length < 5 || String.fromCharCode(...binary.slice(0, 5)) !== '%PDF-') return json({ error: 'That file is not a PDF' }, 400);
  if (binary.length > 12 * 1024 * 1024) return json({ error: 'That PDF is too big to file' }, 400);

  const tok = await getGoogleAccessToken(env, auth.userId);
  if (!tok.ok) return json({ error: tok.error || 'Google Drive is not connected' }, 502);
  try {
    const month = String(st.period_end).slice(0, 7);
    const [y, m] = month.split('-').map(Number);
    const fy = fiscalYearOf('March 31', new Date(Date.UTC(y, m, 0)));
    const root = await findOrCreateFolder(tok.accessToken, 'AI Bookkeeper Year-End', null);
    const fyId = root && await findOrCreateFolder(tok.accessToken, fy.fyLabel, root);
    const folder = fyId && await findOrCreateFolder(tok.accessToken, 'Statements', fyId);
    if (!folder) throw new Error('could not open the Statements folder');
    const name = `${st.account}_${month}.pdf`;
    // The same statement dropped in twice is filed once
    const there = (await listFolderFiles(tok.accessToken, folder, { query: `name='${name}'`, pageSize: 5 }))[0];
    const url = there ? `https://drive.google.com/file/d/${there.id}/view` : (await uploadFile(tok.accessToken, folder, name, 'application/pdf', binary)).viewUrl;
    await env.DB.prepare('UPDATE statements SET drive_url = ?2 WHERE id = ?1').bind(id, url).run();
    return json({ ok: true, url, name, folder: `AI Bookkeeper Year-End / ${fy.fyLabel} / Statements` });
  } catch (e) {
    return json({ error: 'Drive: ' + (e.message || e) }, 502);
  }
}
