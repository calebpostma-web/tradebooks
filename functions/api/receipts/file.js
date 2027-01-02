// Receipt files Andrea already has (a folder of PDFs and photos on a jump drive), kept in the books' Google Drive
// and tied to their purchases. Caleb, Jan 1 2027: "She is worried about getting an audit and needing to find them
// for the CRA." Until now those purchases only had her "I have the receipt" tick.
//
//   GET  /api/receipts/file                      → { files: [...], ties: [...] }
//   POST /api/receipts/file   (the file itself as the body; header X-Receipt = URI-encoded JSON
//                              { name, folder, hash, lineId?, old?, read: { vendor, date, total, hst, by } })
//                                                → files it in Drive, remembers it, ties it to lineId when given
//   POST /api/receipts/file   JSON { id, lineId }          tie a kept file to a purchase by hand (a file can cover several)
//                             JSON { id, untie: lineId }    "not right": take the file off that purchase
//                             JSON { id, skip: true|false } not a business receipt: stop asking about it
//                             JSON { id, remove: true }     dropped by mistake: out of the list, into Drive's trash
//                             JSON { skipAll: true }        set every file still waiting for a purchase aside
//                             JSON { done: true }           a batch is finished: rebuild the sheet's tabs once
//
// A tie changes NO amounts. It puts the file's link on the purchase (line_receipts.drive_url), which every place
// that shows a receipt already reads: the Bank / Amex tabs, the Receipts tab, Statements, Expenses.
// The page does the reading and the matching (app/js/receipt-match.js); this route only checks and saves, so it
// stays light (no books build per file).
// Files are NOT link-shared: she may drop anything, so they open signed in to the books' Google account only.
import { getGoogleAccessToken } from '../../_google.js';
import { authenticateRequest, json, options } from '../../_shared.js';
import { findOrCreateFolder, uploadFile } from '../../_drive.js';
import { rebuildTabs } from '../../_statements.js';

export const onRequestOptions = () => options();
const MAX = 12 * 1024 * 1024;
const FOLDER = 'From your files';
const LINE = /^(BMO|AMEX)\|\d{4}-\d{2}-\d{2}\|/;

/** What kind of file is it really? (by its first bytes, not its name) */
export function sniff(b) {
  const s = (i, n) => String.fromCharCode(...b.slice(i, i + n));
  if (s(0, 5) === '%PDF-') return { mime: 'application/pdf', ext: 'pdf' };
  if (b[0] === 0xff && b[1] === 0xd8) return { mime: 'image/jpeg', ext: 'jpg' };
  if (b[0] === 0x89 && s(1, 3) === 'PNG') return { mime: 'image/png', ext: 'png' };
  if (s(0, 4) === 'RIFF' && s(8, 4) === 'WEBP') return { mime: 'image/webp', ext: 'webp' };
  if (s(0, 4) === 'GIF8') return { mime: 'image/gif', ext: 'gif' };
  if (s(4, 4) === 'ftyp') return { mime: 'image/heic', ext: 'heic' };
  if (s(0, 4) === 'II*\0' || s(0, 4) === 'MM\0*') return { mime: 'image/tiff', ext: 'tif' };
  if (s(0, 2) === 'BM') return { mime: 'image/bmp', ext: 'bmp' };
  return null;
}
const safe = s => String(s || '').replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim();
const money = x => (x != null && x !== '' && isFinite(+x) && Math.abs(+x) < 1e7 ? Math.round(Math.abs(+x) * 100) / 100 : null);
const day = x => (/^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : null);

async function lineOf(env, lineId) {
  if (!LINE.test(lineId || '')) return null;
  return env.DB.prepare('SELECT id, account, line_date, description, amount FROM statement_lines WHERE id = ?1').bind(lineId).first();
}
/** Put a kept file on a purchase. Returns null, or why not. */
async function tie(env, file, lineId, how) {
  const l = await lineOf(env, lineId);
  if (!l) return 'That purchase is not in the books';
  const has = await env.DB.prepare('SELECT file_id FROM receipt_ties WHERE line_id = ?1').bind(lineId).first();
  if (has && has.file_id !== file.id) return 'That purchase already has a receipt file';
  if (has) return null;
  const tick = await env.DB.prepare('SELECT mark, drive_url FROM line_receipts WHERE line_id = ?1').bind(lineId).first();
  if (tick && tick.drive_url && tick.drive_url !== file.drive_url) return 'That purchase already has a receipt file';
  await env.DB.batch([
    env.DB.prepare('INSERT INTO receipt_ties (line_id, file_id, how, had_tick) VALUES (?1, ?2, ?3, ?4)').bind(lineId, file.id, how === 'hand' ? 'hand' : 'auto', tick ? 1 : 0),
    env.DB.prepare(`INSERT INTO line_receipts (line_id, mark, drive_url) VALUES (?1, 'pdf', ?2)
        ON CONFLICT(line_id) DO UPDATE SET drive_url = excluded.drive_url, noted_at = datetime('now')`).bind(lineId, file.drive_url),
    env.DB.prepare(`UPDATE receipt_files SET status = 'tied' WHERE id = ?1`).bind(file.id),
  ]);
  return null;
}
async function untie(env, file, lineId) {
  const t = await env.DB.prepare('SELECT had_tick FROM receipt_ties WHERE line_id = ?1 AND file_id = ?2').bind(lineId, file.id).first();
  if (!t) return;
  const left = await env.DB.prepare('SELECT COUNT(*) AS n FROM receipt_ties WHERE file_id = ?1 AND line_id <> ?2').bind(file.id, lineId).first();
  await env.DB.batch([
    env.DB.prepare('DELETE FROM receipt_ties WHERE line_id = ?1 AND file_id = ?2').bind(lineId, file.id),
    // her own tick from before stays a tick; a tick that only existed because of this file goes with it
    t.had_tick ? env.DB.prepare('UPDATE line_receipts SET drive_url = NULL WHERE line_id = ?1 AND drive_url = ?2').bind(lineId, file.drive_url)
               : env.DB.prepare('DELETE FROM line_receipts WHERE line_id = ?1 AND drive_url = ?2').bind(lineId, file.drive_url),
    ...(left && left.n ? [] : [env.DB.prepare(`UPDATE receipt_files SET status = 'open' WHERE id = ?1 AND status = 'tied'`).bind(file.id)]),
  ]);
}

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  try {
    const files = (await env.DB.prepare(`SELECT id, hash, name, folder, size, mime, drive_url, vendor, doc_date, total, hst, read_by, status, created_at
        FROM receipt_files WHERE status <> 'removed' ORDER BY id DESC LIMIT 5000`).all()).results || [];
    const ties = (await env.DB.prepare(`SELECT t.line_id, t.file_id, t.how, l.account, l.line_date, l.description, l.amount
        FROM receipt_ties t LEFT JOIN statement_lines l ON l.id = t.line_id`).all()).results || [];
    return json({ files, ties });
  } catch (e) { return json({ error: 'Could not load the receipt files: ' + e.message }, 500); }
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const head = request.headers.get('X-Receipt');
  if (!head) return actions(request, env, waitUntil, auth);

  let m;
  try { m = JSON.parse(decodeURIComponent(head)); } catch { return json({ error: 'The file details could not be read' }, 400); }
  const hash = String(m.hash || '').toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(hash)) return json({ error: 'The file details are incomplete' }, 400);
  const name = String(m.name || '').split(/[\\/]/).pop().slice(0, 180) || 'receipt';
  const read = m.read || {};

  const known = await env.DB.prepare('SELECT * FROM receipt_files WHERE hash = ?1').bind(hash).first();
  if (known && known.status !== 'removed') {
    // The same file again (the folder dropped twice, or a copy in another folder). If the page now knows its
    // purchase and it had none, tie it; nothing is uploaded a second time.
    let tied = null;
    if (m.lineId && ['open', 'old', 'have'].includes(known.status)) { const why = await tie(env, known, m.lineId, 'auto'); if (!why) tied = m.lineId; }
    return json({ ok: true, already: true, id: known.id, url: known.drive_url, status: tied ? 'tied' : known.status, tied });
  }

  const len = +request.headers.get('Content-Length') || 0;
  if (len > MAX) return json({ error: 'That file is too big to keep (over 12 MB)' }, 413);
  const bytes = new Uint8Array(await request.arrayBuffer());
  if (bytes.length < 100) return json({ error: 'That file is empty' }, 400);
  if (bytes.length > MAX) return json({ error: 'That file is too big to keep (over 12 MB)' }, 413);
  const kind = sniff(bytes);
  if (!kind) return json({ error: 'Not a PDF or a photo' }, 415);

  const line = m.lineId ? await lineOf(env, m.lineId) : null;
  const total = money(read.total), hst = money(read.hst), docDate = day(read.date);
  const fileDay = (line && line.line_date) || docDate;
  const year = (fileDay || new Date().toISOString()).slice(0, 4);
  const base = safe(name.replace(/\.[A-Za-z0-9]{2,5}$/, '')).slice(0, 70) || 'receipt';
  const amt = line ? Math.abs(line.amount) : total;
  const driveName = [fileDay, amt != null ? amt.toFixed(2) : '', base].filter(Boolean).join(' ') + '.' + kind.ext;

  const tok = await getGoogleAccessToken(env, auth.userId);
  if (!tok.ok) return json({ error: tok.error || 'Google Drive is not connected' }, 502);
  let up;
  try {
    // One folder lookup per year, then remembered: a few hundred files should not mean a few hundred lookups
    const key = `receipt_folder:${auth.userId}:${year}`;
    let folder = ((await env.DB.prepare('SELECT value FROM app_settings WHERE key = ?1').bind(key).first()) || {}).value;
    const open = async () => {
      const root = await findOrCreateFolder(tok.accessToken, 'AI Bookkeeper Receipts', null);
      const y = root && await findOrCreateFolder(tok.accessToken, year, root);
      const f = y && await findOrCreateFolder(tok.accessToken, FOLDER, y);
      if (!f) throw new Error('could not open the receipts folder');
      await env.DB.prepare('INSERT OR REPLACE INTO app_settings (key, value) VALUES (?1, ?2)').bind(key, f).run();
      return f;
    };
    if (!folder) folder = await open();
    try { up = await uploadFile(tok.accessToken, folder, driveName, kind.mime, bytes); }
    catch (e) { folder = await open(); up = await uploadFile(tok.accessToken, folder, driveName, kind.mime, bytes); }   // the remembered folder was moved or binned
  } catch (e) { return json({ error: 'Drive: ' + (e.message || e) }, 502); }

  const s = (x, n) => (x ? String(x).slice(0, n) : null);
  const vals = [auth.userId, hash, name, s(m.folder, 300), bytes.length, kind.mime, up.id, up.viewUrl, driveName, s(read.vendor, 120), docDate, total, hst,
    ['text', 'ai', 'name'].includes(read.by) ? read.by : null, m.old ? 'old' : m.have ? 'have' : 'open'];
  let id;
  if (known) {   // taken out before, dropped again: it comes back
    await env.DB.prepare(`UPDATE receipt_files SET user_id=?1, name=?3, folder=?4, size=?5, mime=?6, drive_id=?7, drive_url=?8, drive_name=?9, vendor=?10, doc_date=?11,
        total=?12, hst=?13, read_by=?14, status=?15, created_at=datetime('now') WHERE hash=?2`).bind(...vals).run();
    id = known.id;
  } else {
    const r = await env.DB.prepare(`INSERT INTO receipt_files (user_id, hash, name, folder, size, mime, drive_id, drive_url, drive_name, vendor, doc_date, total, hst, read_by, status)
        VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11,?12,?13,?14,?15)`).bind(...vals).run();
    id = r.meta && r.meta.last_row_id;
    if (!id) id = ((await env.DB.prepare('SELECT id FROM receipt_files WHERE hash = ?1').bind(hash).first()) || {}).id;
  }
  let tied = null, taken = null;
  if (m.lineId) { const why = await tie(env, { id, drive_url: up.viewUrl }, m.lineId, 'auto'); if (why) taken = why; else tied = m.lineId; }
  return json({ ok: true, id, url: up.viewUrl, name: driveName, status: tied ? 'tied' : (m.old ? 'old' : m.have ? 'have' : 'open'), tied, taken });
}

async function actions(request, env, waitUntil, auth) {
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (b.done) { rebuildTabs({ waitUntil }); return json({ ok: true }); }
  if (b.skipAll === true) {
    const r = await env.DB.prepare(`UPDATE receipt_files SET status = 'skip' WHERE status = 'open'`).run();
    return json({ ok: true, set: (r.meta && r.meta.changes) || 0 });
  }
  const file = await env.DB.prepare(`SELECT * FROM receipt_files WHERE id = ?1 AND status <> 'removed'`).bind(+b.id || 0).first();
  if (!file) return json({ error: 'That file is not in the list' }, 404);
  if (b.lineId) {
    const why = await tie(env, file, String(b.lineId), 'hand');
    if (why) return json({ error: why }, 409);
    rebuildTabs({ waitUntil });
    return json({ ok: true, status: 'tied', tied: b.lineId });
  }
  if (b.untie) {
    await untie(env, file, String(b.untie));
    rebuildTabs({ waitUntil });
    return json({ ok: true, status: ((await env.DB.prepare('SELECT status FROM receipt_files WHERE id = ?1').bind(file.id).first()) || {}).status });
  }
  if (typeof b.skip === 'boolean') {
    if (file.status === 'tied') return json({ error: 'It is tied to a purchase: take it off that purchase first' }, 409);
    await env.DB.prepare('UPDATE receipt_files SET status = ?2 WHERE id = ?1').bind(file.id, b.skip ? 'skip' : 'open').run();
    return json({ ok: true, status: b.skip ? 'skip' : 'open' });
  }
  if (b.remove === true) {
    const ties = (await env.DB.prepare('SELECT line_id FROM receipt_ties WHERE file_id = ?1').bind(file.id).all()).results || [];
    for (const t of ties) await untie(env, file, t.line_id);
    // Into Drive's trash (30 days to change her mind), never deleted outright
    let binned = false;
    if (file.drive_id) {
      const tok = await getGoogleAccessToken(env, auth.userId);
      if (tok.ok) {
        const r = await fetch(`https://www.googleapis.com/drive/v3/files/${file.drive_id}`, { method: 'PATCH',
          headers: { Authorization: 'Bearer ' + tok.accessToken, 'Content-Type': 'application/json' }, body: JSON.stringify({ trashed: true }) }).catch(() => null);
        binned = !!(r && r.ok);
      }
    }
    await env.DB.prepare(`UPDATE receipt_files SET status = 'removed' WHERE id = ?1`).bind(file.id).run();
    if (ties.length) rebuildTabs({ waitUntil });
    return json({ ok: true, status: 'removed', binned });
  }
  return json({ error: 'Nothing to do' }, 400);
}
