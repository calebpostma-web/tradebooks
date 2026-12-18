// ════════════════════════════════════════════════════════════════════
// TDG INVOICE / CREDIT MEMO PDF → PO and tires (Dec 18 2026)
//
// TDG's email gives the number, the sales order and the amount. What the
// tires were, and the PO Caleb placed the order under (the website's PCT
// number, or a name he typed: "louis", "All Postma"), are only in the PDF.
// Until now a person read those PDFs so each sale could carry its tire
// cost. `pdfTextLines` (the same reader as the TDG statement) gives the
// PDF as lines; this turns them into { po, items }.
//
// Nothing is saved unless the PDF's own number and total match the email
// it came with. `tdg_docs.pdf_read` (migration 0031) records each try, so
// a PDF is read once: 'ok', or 'no: <why>'.
// ════════════════════════════════════════════════════════════════════

import { pdfTextLines } from './_tdg_statement.js';
import { getGoogleAccessToken } from './_google.js';

const MONEY = /^-?\$\s?-?[\d,]+\.\d{2}$/;
const DATE = /^\d{1,2}\/\d{1,2}\/\d{4}$/;
const INT = /^-?\d{1,4}$/;
const money = s => Math.round(parseFloat(String(s).replace(/[$,\s]/g, '')) * 100) / 100;

/**
 * lines: pdfTextLines() output for one TDG invoice or credit memo.
 * → { ok, number, date, so, rma, po, rep, units, items: [{ qty, code, desc, net, ext }], itemsText, subtotal, hst, total }
 */
export function parseTdgPdfLines(lines) {
  const L = (lines || []).map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim()).filter(Boolean);
  const out = { ok: false, number: '', date: '', so: '', rma: '', po: '', rep: '', units: null, items: [], itemsText: '', subtotal: null, hst: null, total: null };
  const all = L.join('\n');
  out.number = (all.match(/\b(INV\d{5,}|CM\d{6,})\b/) || [])[1] || '';
  const dm = all.match(/\bDate:\s*(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (dm) out.date = `${dm[3]}-${dm[1].padStart(2, '0')}-${dm[2].padStart(2, '0')}`;
  out.so = (all.match(/Sales Order #\s*(SO\d+)/) || [])[1] || '';
  out.rma = (all.match(/Return Authorization #\s*(RMA\d+)/) || [])[1] || '';

  // Header: "PO #", "Due Date", "Sales Rep", "Total Units", then their values up to the "QTY" column heading.
  // Values present: [PO] [due date] rep units. A blank PO is simply missing, so take the others off the end.
  const iUnits = L.indexOf('Total Units'), iQty = L.indexOf('QTY');
  if (iUnits < 0 || iQty < 0 || iQty <= iUnits) return { ...out, error: 'This does not look like a TDG invoice (no PO / QTY headings).' };
  let vals = L.slice(iUnits + 1, iQty);
  if (vals.length && INT.test(vals[vals.length - 1])) out.units = parseInt(vals.pop(), 10);
  if (vals.length) out.rep = vals.pop();
  vals = vals.filter(v => !DATE.test(v));
  out.po = vals.join(' ').slice(0, 80);

  // Items: QTY, ITEM code, DESCRIPTION (one or more lines), NET, EXT. PRICE — until "Subtotal".
  const iExt = L.indexOf('EXT. PRICE', iQty), iSub = L.indexOf('Subtotal', iQty);
  if (iExt < 0 || iSub < 0) return { ...out, error: 'No item table found.' };
  const t = L.slice(iExt + 1, iSub);
  for (let i = 0; i < t.length;) {
    if (!INT.test(t[i])) { i++; continue; }
    const qty = parseInt(t[i], 10), code = t[i + 1] || '';
    let k = i + 2; const desc = [];
    while (k < t.length && !MONEY.test(t[k])) desc.push(t[k++]);
    if (k + 1 >= t.length || !MONEY.test(t[k + 1])) break;   // not a whole row
    out.items.push({ qty, code, desc: desc.join(' ').trim(), net: money(t[k]), ext: money(t[k + 1]) });
    i = k + 2;
  }
  const after = L.slice(iSub);
  const next = label => { const i = after.findIndex(x => x.replace(/:$/, '') === label); return i >= 0 && MONEY.test(after[i + 1] || '') ? money(after[i + 1]) : null; };
  out.subtotal = next('Subtotal'); out.hst = next('GST/HST'); out.total = next('Total');

  // What a person wants to read: the goods, not the tire-recycling fee lines
  const goods = out.items.filter(x => x.code !== 'SOTS1' && !/environmental|disposal fee|tire stewardship/i.test(x.desc));
  out.itemsText = goods.map(x => `${Math.abs(x.qty)} ${x.desc.replace(/\s*This item is (?:fi|\uFB01)nal sale and cannot be returned\.?/i, ' (final sale)')}`).join(' + ').slice(0, 300);
  out.ok = !!out.number && out.total != null && out.items.length > 0;
  if (!out.ok) out.error = 'The PDF was read but the number, total or items are missing.';
  return out;
}

/** Same document as the email says? (number, and the total within a cent) */
export function tdgPdfMatches(parsed, doc) {
  return !!(parsed && parsed.ok && doc && parsed.number === doc.number && Math.abs(Math.abs(parsed.total) - Math.abs(Number(doc.amount))) < 0.011);
}

/** Save PO + items read from the PDF. Never overwrites what is already there (a person may have typed it). */
export async function saveTdgPdfFields(env, number, parsed) {
  if (!parsed || !parsed.ok) return false;
  try {
    await env.DB.prepare(`UPDATE tdg_docs SET po = COALESCE(NULLIF(po, ''), NULLIF(?2, '')), items = COALESCE(NULLIF(items, ''), NULLIF(?3, '')) WHERE number = ?1`)
      .bind(number, parsed.po || '', parsed.itemsText || '').run();
    return true;
  } catch (e) { console.warn('saveTdgPdfFields failed', number, e.message); return false; }
}

/** Read one TDG PDF (bytes) for a saved doc { number, amount } and record the result. → 'ok' | 'no: …' */
export async function readTdgPdf(env, doc, bytes) {
  let mark;
  try {
    const parsed = parseTdgPdfLines(await pdfTextLines(bytes, { maxStreams: 3 }));
    if (!parsed.ok) mark = 'no: ' + (parsed.error || 'not read');
    else if (!tdgPdfMatches(parsed, doc)) mark = `no: the PDF says ${parsed.number} $${parsed.total}, the email says ${doc.number} $${doc.amount}`;
    else mark = (await saveTdgPdfFields(env, doc.number, parsed)) ? 'ok' : 'no: could not save';
  } catch (e) { mark = 'no: ' + String(e && e.message || e).slice(0, 120); }
  await env.DB.prepare('UPDATE tdg_docs SET pdf_read = ?2 WHERE number = ?1').bind(doc.number, mark.slice(0, 200)).run().catch(() => null);
  return mark;
}

/**
 * Catch-up: TDG PDFs already filed in Drive that were never read (filed before Dec 18, or a read that did not
 * run). A few per call, so a scheduled run stays inside the Workers Free limits. → { tried, ok, left }
 */
export async function fillTdgPdfFields(env, userId, limit = 2) {
  let rows;
  try {
    rows = (await env.DB.prepare(`SELECT number, amount, drive_url FROM tdg_docs WHERE drive_url IS NOT NULL AND drive_url != '' AND pdf_read IS NULL ORDER BY doc_date DESC LIMIT ?1`).bind(limit).all()).results || [];
  } catch (e) { return { tried: 0, ok: 0, left: 0, error: 'pdf_read column missing (migration 0031)' }; }
  if (!rows.length) return { tried: 0, ok: 0, left: 0 };
  const tok = await getGoogleAccessToken(env, userId);
  if (!tok.ok) return { tried: 0, ok: 0, left: rows.length, error: tok.error || 'No Google access' };
  let ok = 0;
  for (const d of rows) {
    const id = (String(d.drive_url).match(/\/d\/([A-Za-z0-9_-]{10,})/) || [])[1];
    if (!id) { await env.DB.prepare(`UPDATE tdg_docs SET pdf_read = 'no: not a Drive file link' WHERE number = ?1`).bind(d.number).run().catch(() => null); continue; }
    try {
      const r = await fetch(`https://www.googleapis.com/drive/v3/files/${id}?alt=media`, { headers: { Authorization: 'Bearer ' + tok.accessToken } });
      if (!r.ok) { await env.DB.prepare('UPDATE tdg_docs SET pdf_read = ?2 WHERE number = ?1').bind(d.number, 'no: Drive answered ' + r.status).run().catch(() => null); continue; }
      if ((await readTdgPdf(env, d, new Uint8Array(await r.arrayBuffer()))) === 'ok') ok++;
    } catch (e) { /* network trouble: leave it unread, the next run tries again */ }
  }
  const left = await env.DB.prepare(`SELECT COUNT(*) n FROM tdg_docs WHERE drive_url IS NOT NULL AND drive_url != '' AND pdf_read IS NULL`).first().catch(() => ({ n: 0 }));
  return { tried: rows.length, ok, left: (left && left.n) || 0 };
}
