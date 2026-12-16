// ════════════════════════════════════════════════════════════════════
// One invoice number series for everything (Caleb, 2026-12-10)
//
// The website (pctires.ca) owns the running number: table `invoices` in the
// pctires-invoices D1 (bound here as WEBSITE_DB), 5000 and up, issued with
//   INSERT … VALUES ((SELECT COALESCE(MAX(seq), 4999) + 1 FROM invoices), …)
// (functions/invoice-core.js in the pctires repo). An invoice made in the app
// takes its number from the SAME table with the same statement, so a
// consulting invoice and the next tire order can never share or skip a number.
//   ref  'books:<id>'   kind 'consulting' | 'books'
// The website only ever looks its own rows up by ref, so these rows are
// invisible to it. A number is issued when the invoice is SAVED, never when
// the form is opened, so there are no gaps.
// ════════════════════════════════════════════════════════════════════

const num = v => (v === null || v === undefined || v === '' || !isFinite(Number(v))) ? null : Math.round(Number(v) * 100) / 100;
const txt = (v, max) => (v === null || v === undefined || v === '') ? null : String(v).slice(0, max || 300);

export const isBooksRef = ref => /^books:/.test(String(ref || ''));
export const booksKind = category => /consult/i.test(String(category || '')) ? 'consulting' : 'books';

/** The number the next saved invoice will get (a preview: a tire order can take it first). */
export async function nextInvoiceNumber(env) {
  if (!env || !env.WEBSITE_DB) return null;
  try {
    const r = await env.WEBSITE_DB.prepare('SELECT COALESCE(MAX(seq), 4999) + 1 AS n FROM invoices').first();
    return r && r.n ? String(r.n) : null;
  } catch (e) { return null; }
}

export async function websiteInvoice(env, seq) {
  const n = parseInt(String(seq == null ? '' : seq).replace(/^#/, ''), 10);
  if (!env || !env.WEBSITE_DB || !n || String(n) !== String(seq).replace(/^#/, '').trim()) return null;
  try { return await env.WEBSITE_DB.prepare('SELECT * FROM invoices WHERE seq = ?1').bind(n).first(); } catch (e) { return null; }
}

/** The website invoice numbers of website orders: { 'PCT-…': seq }. Void invoices left out. */
export async function websiteNumbersForOrders(env, orderNos) {
  const list = [...new Set((orderNos || []).filter(o => /^PCT-[A-Z0-9]{4,}$/i.test(String(o || ''))).map(o => String(o).toUpperCase()))];
  const out = {};
  if (!env || !env.WEBSITE_DB || !list.length) return out;
  try {
    for (let i = 0; i < list.length; i += 50) {
      const part = list.slice(i, i + 50);
      const r = await env.WEBSITE_DB.prepare(`SELECT seq, order_number FROM invoices WHERE kind = 'order' AND COALESCE(status,'') <> 'void' AND UPPER(order_number) IN (${part.map((_, k) => '?' + (k + 1)).join(',')})`).bind(...part).all();
      for (const x of r.results || []) out[String(x.order_number).toUpperCase()] = x.seq;
    }
  } catch (e) { /* website DB not reachable: numbers stay as they are */ }
  return out;
}

/** created_at for an invoice dated `date` (yyyy-mm-dd): noon Toronto-ish, so the journal shows that day. */
const stamp = date => /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? date + 'T17:00:00.000Z' : new Date().toISOString();

/** Take the next number for an invoice made in the app. Returns the number as a string, or null. */
export async function issueBooksInvoice(env, f) {
  if (!env || !env.WEBSITE_DB) return null;
  const ref = 'books:' + (f.id || crypto.randomUUID());
  try {
    const db = env.WEBSITE_DB;
    await db.prepare(
      `INSERT OR IGNORE INTO invoices (seq, ref, kind, created_at, order_number, customer, email, description, pre_tax, tax, total, note)
       VALUES ((SELECT COALESCE(MAX(seq), 4999) + 1 FROM invoices), ?1, ?2, ?3, NULL, ?4, ?5, ?6, ?7, ?8, ?9, ?10)`
    ).bind(ref, String(f.kind || 'books'), stamp(f.date), txt(f.customer, 120), txt(f.email, 200), txt(f.description, 500),
      num(f.preTax), num(f.tax), num(f.total), txt(f.note, 300)).run();
    const row = await db.prepare('SELECT seq FROM invoices WHERE ref = ?1').bind(ref).first();
    return row ? String(row.seq) : null;
  } catch (e) { console.error('issueBooksInvoice failed', e); return null; }
}

/** Keep an app-made invoice's record current after an edit. Never touches the website's own sales. */
export async function updateBooksInvoice(env, seq, f) {
  if (!env || !env.WEBSITE_DB) return false;
  try {
    await env.WEBSITE_DB.prepare(
      `UPDATE invoices SET kind = ?2, created_at = ?3, customer = ?4, email = COALESCE(?5, email), description = ?6, pre_tax = ?7, tax = ?8, total = ?9, note = ?10
       WHERE seq = ?1 AND ref LIKE 'books:%'`
    ).bind(parseInt(seq, 10), String(f.kind || 'books'), stamp(f.date), txt(f.customer, 120), txt(f.email, 200), txt(f.description, 500),
      num(f.preTax), num(f.tax), num(f.total), txt(f.note, 300)).run();
    return true;
  } catch (e) { console.error('updateBooksInvoice failed', e); return false; }
}
