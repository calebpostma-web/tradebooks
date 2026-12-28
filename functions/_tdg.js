// ════════════════════════════════════════════════════════════════════
// TDG DOCUMENTS (Phase 3)
//
// TDG emails every invoice and credit memo from no_reply@tirediscountergroup.ca:
//   Subject: Tire Discounter Group Inc.: Invoice #INV730684 | Sales Order #SO739578
//   Body:    Please find attached document INV730684 from SO739578, for the amount of $653.00.
//   Subject: Tire Discounter Group Inc.: Credit Memo #CM5156446409 | Return Authorization #RMA947109
// The subject and body carry everything the books need; the PDF is kept in
// the inbox. HST is 13/113 of the total, the same rule Andrea uses.
// ════════════════════════════════════════════════════════════════════

export const TDG_SENDER = /tirediscountergroup\.ca/i;

// The books match TDG documents to orders and card charges from this date (the first website order emails).
// Older invoices loaded later (Dec 11 PDF backfill) are source 'archive': kept for the PDF link on the Amex
// line, left out of order matching and the payables journal so finished quarters do not move.
export const TDG_BOOKS_FROM = '2026-09-23';
export const tdgLive = d => d && d.source !== 'archive';

export function isTdgDocEmail(subject, from) {
  return /Tire Discounter Group Inc\.?:\s*(Invoice|Credit Memo)\s*#/i.test(subject || '') ||
    (TDG_SENDER.test(from || '') && /(Invoice|Credit Memo)\s*#/i.test(subject || ''));
}

/** { ok, number, kind, so, rma, amount } from the subject and body text. */
export function parseTdgEmail({ subject = '', text = '' }) {
  const s = String(subject).replace(/\s+/g, ' ');
  const t = String(text).replace(/\s+/g, ' ');
  const inv = /Invoice\s*#\s*(INV\d+)/i.exec(s) || /document\s+(INV\d+)/i.exec(t);
  const cm = /Credit Memo\s*#\s*(CM\d+)/i.exec(s) || /document\s+(CM\d+)/i.exec(t);
  const number = (inv || cm || [])[1];
  if (!number) return { ok: false, error: 'No TDG invoice or credit memo number' };
  const so = (/Sales Order\s*#\s*(SO\d+)/i.exec(s) || /from\s+(SO\d+)/i.exec(t) || [])[1] || null;
  const rma = (/Return Authorization\s*#\s*(RMA\d+)/i.exec(s + ' ' + t) || [])[1] || null;
  const amt = /amount of\s*\$?\s*([\d,]+\.\d{2})/i.exec(t);
  if (!amt) return { ok: false, error: 'No amount in the email' };
  return { ok: true, number: number.toUpperCase(), kind: cm && !inv ? 'credit' : 'invoice', so, rma, amount: parseFloat(amt[1].replace(/,/g, '')) };
}

export async function saveTdgDoc(env, doc, date, source = 'email') {
  try {
    await env.DB.prepare(
      `INSERT INTO tdg_docs (number, kind, doc_date, so, rma, amount, source) VALUES (?,?,?,?,?,?,?)
       ON CONFLICT(number) DO UPDATE SET so = COALESCE(excluded.so, tdg_docs.so), rma = COALESCE(excluded.rma, tdg_docs.rma)`
    ).bind(doc.number, doc.kind, date, doc.so, doc.rma, doc.amount, source).run();
    return true;
  } catch (e) { console.warn('saveTdgDoc failed', doc.number, e.message); return false; }
}

const cents = n => Math.round(Number(n || 0) * 100);
const daysBetween = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);

/**
 * Match TDG documents to job records. Mutates jobs (j.tdgDocs, j.tdgActual,
 * j.tdgOpen) and returns { docs, purchases, credits } for the TDG tab.
 *  1. Invoice → order by sales order number.
 *  2. Invoice → order by exact amount, invoice 0–14 days after the order.
 *  3. Two invoices → one order when they add up to the order's TDG cost
 *     (TDG splits a shipment), within a cent.
 *  4. Credit memo → the invoice with the same amount (a return).
 *  5. An order with a TDG cost but no invoice 7+ days later: probably
 *     cancelled. TDG charged the card at order time, so a refund is owed.
 */
export function matchTdg(jobs, docs, today, links, findJob) {
  const bySo = new Map();
  const open = jobs.filter(j => j.order && j.order.tdg_total > 0);
  for (const j of open) { j.tdgDocs = []; if (j.order.tdg_so) bySo.set(j.order.tdg_so, j); }
  const invoices = docs.filter(d => d.kind === 'invoice').sort((a, b) => a.doc_date.localeCompare(b.doc_date));
  const credits = docs.filter(d => d.kind === 'credit');
  const docJob = new Map();
  const attach = (d, j) => { j.tdgDocs.push(d); docJob.set(d.number, j); };

  // 0. Links made by hand (tires swapped, order changed, or a sale with no website order: an invoice made in the
  //    app, a card sale whose order email was never loaded): they win. The key is a PCT number or any sale key
  //    (#5073, #342282 (2026-11-23)). `parts` = one TDG invoice whose tires went to several sales (amounts incl. HST).
  if (links && links.length) {
    const byPct = new Map(jobs.filter(j => j.order).map(j => [String(j.order.order_no).toUpperCase(), j]));
    const find = k => byPct.get(String(k || '').toUpperCase()) || (findJob ? findJob(k) : null);
    const tie = (d, j) => { if (!j.tdgDocs) j.tdgDocs = []; if (!open.includes(j)) open.push(j); attach(d, j); };
    for (const l of links) {
      const d = docs.find(x => x.number === l.doc_number);
      if (!d) continue;
      let parts = null;
      try { parts = l.parts ? JSON.parse(l.parts) : null; } catch (e) { parts = null; }
      if (Array.isArray(parts) && parts.length) {
        const tied = [];
        for (const p of parts) { const j = find(p.key); if (j && p.amount > 0) { tie({ ...d, amount: p.amount, partOf: d.number }, j); tied.push(j); } }
        if (tied.length) { d.linked = true; d.jobs = tied; }
      } else { const j = find(l.job_key); if (j) { d.linked = true; tie(d, j); } }
    }
  }

  for (const d of invoices) { if (docJob.has(d.number)) continue; const j = d.so && bySo.get(d.so); if (j && !j.tdgDocs.length) attach(d, j); }
  for (const d of invoices) {
    if (docJob.has(d.number)) continue;
    const cands = open.filter(j => !j.tdgDocs.length && cents(j.order.tdg_total) === cents(d.amount)
      && daysBetween(j.order.order_date, d.doc_date) >= -1 && daysBetween(j.order.order_date, d.doc_date) <= 14);
    cands.sort((a, b) => Math.abs(daysBetween(a.order.order_date, d.doc_date)) - Math.abs(daysBetween(b.order.order_date, d.doc_date)));
    if (cands[0]) attach(d, cands[0]);
  }
  const loose = invoices.filter(d => !docJob.has(d.number));
  for (const j of open.filter(j => !j.tdgDocs.length)) {
    const near = loose.filter(d => !docJob.has(d.number) && daysBetween(j.order.order_date, d.doc_date) >= -1 && daysBetween(j.order.order_date, d.doc_date) <= 14);
    outer: for (let a = 0; a < near.length; a++) for (let b = a + 1; b < near.length; b++) {
      if (Math.abs(cents(near[a].amount) + cents(near[b].amount) - cents(j.order.tdg_total)) <= 1) { attach(near[a], j); attach(near[b], j); break outer; }
    }
  }
  // The PO printed on the invoice is the website order it was placed under (read from the PDF, _tdg_pdf.js). Only
  // for invoices nothing above claimed: tires changed at TDG, or a second invoice for the same order (a nut kit,
  // an extra tire). It adds to that sale's cost; it never takes an invoice away from the match above.
  const byPo = new Map(jobs.filter(j => j.order).map(j => [String(j.order.order_no).toUpperCase(), j]));
  for (const d of invoices) {
    if (docJob.has(d.number) || !d.po) continue;
    const m = String(d.po).toUpperCase().match(/\bPCT-[A-Z0-9]{6}\b/);
    const j = m && byPo.get(m[0]);
    if (!j) continue;
    if (!j.tdgDocs) j.tdgDocs = [];
    if (!open.includes(j)) open.push(j);
    attach(d, j); d.byPo = true;
  }
  // Credit memos: a return against an earlier invoice of the same amount
  const creditOf = new Map();
  for (const c of credits) {
    const inv = invoices.find(d => cents(d.amount) === cents(c.amount) && d.doc_date <= c.doc_date && !creditOf.has(d.number));
    if (inv) { creditOf.set(inv.number, c); c.against = inv.number; const j = docJob.get(inv.number); if (j) { j.tdgDocs.push(c); docJob.set(c.number, j); } }
  }
  for (const j of open) {
    j.tdgActual = j.tdgDocs.length ? j.tdgDocs.reduce((s, d) => s + (d.kind === 'credit' ? -cents(d.amount) : cents(d.amount)), 0) : null;
    j.tdgInvoiceNos = j.tdgDocs.filter(d => d.kind === 'invoice').map(d => d.number).join(', ');
    if (!j.tdgDocs.length && daysBetween(j.order.order_date, today) >= 7) j.tdgOpen = true;
  }
  for (const d of docs) d.job = docJob.get(d.number) || null;
  return { docs, purchases: invoices.filter(d => !docJob.has(d.number)), credits };
}

/** Tires in one TDG document's item text ("4 225/65R17 … + 4 17x7.5 … MF5"): wheels, nut kits and rings left out. */
export function tireCount(items) {
  return String(items || '').replace(/^\s*\d+ tires:\s*/i, '').split(' + ').reduce((n, p) => {
    const m = p.match(/^\s*(\d+)\s+(.*)/);
    return m && !/wheel|nut kit|lug|hub|ring|sensor|\bMF\d|\bJA\d|conical|cone seat|\(flat\)/i.test(m[2]) ? n + Number(m[1]) : n;
  }, 0);
}

/** Tires bought from TDG per month (returns taken off), for the Ask box: { months: [[ym, bought, returned]], bought, returned }. */
export function tiresByMonth(rows) {
  const by = new Map(); let bought = 0, returned = 0;
  for (const d of rows || []) {
    const n = tireCount(d.items); if (!n) continue;
    const k = String(d.doc_date).slice(0, 7), m = by.get(k) || [0, 0];
    if (d.kind === 'credit') { m[1] += n; returned += n; } else { m[0] += n; bought += n; }
    by.set(k, m);
  }
  return { months: [...by].sort().map(([k, m]) => [k, m[0], m[1]]), bought, returned };
}
