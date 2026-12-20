// ════════════════════════════════════════════════════════════════════
// JOB RECORDS (Phase 2)
//
// One record per sale, built fresh on every run from three sources:
//   web_orders   the order as the website emailed it: customer, tires,
//                total, HST, TDG sales order and TDG cost (tradebooks DB)
//   WEBSITE_DB   the website's own invoice database (pctires-invoices):
//                invoice numbers from 5000, tax, and every payment taken at
//                the counter: cash, e-transfer, debit and card at the reader
//   stripe_lines every card payment with its exact fee and payout
//
// Nothing here is typed by hand, so nothing here is stored: the record is a
// view. Corrections are made at the source (the website or Stripe).
//
// The HST on each Stripe payment comes from its sale (13% HST, or 5% GST on a
// status-card sale). Only a payment with no sale behind it is split at 13/113,
// and it is flagged.
// ════════════════════════════════════════════════════════════════════

import { localDate, shortDate } from './_stripe.js';
import { matchTdg, tdgLive } from './_tdg.js';
import { matchEtransfers } from './_etransfer.js';
import { matchDeposits, withTypedDeposits, depositPartsByLine } from './_bank.js';

const c = n => Math.round(Number(n || 0) * 100);           // dollars → cents
const d = n => Math.round(n) / 100;                          // cents → dollars
const PCT_RE = /PCT-[A-Z0-9]{5,}/;

/** Load everything a set of quarters needs. `from`/`to` are YYYY-MM-DD. */
export async function loadBooksData(env, from, to) {
  // Look back far enough to catch deposits taken before the window
  const back = new Date(Date.parse(from + 'T12:00:00Z') - 120 * 864e5).toISOString().slice(0, 10);
  const [ps, ls, wo, td] = await env.DB.batch([
    env.DB.prepare("SELECT id, arrival_date, amount, status, lines_synced FROM stripe_payouts WHERE arrival_date BETWEEN ?1 AND ?2 AND status NOT IN ('failed','canceled') ORDER BY arrival_date, id").bind(back, addDays(to, 30)),
    env.DB.prepare('SELECT l.*, p.arrival_date payout_date, p.status payout_status FROM stripe_lines l JOIN stripe_payouts p ON p.id = l.payout_id WHERE p.arrival_date BETWEEN ?1 AND ?2').bind(back, addDays(to, 30)),
    env.DB.prepare('SELECT * FROM web_orders WHERE order_date >= ?1').bind(back),
    env.DB.prepare('SELECT * FROM tdg_docs WHERE doc_date >= ?1').bind(back),
  ]).catch(async () => [...await env.DB.batch([
    env.DB.prepare("SELECT id, arrival_date, amount, status, lines_synced FROM stripe_payouts WHERE arrival_date BETWEEN ?1 AND ?2 AND status NOT IN ('failed','canceled') ORDER BY arrival_date, id").bind(back, addDays(to, 30)),
    env.DB.prepare('SELECT l.*, p.arrival_date payout_date, p.status payout_status FROM stripe_lines l JOIN stripe_payouts p ON p.id = l.payout_id WHERE p.arrival_date BETWEEN ?1 AND ?2').bind(back, addDays(to, 30)),
    env.DB.prepare('SELECT * FROM web_orders WHERE order_date >= ?1').bind(back),
  ]), { results: [] }]);   // tdg_docs table not migrated yet
  let etransfers = [];
  try {
    const r = await env.DB.prepare('SELECT * FROM etransfers WHERE et_date >= ?1').bind(back).all();
    etransfers = r.results || [];
  } catch (e) { /* etransfers table not migrated yet */ }
  let statements = [], statementLines = [], lineChoices = [];
  try {
    const [st, sl, lc] = await env.DB.batch([
      env.DB.prepare('SELECT * FROM statements WHERE period_end >= ?1 ORDER BY period_end').bind(back),
      env.DB.prepare('SELECT * FROM statement_lines WHERE line_date >= ?1 ORDER BY account, line_date, seq').bind(back),
      env.DB.prepare('SELECT * FROM line_choices'),
    ]);
    statements = st.results || []; statementLines = sl.results || []; lineChoices = lc.results || [];
  } catch (e) { /* statements tables not migrated yet */ }
  let lineReceipts = [];
  try { lineReceipts = (await env.DB.prepare('SELECT * FROM line_receipts').all()).results || []; } catch (e) { /* not migrated yet */ }
  let adjustments = [];
  let receipts = [];
  try { receipts = (await env.DB.prepare('SELECT * FROM receipts WHERE rcpt_date IS NULL OR rcpt_date >= ?1').bind(back).all()).results || []; }
  catch (e) { /* receipts not migrated yet */ }
  let cardBalance = null;
  try { cardBalance = await env.DB.prepare("SELECT * FROM card_balances WHERE account = 'AMEX' ORDER BY as_of DESC LIMIT 1").first(); }
  catch (e) { /* card_balances not migrated yet */ }
  let tdgStatement = null, tdgDeposits = [];
  try {
    const all = (await env.DB.prepare('SELECT stmt_date, docs FROM tdg_statements ORDER BY stmt_date DESC LIMIT 24').all()).results || [];
    const t = all.length ? await env.DB.prepare('SELECT * FROM tdg_statements WHERE stmt_date = ?1').bind(all[0].stmt_date).first() : null;
    if (t) tdgStatement = { ...t, docs: JSON.parse(t.docs || '[]') };
    // Every "Customer Deposit" TDG has ever shown (an order it charged the card for before invoicing), for the HST rule in amexRows
    const seen = new Set();
    all.forEach((s, k) => { for (const d of JSON.parse(s.docs || '[]')) if (/deposit/i.test(d.type || '') && d.number && !seen.has(d.number)) {
      seen.add(d.number);
      const age = Math.round((Date.parse(all[0].stmt_date + 'T12:00:00Z') - Date.parse(d.date + 'T12:00:00Z')) / 864e5);
      tdgDeposits.push({ number: d.number, date: d.date, amount: Math.abs(+d.amount || 0), open: k === 0, age });
    } });
  } catch (e) { /* tdg_statements not migrated yet */ }
  let tdgLinks = [], manualPayments = [];
  try {
    const [a1, a2, a3] = await env.DB.batch([env.DB.prepare('SELECT * FROM job_adjustments'), env.DB.prepare('SELECT * FROM tdg_links'), env.DB.prepare('SELECT * FROM manual_payments')]);
    adjustments = a1.results || []; tdgLinks = a2.results || []; manualPayments = a3.results || [];
  } catch (e) { /* job_adjustments / tdg_links / manual_payments not migrated yet */ }
  let invoices = [], payments = [], websiteOk = false;
  if (env.WEBSITE_DB) {
    try {
      const [iv, pm] = await env.WEBSITE_DB.batch([
        env.WEBSITE_DB.prepare('SELECT seq, ref, kind, created_at, order_number, customer, email, description, pre_tax, tax, total, status, note FROM invoices WHERE created_at >= ?1').bind(back),
        env.WEBSITE_DB.prepare('SELECT id, invoice_seq, at, method, amount, stripe_pi, note FROM payments WHERE at >= ?1').bind(back),
      ]);
      invoices = iv.results || []; payments = pm.results || []; websiteOk = true;
    } catch (e) { console.warn('WEBSITE_DB read failed', e.message); }
  }
  // Invoices sent before the shared 5000 series (Andrea's 3422xx PDFs, never saved in the books):
  // same shape as a website invoice so they are sales like any other. A number used twice gets the date on its key.
  try {
    const old = (await env.DB.prepare('SELECT * FROM old_invoices WHERE inv_date >= ?1 ORDER BY inv_date').bind(back.slice(0, 10)).all()).results || [];
    const seen = new Map();
    for (const o of (await env.DB.prepare('SELECT number FROM old_invoices').all()).results || []) seen.set(o.number, (seen.get(o.number) || 0) + 1);
    for (const o of old) invoices.push({
      seq: seen.get(o.number) > 1 ? o.number + ' (' + o.inv_date + ')' : o.number, ref: 'old:' + o.id, kind: o.kind || 'books',
      created_at: o.inv_date + 'T17:00:00Z', order_number: null, customer: o.customer, description: o.description,
      pre_tax: o.pre_tax, tax: o.tax, total: o.total, status: 'issued', note: o.note || '', old: true,
    });
  } catch (e) { /* old_invoices not migrated yet */ }
  // Notes typed on a sale, and money tied by hand to the sale it paid (migration 0024)
  let jobNotes = [], moneyLinks = [];
  try {
    const [n1, n2] = await env.DB.batch([env.DB.prepare('SELECT * FROM job_notes ORDER BY created_at, id'), env.DB.prepare('SELECT * FROM money_links')]);
    jobNotes = n1.results || []; moneyLinks = n2.results || [];
  } catch (e) { /* job_notes / money_links not migrated yet */ }
  // E-transfers someone said are NOT for the sale the books matched them to (migration 0033, functions/_receipt_asks.js)
  let receiptNos = [];
  try { receiptNos = (await env.DB.prepare("SELECT et_id, job_key FROM receipt_asks WHERE status = 'no'").all()).results || []; } catch (e) { /* migration 0033 */ }
  let bookFacts = [];
  try { bookFacts = (await env.DB.prepare('SELECT * FROM book_facts ORDER BY created_at, id').all()).results || []; } catch (e) { /* migration 0025 */ }
  // Deposits typed from the BMO app before the statement, and deposits split across several sales (migration 0026)
  let bankDeposits = [], depositParts = [];
  try {
    const [d1, d2] = await env.DB.batch([env.DB.prepare('SELECT * FROM bank_deposits WHERE dep_date >= ?1 ORDER BY dep_date, id').bind(back.slice(0, 10)), env.DB.prepare('SELECT * FROM deposit_parts ORDER BY id')]);
    bankDeposits = d1.results || []; depositParts = d2.results || [];
  } catch (e) { /* migration 0026 */ }
  return {
    jobNotes, moneyLinks, receiptNos, bookFacts, bankDeposits, depositParts,
    payouts: ps.results || [], lines: ls.results || [], webOrders: wo.results || [],
    tdgDocs: (td && td.results) || [], etransfers, invoices, payments, websiteOk, statements, statementLines, lineChoices, adjustments, tdgLinks, manualPayments, tdgStatement, tdgDeposits, cardBalance, receipts, lineReceipts,
  };
}

function addDays(ymd, n) { return new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10); }

// ── Keys: how a sale is named in corrections, payments, notes and links ──
// PCT-XXXXXX (website order), #5070 (invoice), #342282 (2026-11-23) (an old number used twice), stripe:<pi> (card charge with no sale record)
export const normJobKey = k => {
  k = String(k || '').trim().toUpperCase();
  if (!k || /^(PCT-|STRIPE:|REPLACED:)/.test(k)) return k;
  return '#' + k.replace(/^#\s*/, '');
};
export const jobKeys = j => [j.order && j.order.order_no, j.invoice && j.invoice.order_number, j.invoice && '#' + j.invoice.seq, j.key].filter(Boolean).map(normJobKey);
export function findJobIn(jobs, key) { const k = normJobKey(key); if (!k) return null; for (const j of jobs) if (jobKeys(j).includes(k)) return j; return null; }
/** The key the app saves against a sale: its invoice number when it has one, else its order number. */
export const jobKeyOf = j => (j.invoice && j.invoice.seq != null ? '#' + j.invoice.seq : (j.order && j.order.order_no) || j.key);
/** How a sale is named to a person: "#5070 Wecker Farms". */
export const jobLabel = j => [j.invoiceNo ? '#' + j.invoiceNo : '', j.pct || '', j.name || j.label || ''].filter(Boolean).join(' ').trim();

/**
 * Build job records. Returns { jobs, hstByLine } where hstByLine maps a
 * stripe_lines id to { hst (cents), basis: 'sale' | 'assumed' }.
 */
export function buildJobs(data) {
  const jobs = new Map();
  const job = (key, seed) => {
    if (!jobs.has(key)) jobs.set(key, Object.assign({ key, payments: [], notes: [] }, seed));
    return jobs.get(key);
  };

  // 1. Orders from the website emails
  for (const o of data.webOrders) {
    job(o.order_no, {}).order = o;
  }
  // 2. Website invoices: an order's invoice joins its order; walk-ins and pay links are their own sale
  const invBySeq = new Map();
  for (const i of data.invoices) {
    const key = i.order_number && PCT_RE.test(i.order_number) ? i.order_number : '#' + i.seq;
    invBySeq.set(i.seq, key);
    job(key, {}).invoice = i;
  }
  // 3. Website payments. Card payments are matched to Stripe below by payment intent.
  const keyByPi = new Map();
  const sitePayByPi = new Map();
  for (const p of data.payments) {
    // 'books:<n>' rows are this app's own manual_payments, copied to the website so the reader agrees (_site_sync.js)
    if (String(p.id || '').startsWith('books:')) continue;
    const key = invBySeq.get(p.invoice_seq);
    if (!key) continue;
    if (p.stripe_pi) { keyByPi.set(p.stripe_pi, key); sitePayByPi.set(p.stripe_pi, p); continue; }
    job(key).payments.push({ date: localDate(p.at), bankDate: localDate(p.at), method: niceMethod(p.method), amount: c(p.amount), fee: 0, source: 'website', note: p.note || '' });
  }
  // 4. Stripe payments
  const usedPi = new Set();
  const payLinks = [];
  for (const l of data.lines) {
    if (!/^(charge|refund|partial_capture_reversal)$/.test(l.category)) continue;
    const desc = String(l.description || '');
    let key = (l.payment_intent && keyByPi.get(l.payment_intent)) || (PCT_RE.exec(desc) || [])[0] || null;
    // Pay-link charge ("PC Tires order INV-VHAPNKF"): no order number on it. Matched below to the
    // one open sale it pays exactly (Derek Shaw paid $1,106.08 this way on Oct 20 and sat in AR for weeks).
    if (!key && /\bINV-[A-Z0-9]{5,}\b/i.test(desc) && l.category === 'charge' && l.gross > 0) { payLinks.push(l); if (l.payment_intent) usedPi.add(l.payment_intent); continue; }
    if (!key) {
      // No sale record: a walk-in before the website numbered invoices, an old pay link, or a test
      const ref = desc.replace(/^PC Tires\s+(order\s+)?/i, '').trim() || 'Stripe charge';
      key = 'stripe:' + (l.payment_intent || l.source_id || l.id);
      job(key, { stripeOnly: true, label: ref.replace(/^walk-?in/i, 'Walk-in'), test: /\btest\b/i.test(desc) });
    }
    if (l.payment_intent) usedPi.add(l.payment_intent);
    job(key).payments.push({
      date: localDate(l.created), bankDate: l.payout_date,
      method: /affirm/i.test((jobs.get(key).order || {}).payment_label || '') && !/-DEP\b/.test(desc) ? 'Stripe, Affirm' : methodForStripe(l, sitePayByPi.get(l.payment_intent)),
      amount: l.gross, fee: l.fee, source: 'stripe', lineId: l.id, payoutStatus: l.payout_status, desc,
    });
  }
  // 5. Card payments the website recorded that Stripe has not paid out yet
  for (const [pi, p] of sitePayByPi) {
    if (usedPi.has(pi)) continue;
    const key = keyByPi.get(pi);
    job(key).payments.push({ date: localDate(p.at), bankDate: null, method: niceMethod(p.method), amount: c(p.amount), fee: null, source: 'website-card', note: 'Not paid out by Stripe yet' });
  }

  // 5b. Pay-link charges: the one unpaid sale (within 60 days before) whose balance, or balance less a
  //     $50 deposit sent by e-transfer, equals the charge. Anything else stays its own line to check.
  for (const l of payLinks) {
    const d = localDate(l.created);
    const due = j => {
      const total = j.invoice && j.invoice.total != null ? c(j.invoice.total) : j.order && j.order.total != null ? c(j.order.total) : null;
      if (total == null || j.test) return null;
      return total - j.payments.reduce((t, p) => t + (p.amount || 0), 0);
    };
    const jd = j => (j.order && j.order.order_date) || (j.invoice && localDate(j.invoice.created_at)) || '';
    const cands = [...jobs.values()].filter(j => {
      const b = due(j), od = jd(j);
      return b != null && od && od <= d && od >= addDays(d, -60) && (b === l.gross || b - 5000 === l.gross);
    });
    const desc = String(l.description || '');
    const key = cands.length === 1 ? cands[0].key : 'stripe:' + (l.payment_intent || l.source_id || l.id);
    if (cands.length !== 1) job(key, { stripeOnly: true, label: desc.replace(/^PC Tires\s+(order\s+)?/i, '').trim() || 'Stripe charge' });
    job(key).payments.push({ date: d, bankDate: l.payout_date, method: methodForStripe(l, sitePayByPi.get(l.payment_intent)), amount: l.gross, fee: l.fee,
      source: 'stripe', lineId: l.id, payoutStatus: l.payout_status, desc, note: cands.length === 1 ? 'Pay link ' + ((/INV-[A-Z0-9]+/i.exec(desc) || [])[0] || '') + ': matched by amount' : '' });
  }

  // 6. Corrections recorded in the app, by order or invoice number:
  //    merge (a walk-in charge that was really part of an order), manual payments (cash the website missed),
  //    cancel / ok (below)
  const normKey = normJobKey;
  const findJob = k => findJobIn(jobs.values(), k);
  for (const a of (data.adjustments || []).filter(a => a.action === 'merge')) {
    const from = findJob(a.job_key), into = findJob(a.note);
    if (!from || !into || from === into) continue;
    // The same money may also have been typed onto the new order on the website ("Paid another way",
    // e.g. Bezaire Dec 8: 18" order PCT-I416AN moved to the 20" order PCT-9N2RVC) — drop that copy
    const moved = from.payments.reduce((t, p) => t + p.amount, 0), fromKey = normKey(a.job_key);
    into.payments = into.payments.filter(p => !(p.source === 'website' && !/card|stripe/i.test(p.method || '')
      && (Math.abs(p.amount - moved) <= 100 || String(p.note || '').toUpperCase().includes(fromKey))));
    for (const p of from.payments) into.payments.push({ ...p, note: ((p.note || '') + ' (charged as ' + fromKey + ')').trim() });
    into.mergedFrom = (into.mergedFrom ? into.mergedFrom + ', ' : '') + normKey(a.job_key);
    // The sales journal never drops a number (Caleb, Dec 10): a numbered order or invoice that was
    // folded into another one stays as its own line, at $0, saying where it went.
    if ((from.invoice && from.invoice.seq) || (from.order && from.order.order_no)) {
      from.moved = { into: [into.invoice && '#' + into.invoice.seq, into.order && into.order.order_no].filter(Boolean).join(' ') || normKey(a.note),
        paid: from.payments.reduce((t, p) => t + (p.amount || 0), 0) };
      from.payments = [];
    } else {
      for (const [k, v] of jobs) if (v === from) jobs.delete(k);
    }
  }
  for (const m of data.manualPayments || []) {
    const j = findJob(m.job_key);
    if (j) j.payments.push({ mid: m.id, date: m.pay_date, bankDate: null, method: m.method, amount: c(m.amount), fee: 0, source: 'manual', note: m.note || 'recorded in AI Bookkeeper' });
  }
  const adj = new Map((data.adjustments || []).filter(a => a.action !== 'merge').map(a => [normKey(a.job_key), a]));
  if (adj.size) for (const j of jobs.values()) {
    const keys = [j.order && j.order.order_no, j.invoice && j.invoice.order_number, j.invoice && '#' + j.invoice.seq, j.key].filter(Boolean).map(k => String(k).toUpperCase());
    j.adjust = keys.map(k => adj.get(k)).find(Boolean) || null;
  }
  // Notes typed on a sale (app, phone, Ask box): they follow the sale everywhere it is shown
  for (const n of data.jobNotes || []) {
    const j = findJob(n.job_key);
    if (j) (j.userNotes || (j.userNotes = [])).push({ id: n.id, date: String(n.created_at || '').slice(0, 10), note: n.note, author: n.author || '' });
  }
  // Money tied by hand to the sale it paid ("make the invoice" / "it's this invoice")
  const links = new Map((data.moneyLinks || []).map(l => [l.source, l]));
  const all = [];
  const byHand = { links, findJob: k => findJobIn(all, k), nots: data.receiptNos || [] };
  // 7. Finish each job: totals, tax, balance, status, HST per Stripe payment
  const hstByLine = new Map();
  for (const j of jobs.values()) finishJob(j, hstByLine);
  for (const j of jobs.values()) all.push(j);
  // 7. Customer e-transfers from the BMO notices (phase 4a); re-finish the sales they paid
  const et = matchEtransfers(all, data.etransfers || [], byHand);
  for (const j of et.touched) finishJob(j, hstByLine);
  // 8. Cash / cheque deposits on the BMO statement (phase 4b)
  // (with the deposits typed from the BMO app before the statement came, and the splits of one deposit across sales)
  const bmoLines = withTypedDeposits((data.statementLines || []).filter(l => l.account === 'BMO'), data);
  byHand.parts = depositPartsByLine(bmoLines, data);
  const deposits = matchDeposits(all, bmoLines, byHand);
  for (const d of deposits.values()) for (const j of d.split ? d.split.filter(x => x.job).map(x => x.job) : [d.job]) finishJob(j, hstByLine);
  // TDG invoices from before the books began (archive) stay out of the matching, except the ones tied to a sale by hand
  const tiedDocs = new Set((data.tdgLinks || []).map(l => l.doc_number));
  let keyIdx = null;   // every sale by each of its keys, built once (dozens of links, hundreds of sales)
  const findTied = k => { if (!keyIdx) { keyIdx = new Map(); for (const j of all) for (const x of jobKeys(j)) if (!keyIdx.has(x)) keyIdx.set(x, j); } return keyIdx.get(normJobKey(k)) || null; };
  const tdg = matchTdg(all, (data.tdgDocs || []).filter(x => tdgLive(x) || tiedDocs.has(x.number)).map(x => ({ ...x })), data.today || localDate(new Date().toISOString()), data.tdgLinks || [], findTied);
  for (const j of all) {
    if (j.tdgActual != null) {
      j.tdgExpected = j.tdgTotal;
      j.tdgTotal = j.tdgActual;
      j.tdgHst = Math.round(j.tdgTotal * 13 / 113);
      j.profit = j.subtotal - (j.tdgTotal - j.tdgHst) - j.stripeFee;
    }
    if (j.cancelled || j.moved) {
      // Tires went back to TDG: no TDG invoice is expected; an invoice with no credit means the credit is still to come
      j.tdgOpen = false;
      if (j.tdgActual == null) { j.tdgTotal = null; j.tdgHst = null; j.profit = j.subtotal - j.stripeFee; }
      else if (j.tdgActual > 0) j.status += '. TDG invoiced it and no credit memo yet: watch for TDG\'s credit.';
    }
  }
  return { jobs: all, hstByLine, tdg, etransfers: et.rows, deposits };
}

// The website invoice was changed at the counter after the books' price change: the counter's total is the latest
// (Caleb, Dec 16: a change on either side shows on the other). Books changes are note segments starting "[books]".
function counterChangedLater(i, adj) {
  if (!i || i.total == null || !i.note) return false;
  const segs = String(i.note).split(' | ');
  const lastBooks = segs.map(x => /^\[books\]/.test(x)).lastIndexOf(true);
  const lastCounter = segs.map(x => /^Changed at the counter/.test(x)).lastIndexOf(true);
  if (lastCounter < 0 || lastCounter < lastBooks) return false;
  if (lastBooks >= 0) return true;
  const d = (/^Changed at the counter (\d{4}-\d{2}-\d{2})/.exec(segs[lastCounter]) || [])[1] || '';
  return !!d && d >= String(adj.created_at || '').slice(0, 10);
}

function finishJob(j, hstByLine) {
  {
    const o = j.order, i = j.invoice;
    j.payments.sort((a, b) => String(a.date).localeCompare(String(b.date)));
    const paid = j.payments.reduce((s, p) => s + (p.amount || 0), 0);
    j.pct = o ? o.order_no : (i && i.order_number) || (PCT_RE.test(j.key) ? j.key : '');
    j.invoiceNo = i ? String(i.seq) : '';
    j.name = (o && o.customer) || (i && i.customer) || j.label || (i && i.kind === 'walkin' ? 'Walk-in' + (i.description ? ' — ' + i.description : '') : '') || (j.pct ? '(order email not loaded)' : '');
    j.date = (o && o.order_date) || (i && localDate(i.created_at)) || (j.payments[0] && j.payments[0].date) || '';
    // Total and tax: the invoice is the legal record; the order email next; else what was paid
    if (i && i.total != null) { j.total = c(i.total); j.hst = i.tax != null ? c(i.tax) : null; }
    else if (o && o.total != null) { j.total = c(o.total); j.hst = o.hst != null ? c(o.hst) : null; }
    else { j.total = paid; j.hst = null; }
    j.taxBasis = j.hst != null ? 'sale' : 'assumed';
    if (j.hst == null) j.hst = Math.round(j.total * 13 / 113);
    j.subtotal = j.total - j.hst;
    j.paid = paid;
    j.balance = j.total - paid;
    // A walk-in charge folded into this order paid a little more than the order (the card-fee surcharge):
    // that extra is part of the sale, HST included
    if (j.mergedFrom && j.balance < 0 && j.balance > -5000) {
      const x = -j.balance, xh = Math.round(x * 13 / 113);
      j.surcharge = x; j.total += x; j.hst += xh; j.subtotal = j.total - j.hst; j.balance = 0;
    }
    // A recorded e-transfer came a few cents short (the customer rounded down, see matchEtransfers 0b):
    // the sale is what was paid, nothing is owed, and nobody is chased for a dime.
    j.roundedDown = 0;
    const shortBy = j.payments.reduce((s, p) => s + (p.shortBy || 0), 0);
    if (shortBy > 0 && j.balance === shortBy && j.balance <= 100 && j.total > j.balance && !(j.adjust && j.adjust.action === 'price')) {
      const was = j.total;
      j.total -= j.balance; j.hst = Math.round(j.hst * j.total / was); j.subtotal = j.total - j.hst;
      j.roundedDown = j.balance; j.balance = 0;
    }
    const depPaid = j.payments.filter(p => /-DEP\b/.test(p.desc || '')).reduce((t, p) => t + p.amount, 0);
    j.deposit = o && o.deposit > 0 ? c(o.deposit) : depPaid;
    j.stripeFee = j.payments.reduce((s, p) => s + (p.fee || 0), 0);
    j.tires = o ? o.tires || 0 : 0;
    j.tdgSo = o ? o.tdg_so || '' : '';
    j.tdgTotal = o && o.tdg_total != null ? c(o.tdg_total) : null;
    j.tdgHst = o && o.tdg_hst != null ? c(o.tdg_hst) : (j.tdgTotal != null ? Math.round(j.tdgTotal * 13 / 113) : null);
    j.profit = j.subtotal - (j.tdgTotal != null ? j.tdgTotal - j.tdgHst : 0) - j.stripeFee;
    // Price changed at the counter (Caleb, Dec 7: Marcie Tuach): the sale is the agreed price,
    // HST 13/113 of it; the tires still went out, so the TDG cost stays.
    if (j.adjust && j.adjust.action === 'price' && j.adjust.kept != null && !counterChangedLater(i, j.adjust)) {
      j.orderTotal = j.total;
      j.total = c(j.adjust.kept); j.hst = Math.round(j.total * 13 / 113); j.taxBasis = 'sale'; j.subtotal = j.total - j.hst;
      j.balance = j.total - paid;
      j.profit = j.subtotal - (j.tdgTotal != null ? j.tdgTotal - j.tdgHst : 0) - j.stripeFee;
      j.priceNote = /^Invoice (edited|changed)/i.test(j.adjust.note || '') ? ` (invoice changed from $${d(j.orderTotal).toFixed(2)})` : ` (price changed at the counter from $${d(j.orderTotal).toFixed(2)}${j.adjust.note ? ': ' + j.adjust.note : ''})`;
    }
    const last = j.payments.filter(p => p.amount > 0).slice(-1)[0];
    j.missingOrder = !!(j.pct && !o);
    const depositOnly = !o && !i && j.payments.length && j.payments.every(p => /-DEP\b/.test(p.desc || ''));
    if (depositOnly) { j.deposit = paid; }
    if (j.test) j.status = 'Test charge, not a sale';
    else if (depositOnly) j.status = `Deposit $${d(paid).toFixed(2)} received; order total unknown`;
    else if (j.total > 0 && j.balance <= 0) j.status = 'PAID ' + longDate(last ? last.date : j.date) + (j.balance < 0 ? ` (overpaid $${d(-j.balance).toFixed(2)})` : '') + (j.surcharge ? ` (incl. $${d(j.surcharge).toFixed(2)} card fee, charged as ${j.mergedFrom})` : '');
    else if (paid > 0) j.status = `Balance owing $${d(j.balance).toFixed(2)}`;
    else j.status = 'Not paid';
    j.methods = [...new Set(j.payments.map(p => p.method))].join(', ');
    if (j.priceNote) j.status += j.priceNote;
    if (j.roundedDown) j.status += ` ($${d(j.roundedDown).toFixed(2)} less than the invoice came: rounded down by the customer)`;

    // Cancelled order: the sale becomes what we kept (HST 13/113 of it); nothing more is owed
    if (j.adjust && j.adjust.action === 'cancel') {
      const kept = j.adjust.kept != null ? c(j.adjust.kept) : paid;
      j.cancelled = true; j.orderTotal = j.total;
      j.total = kept; j.hst = Math.round(kept * 13 / 113); j.taxBasis = 'sale'; j.subtotal = j.total - j.hst;
      j.balance = j.total - paid; j.tdgTotal = null; j.tdgHst = null;
      j.profit = j.subtotal - j.stripeFee;
      j.status = `CANCELLED: $${d(kept).toFixed(2)} kept${j.adjust.note ? ' (' + j.adjust.note + ')' : ''}` + (j.balance > 0 ? `; $${d(j.balance).toFixed(2)} still to collect` : j.balance < 0 ? `; $${d(-j.balance).toFixed(2)} to refund` : '');
    }

    // Voided on the website: the number stays in the journal, as a void
    if (i && /^void/i.test(i.status || '') && !j.moved) {
      j.voided = true;
      j.status = 'VOID: invoice cancelled on the website' + (paid ? `; $${d(paid).toFixed(2)} was paid on it: check` : ', no sale');
    }

    // Folded into another sale: keep the line and its number, with no money on it
    if (j.moved) {
      j.orderTotal = j.total;
      j.total = 0; j.hst = 0; j.subtotal = 0; j.paid = 0; j.balance = 0; j.deposit = 0; j.stripeFee = 0; j.profit = 0;
      j.taxBasis = 'sale'; j.tdgTotal = null; j.tdgHst = null; j.methods = '';
      j.status = `MOVED to ${j.moved.into}: this ${i ? 'invoice' : 'order'} ($${d(j.orderTotal).toFixed(2)}) was replaced` + (j.moved.paid ? `; the $${d(j.moved.paid).toFixed(2)} paid on it counts there` : '');
    }

    // HST share of each payment, in proportion to the sale; the final payment
    // of a fully paid sale takes the remainder so the sale's HST adds up exactly.
    let allocated = 0;
    j.payments.forEach((p, idx) => {
      let h;
      const isLast = idx === j.payments.length - 1 && j.balance === 0;
      if (isLast) h = j.hst - allocated;
      // A sale cancelled with nothing kept has no total to share out: each payment carries its own 13/113, so the
      // deposit and its refund cancel each other (found Dec 15 against Andrea's workbook: Chandler Wilson's $50
      // and Lisa Libby's $458.92 showed no HST coming in and HST going back out).
      else h = j.total ? Math.round(p.amount * j.hst / j.total) : j.cancelled ? Math.round(p.amount * 13 / 113) : 0;
      allocated += h;
      p.hst = h;
      if (p.lineId) hstByLine.set(p.lineId, { hst: j.test ? 0 : h, basis: j.taxBasis, test: !!j.test, rate: j.subtotal ? j.hst / j.subtotal : null, inv: j.invoiceNo, name: j.name, pct: j.pct });
    });
  }
}

function niceMethod(m) {
  m = String(m || '');
  if (/e-?transfer/i.test(m)) return 'E-transfer';
  if (/cash/i.test(m)) return 'Cash';
  if (/debit|interac/i.test(m)) return 'Debit';
  if (/affirm/i.test(m)) return 'Affirm';
  if (/visa|mastercard|amex/i.test(m)) return 'Card (reader)';
  if (/pay link/i.test(m)) return 'Stripe pay link';
  return 'Stripe';
}
function methodForStripe(l, sitePay) {
  if (sitePay) return niceMethod(sitePay.method);
  if (/walk-?in|balance/i.test(l.description || '')) return 'Stripe (reader)';
  return 'Stripe';
}
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sept', 'Oct', 'Nov', 'Dec'];
export function longDate(ymd) {
  if (!ymd) return '';
  const [y, m, dd] = ymd.split('-');
  return `${MONTHS[+m - 1]} ${+dd}, ${y}`;
}

// ── Sales Invoices tab, in Andrea's layout ─────────────────────────

export const SALES_HEADER = ['Date', 'Name', 'TDG Invoice', 'TDG Sales Order', 'PC Tires Invoice Number', 'Total', 'HST on sales',
  'Subtotal on Sale', 'Category', 'Deposit', 'Remaining Balance', 'Payment Details', 'Payment Status', '', 'Number of Tires',
  'TDG Price', 'HST paid to TDG', 'subtotal on tires', 'Total Stripe Fee', 'Profit'];
const SALES_NOTE_COL = 22;   // column W

/** Jobs that belong in a quarter: sold in it, or money for them reached the bank in it. */
export function jobsForQuarter(jobs, q) {
  const inQ = x => x && x >= q.start && x <= q.end;
  return jobs.filter(j => inQ(j.date) || j.payments.some(p => inQ(p.bankDate)))
    .sort((a, b) => String(a.date).localeCompare(String(b.date)) || String(a.pct || a.invoiceNo).localeCompare(String(b.pct || b.invoiceNo)));
}

export function salesTabValues(q, jobs, websiteOk) {
  const values = [];
  const row = (cells, note) => { const r = cells.slice(); while (r.length < SALES_NOTE_COL) r.push(''); r.push(note || ''); values.push(r); };
  row(['Sales Invoices', q.label], '');
  row(['Accounts Receivable', '', '', '', '', '', 'REVENUE'], '');
  row(SALES_HEADER, 'Check');
  row(['', `Built by AI Bookkeeper from the website, its order emails and Stripe. TDG price is TDG's own invoice when it has arrived, otherwise the cost on the order email.${websiteOk ? '' : ' The website invoice database could not be read on this run.'}`], '');
  let tot = 0, hst = 0, bal = 0, fee = 0;
  for (const j of jobs) {
    const notes = (j.userNotes || []).map(n => `Note (${shortDate(n.date)}): ${String(n.note).replace(/\.$/, '')}.`);
    if (j.taxBasis === 'assumed' && !j.test) notes.push('No sale record found: HST taken as 13/113 of what was paid.');
    if (j.payments.some(p => p.source === 'website-card')) notes.push('Card payment not paid out by Stripe yet.');
    if (j.order && !j.order.tdg_so && !j.stripeOnly) notes.push('No TDG order on the order email.');
    if (j.invoice && /^books:/.test(j.invoice.ref || '')) notes.push('Invoice made in the app (Invoice Wizard).');
    if (j.invoice && j.invoice.old) notes.push('Invoice from before the 5000 numbers (PDF emailed, not saved in the app). ' + (j.invoice.note || ''));
    if (j.invoice && /Changed at the counter/.test(j.invoice.note || '')) notes.push(String(j.invoice.note).split(' | ').filter(x => /Changed at the counter/.test(x)).join(' | '));
    if (j.missingOrder) notes.push('Order email not loaded yet: TDG order and tire count missing.');
    if (j.tdgOpen) notes.push('No TDG invoice yet. If the order was cancelled, TDG owes a refund on the card.');
    if (j.tdgExpected != null && j.tdgActual != null && j.tdgExpected !== j.tdgActual) notes.push(`TDG invoiced $${d(j.tdgActual).toFixed(2)}; the order email expected $${d(j.tdgExpected).toFixed(2)}.`);
    if (j.test) notes.push('Test charge. Confirm it can be left out.');
    const ref = [j.pct, j.invoiceNo ? '#' + j.invoiceNo : ''].filter(Boolean).join(' ') || (j.label || '');
    row([
      j.date, j.name || j.label || '', j.tdgInvoiceNos || '', j.tdgSo || (j.stripeOnly || !j.pct ? 'n/a' : ''), ref,
      d(j.total), d(j.hst), d(j.subtotal), j.invoice && j.invoice.kind === 'consulting' ? 'Consulting' : j.invoice && j.invoice.kind === 'books' && !/tire|tpms|sensor|install|mount|flat|repair|swap|balanc|rotat|change ?over|wheel|rim/i.test(j.invoice.description || '') ? 'Other' : 'Tires',
      j.deposit ? `$${d(j.deposit).toFixed(2).replace(/\.00$/, '')} ${/cash/i.test((j.order && j.order.payment_label) || '') ? 'Cash' : 'Stripe'}` : 'No',
      j.deposit ? d(Math.max(0, j.total - j.deposit)) : 0, j.methods || '', j.status, '',
      j.tires || '', j.tdgTotal != null ? d(j.tdgTotal) : '', j.tdgHst != null ? d(j.tdgHst) : '',
      j.tdgTotal != null ? d(j.tdgTotal - j.tdgHst) : '', j.stripeFee ? d(j.stripeFee) : '', d(j.profit),
    ], notes.join(' '));
    if (!j.test) { tot += j.total; hst += j.hst; bal += Math.max(0, j.balance); fee += j.stripeFee; }
  }
  // Every invoice number is accounted for: say so if one in this quarter's run isn't in the books
  const nums = jobs.map(j => +j.invoiceNo).filter(n => n >= 5000 && n < 10000).sort((a, b) => a - b);
  const gaps = [];
  for (let n = nums[0]; nums.length && n <= nums[nums.length - 1]; n++) if (!nums.includes(n)) gaps.push('#' + n);
  row([], '');
  if (gaps.length) row(['', `Invoice numbers with no record in the books: ${gaps.join(', ')}. Check the website: a number should never be skipped.`], 'Check');
  const t = new Array(20).fill('');
  t[1] = `Quarter totals (${jobs.length} sales)`; t[5] = d(tot); t[6] = d(hst); t[7] = d(tot - hst); t[12] = `Owing $${d(bal).toFixed(2)}`; t[18] = d(fee);
  row(t, '');
  return values;
}

// ── TDG tab, in the Amex tab layout ────────────────────────────────

const AMEX_HEADER = ['Date', 'Name', 'Total', 'Receipt', 'HST on sales', 'Consulting revenue', 'Lawn Care Revenue', 'Other Revenue', '',
  'HST paid on expenses', 'AMEX Payment', 'Conferences', 'Dues & Memberships', 'Fuel', 'Insurance', 'Vehicle Repairs / Maintenance',
  'Interest & Bank charges', 'Meals & Entertainment', 'Professional Fees', 'TIRES purchased by Customer Inventory - Materials COGS'];
const TDG_NOTE_COL = 39;   // column AN, past her last column (AL)

export function tdgTabValues(q, tdg, jobs) {
  const values = [];
  const row = (cells, note) => { const r = cells.slice(); while (r.length < TDG_NOTE_COL) r.push(''); r.push(note || ''); values.push(r); };
  row(['TDG invoices and credits for the Amex tab', q.label], '');
  row(['', '', '', '', 'REVENUE', '', '', '', '', 'EXPENSES'], '');
  row(AMEX_HEADER, 'Which sale');
  row(['', "Built by AI Bookkeeper from TDG's invoice and credit-memo emails. Columns A to T line up with the Amex tab. Dates are TDG's document dates; the card charge is usually 0 to 3 days earlier."], '');
  const inQ = x => x >= q.start && x <= q.end;
  let tot = 0, hst = 0;
  for (const dct of tdg.docs.filter(x => inQ(x.doc_date)).sort((a, b) => a.doc_date.localeCompare(b.doc_date) || a.number.localeCompare(b.number))) {
    const sign = dct.kind === 'credit' ? -1 : 1;
    const total = sign * Math.round(dct.amount * 100);
    const h = sign * Math.round(Math.round(dct.amount * 100) * 13 / 113);
    const cells = new Array(20).fill('');
    cells[0] = dct.doc_date;
    cells[1] = 'Tire Discounter Group' + (dct.kind === 'credit' ? ' (credit, return)' : '');
    cells[2] = total / 100; cells[3] = dct.number; cells[9] = h / 100; cells[19] = (total - h) / 100;
    const j = dct.job;
    const note = j ? (dct.jobs || [j]).map(x => `${x.invoiceNo ? '#' + x.invoiceNo + ' ' : ''}${x.pct || ''} ${x.name || ''}`.replace(/\s+/g, ' ').trim()).join(' + ') + (dct.against ? ` · return of ${dct.against}` : '')
      : dct.kind === 'credit' ? (dct.against ? `Return of ${dct.against}` : 'Credit with no matching invoice') : 'No website order: stock, phone or parts order';
    row(cells, note);
    tot += total; hst += h;
  }
  row([], '');
  const t = new Array(20).fill(''); t[1] = 'Quarter totals'; t[2] = tot / 100; t[9] = hst / 100; t[19] = (tot - hst) / 100;
  row(t, '');
  // Orders TDG never invoiced: probably cancelled, refund owed on the card
  const openJobs = jobs.filter(j => j.tdgOpen && j.date >= q.start && j.date <= q.end);
  row([], '');
  row(['', 'TDG orders with no TDG invoice (probably cancelled: check the card for the refund)'], '');
  if (!openJobs.length) row(['', 'None.'], '');
  for (const j of openJobs) {
    const cells = new Array(20).fill('');
    cells[0] = j.date; cells[1] = `${j.pct} ${j.name}`; cells[2] = d(j.tdgTotal); cells[3] = j.tdgSo || '';
    row(cells, 'TDG charged the card when the order was placed. Watch the Amex statement for the refund.');
  }
  return values;
}
