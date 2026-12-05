// ════════════════════════════════════════════════════════════════════
// STRIPE → BANK TAB (Phase 1)
//
// 1. syncStripe(env)        Reads payouts and the transactions inside each
//                           one with the read-only key (STRIPE_READ_KEY) and
//                           stores them in D1 (migration 0007).
// 2. bankRowsForPayout()    Turns one payout into rows in Andrea's Bank-tab
//                           layout: a parent "Stripe payout" row, then one
//                           row per sale with HST on sales, Tires Sales and
//                           Install, and the exact Stripe fee.
// 3. writeStripeTab(env)    Writes a quarter's payouts to a tab in the books
//                           sheet, columns A–M lined up with her Bank tab so
//                           rows can be copied straight across.
//
// HST is split at 13/113 for now. Phase 2 replaces that with the tax on the
// sale's own invoice (status-card sales are 5%).
// ════════════════════════════════════════════════════════════════════

import { getSpreadsheetMetadata, spreadsheetsBatchUpdate, batchUpdate } from './_sheets.js';

const STRIPE_API = 'https://api.stripe.com/v1/';
const TZ = 'America/Toronto';
const MAX_PAYOUTS_PER_RUN = 15;          // keeps one run well under subrequest limits
const LOOKBACK_DAYS = 400;               // payouts listed this far back each run

// ── Stripe reads ────────────────────────────────────────────────────

async function stripeGet(env, path) {
  const r = await fetch(STRIPE_API + path, { headers: { Authorization: 'Bearer ' + env.STRIPE_READ_KEY } });
  const d = await r.json().catch(() => ({}));
  if (r.status !== 200) throw new Error('Stripe ' + r.status + ': ' + (d.error && d.error.message || 'request failed'));
  return d;
}

async function listAll(env, path) {
  const out = [];
  let after = null;
  for (let i = 0; i < 20; i++) {
    const d = await stripeGet(env, path + (path.includes('?') ? '&' : '?') + 'limit=100' + (after ? '&starting_after=' + after : ''));
    out.push(...(d.data || []));
    if (!d.has_more || !d.data.length) break;
    after = d.data[d.data.length - 1].id;
  }
  return out;
}

/** Pull new payouts and the transactions in each. Returns counts only. */
export async function syncStripe(env) {
  if (!env.STRIPE_READ_KEY) return { ok: false, error: 'No STRIPE_READ_KEY' };
  const since = Math.floor(Date.now() / 1000) - LOOKBACK_DAYS * 86400;
  const payouts = await listAll(env, 'payouts?arrival_date%5Bgte%5D=' + since);

  const known = new Map();
  const rows = await env.DB.prepare('SELECT id, status, lines_synced FROM stripe_payouts').all();
  for (const r of rows.results || []) known.set(r.id, r);

  let fetched = 0, updated = 0, pending = 0;
  // Oldest first, so a backlog fills in date order across runs
  payouts.sort((a, b) => a.arrival_date - b.arrival_date);
  for (const p of payouts) {
    const prev = known.get(p.id);
    if (!prev || prev.status !== p.status) {
      await env.DB.prepare(
        `INSERT INTO stripe_payouts (id, arrival_date, amount, currency, status, automatic, created, lines_synced, synced_at)
         VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, COALESCE((SELECT lines_synced FROM stripe_payouts WHERE id = ?1), 0), datetime('now'))
         ON CONFLICT(id) DO UPDATE SET status = excluded.status, amount = excluded.amount, arrival_date = excluded.arrival_date, synced_at = datetime('now')`
      ).bind(p.id, utcDate(p.arrival_date), p.amount, p.currency, p.status, p.automatic ? 1 : 0, isoTime(p.created)).run();
      updated++;
    }
    const linesDone = prev && prev.lines_synced;
    if (linesDone || !p.automatic || p.status === 'failed' || p.status === 'canceled') continue;
    if (fetched >= MAX_PAYOUTS_PER_RUN) { pending++; continue; }
    await syncPayoutLines(env, p.id);
    fetched++;
  }
  return { ok: true, payouts: payouts.length, updated, linesFetched: fetched, stillToFetch: pending };
}

async function syncPayoutLines(env, payoutId) {
  const txns = await listAll(env,
    'balance_transactions?payout=' + payoutId + '&expand%5B%5D=data.source&expand%5B%5D=data.source.payment_intent');
  const stmts = [];
  for (const t of txns) {
    if (t.type === 'payout') continue;   // the payout's own transaction
    const src = t.source && typeof t.source === 'object' ? t.source : {};
    const pi = src.payment_intent && typeof src.payment_intent === 'object' ? src.payment_intent : null;
    const md = Object.assign({}, src.metadata || {}, pi ? pi.metadata || {} : {});
    stmts.push(env.DB.prepare(
      `INSERT OR REPLACE INTO stripe_lines
        (id, payout_id, category, created, gross, fee, net, description, source_id, payment_intent, order_ref, invoice_no, customer)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).bind(
      t.id, payoutId, t.reporting_category || t.type, isoTime(t.created),
      t.amount, t.fee, t.net,
      (src.description || (pi && pi.description) || t.description || '').slice(0, 300),
      src.id || null, pi ? pi.id : (typeof src.payment_intent === 'string' ? src.payment_intent : null),
      md.orderNumber || md.order || null, md.invoice ? String(md.invoice) : null, md.customer || null,
    ));
  }
  stmts.push(env.DB.prepare('UPDATE stripe_payouts SET lines_synced = 1, line_count = ? WHERE id = ?').bind(stmts.length, payoutId));
  await env.DB.batch(stmts);
}

// ── Rows in Andrea's Bank-tab layout ────────────────────────────────

// Her Bank tab: A Date · B Name · C Total · D Receipt · E HST on sales ·
// F Consulting · G Lawn Care · H Tires Sales and Install · I Other Revenue ·
// J (blank) · K HST paid · L Amex payment · M Stripe Bank Fee
export const BANK_HEADER = ['Date', 'Name', 'Total (Formula)', 'Receipt', 'HST on sales', 'Consulting revenue',
  'Lawn Care Revenue', 'Tires Sales and Install', "Other Revenue, 'Keep the Change'", '', 'HST paid on expenses',
  'Amex payment', 'Stripe Bank Fee'];
const NOTE_COL = 36;   // column AK: our notes, past her last column (AI)

const cents = n => Math.round(n);
const money = c => (c / 100).toFixed(2);

/**
 * payout: { id, arrival_date 'YYYY-MM-DD', amount (cents), status }
 * lines:  [{ category, created ISO, gross, fee, net (cents), description, order_ref, invoice_no, customer }]
 * Returns { rows: [{cells: [...13], note}], check: {ok, detail} }
 */
export function bankRowsForPayout(payout, lines) {
  const label = shortDate(payout.arrival_date);
  const see = 'see ' + label + ' Stripe payout';
  const out = [];
  let minBal = 0;
  let sumNet = 0;
  const kids = [];

  const sorted = [...lines].sort((a, b) => String(a.created).localeCompare(String(b.created)));
  for (const l of sorted) {
    sumNet += l.net;
    if (/minimum_balance/.test(l.category)) { minBal += l.net; continue; }
    const day = shortDate(localDate(l.created));
    const ref = refFor(l);
    const name = `${day} ${ref} $${money(Math.abs(l.gross))}${l.gross < 0 ? ' refunded' : ''} payout $${money(l.net)}`;
    const cells = blank();
    cells[1] = name; cells[2] = see; cells[3] = 'Stripe';
    const fee = l.fee ? l.fee / 100 : 0;
    let note = '';
    if (l.category === 'charge' || l.category === 'refund' || l.category === 'partial_capture_reversal') {
      if (/\btest\b/i.test(l.description || '')) {
        note = 'Test charge: not counted as a sale. Confirm, or move it to revenue.';
      } else {
        const hst = cents(l.gross * 13 / 113);
        cells[4] = hst / 100;
        cells[7] = (l.gross - hst) / 100;
      }
      if (fee) cells[12] = fee;
    } else {
      note = 'Stripe ' + l.category.replace(/_/g, ' ') + ': not a sale. Check how to book it.';
      if (fee) cells[12] = fee;
    }
    kids.push({ cells, note });
  }
  if (minBal) {
    const cells = blank();
    cells[1] = `Stripe minimum balance ${minBal > 0 ? 'released' : 'held back'} $${money(Math.abs(minBal))}`;
    cells[2] = see; cells[3] = 'Stripe';
    kids.push({ cells, note: 'Not a sale. Money Stripe held from an earlier payout, now paid out (accountant question 2).' });
  }

  const parent = blank();
  parent[0] = payout.arrival_date;
  parent[1] = 'Stripe payout' + (payout.status === 'paid' ? '' : ' (' + payout.status.replace('_', ' ') + ')');
  parent[2] = payout.amount / 100;
  parent[3] = `Stripe (${kids.length} transactions below)`;
  out.push({ cells: parent, note: '' }, ...kids);

  const ok = sumNet === payout.amount;
  return {
    rows: out,
    check: { ok, detail: ok ? 'Rows add up to the payout.' : `Rows add up to $${money(sumNet)}, payout is $${money(payout.amount)}.` },
  };
}

function refFor(l) {
  let d = String(l.description || '').replace(/^PC Tires\s+(order\s+)?/i, '').trim();
  if (/^walk-?in/i.test(d)) d = 'Walk-in' + d.replace(/^walk-?in/i, '');
  if (!d) d = l.order_ref || 'Stripe charge';
  if (l.invoice_no && !d.includes('#' + l.invoice_no)) d += ' #' + l.invoice_no;
  return d;
}

const blank = () => new Array(13).fill('');

// ── Dates ───────────────────────────────────────────────────────────

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function utcDate(sec) { return new Date(sec * 1000).toISOString().slice(0, 10); }
function isoTime(sec) { return new Date(sec * 1000).toISOString(); }
function shortDate(ymd) { const [, m, d] = ymd.split('-'); return MONTHS[+m - 1] + ' ' + (+d); }
function localDate(iso) {
  // en-CA formats as YYYY-MM-DD
  return new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(iso));
}

/** Fiscal quarter (year ends March 31) for a YYYY-MM-DD date. */
export function quarterOf(ymd) {
  const [y, m] = ymd.split('-').map(Number);
  const q = m >= 4 ? Math.ceil((m - 3) / 3) : 4;            // Apr–Jun 1, Jul–Sep 2, Oct–Dec 3, Jan–Mar 4
  const startMonth = [4, 7, 10, 1][q - 1];
  const startYear = y;
  const start = `${startYear}-${String(startMonth).padStart(2, '0')}-01`;
  const endMonth = startMonth + 2;
  const end = `${startYear}-${String(endMonth).padStart(2, '0')}-${new Date(Date.UTC(startYear, endMonth, 0)).getUTCDate()}`;
  const label = `Q${q} ${MONTHS[startMonth - 1]} to ${MONTHS[endMonth - 1]} ${startYear}`;
  return { q, start, end, label };
}

// ── Sheet output ────────────────────────────────────────────────────

/** Build the tab's cell grid for one quarter from stored data. */
export function stripeTabValues(quarter, payouts, linesByPayout, syncedAt) {
  const values = [];
  const row = (cells, note) => { const r = cells.slice(); while (r.length < NOTE_COL) r.push(''); r.push(note || ''); values.push(r); };
  row(['Stripe payouts for the Bank tab', quarter.label], '');
  row(['', '', '', '', 'REVENUE', '', '', '', '', '', 'EXPENSES'], '');
  row(BANK_HEADER, 'Check');
  row(['', `Built by AI Bookkeeper from Stripe${syncedAt ? ', ' + syncedAt + ' UTC' : ''}. Columns A to M line up with the Bank tab. HST is 13/113 of each sale until invoices are linked.`], '');

  let totPayout = 0, totHst = 0, totRev = 0, totFee = 0, problems = 0;
  for (const p of payouts) {
    const { rows, check } = bankRowsForPayout(p, linesByPayout.get(p.id) || []);
    rows.forEach((r, i) => row(r.cells, i === 0 ? (check.ok ? '' : check.detail) : r.note));
    if (!check.ok) problems++;
    totPayout += p.amount;
    for (const r of rows.slice(1)) {
      totHst += Math.round((+r.cells[4] || 0) * 100);
      totRev += Math.round((+r.cells[7] || 0) * 100);
      totFee += Math.round((+r.cells[12] || 0) * 100);
    }
  }
  row([], '');
  const t = new Array(13).fill('');
  t[1] = `Quarter totals (${payouts.length} payouts)`;
  t[2] = totPayout / 100; t[4] = totHst / 100; t[7] = totRev / 100; t[12] = totFee / 100;
  row(t, problems ? `${problems} payout(s) do not add up. See the notes above.` : 'Every payout adds up.');
  return values;
}

/** Write the quarter containing `ymd` (default today) to its own tab. */
export async function writeStripeTab(env, userId, ymd) {
  const quarter = quarterOf(ymd || localDate(new Date().toISOString()));
  const ps = await env.DB.prepare(
    'SELECT id, arrival_date, amount, status FROM stripe_payouts WHERE arrival_date BETWEEN ? AND ? AND status NOT IN (\'failed\',\'canceled\') ORDER BY arrival_date, id'
  ).bind(quarter.start, quarter.end).all();
  const payouts = ps.results || [];
  const linesByPayout = new Map();
  if (payouts.length) {
    const ls = await env.DB.prepare(
      `SELECT * FROM stripe_lines WHERE payout_id IN (SELECT id FROM stripe_payouts WHERE arrival_date BETWEEN ? AND ?)`
    ).bind(quarter.start, quarter.end).all();
    for (const l of ls.results || []) {
      if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []);
      linesByPayout.get(l.payout_id).push(l);
    }
  }
  const last = await env.DB.prepare('SELECT MAX(synced_at) s FROM stripe_payouts').first();
  const values = stripeTabValues(quarter, payouts, linesByPayout, last && last.s);

  const title = '💳 Stripe ' + quarter.label;
  const meta = await getSpreadsheetMetadata(env, userId);
  if (!meta.ok) return meta;
  let sheet = meta.sheets.find(s => s.title === title);
  if (!sheet) {
    const add = await spreadsheetsBatchUpdate(env, userId, [{ addSheet: { properties: { title, gridProperties: { rows: 400, columns: NOTE_COL + 1, frozenRowCount: 3 } } } }]);
    if (!add.ok) return add;
    sheet = add.result.replies[0].addSheet.properties;
  }
  // Clear, write, format the date and money columns
  const fmt = await spreadsheetsBatchUpdate(env, userId, [
    { updateCells: { range: { sheetId: sheet.sheetId }, fields: 'userEnteredValue' } },
    { repeatCell: { range: { sheetId: sheet.sheetId, startRowIndex: 4, startColumnIndex: 0, endColumnIndex: 1 },
        cell: { userEnteredFormat: { numberFormat: { type: 'DATE', pattern: 'mmm d, yyyy' } } }, fields: 'userEnteredFormat.numberFormat' } },
    { repeatCell: { range: { sheetId: sheet.sheetId, startRowIndex: 3, startColumnIndex: 2, endColumnIndex: 13 },
        cell: { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: '#,##0.00' } } }, fields: 'userEnteredFormat.numberFormat' } },
    { repeatCell: { range: { sheetId: sheet.sheetId, startRowIndex: 2, endRowIndex: 3 },
        cell: { userEnteredFormat: { textFormat: { bold: true }, wrapStrategy: 'WRAP' } }, fields: 'userEnteredFormat(textFormat,wrapStrategy)' } },
  ]);
  if (!fmt.ok) return fmt;
  const w = await batchUpdate(env, userId, [{ range: `'${title}'!A1`, values }]);
  if (!w.ok) return w;
  return { ok: true, tab: title, payouts: payouts.length, rows: values.length };
}
