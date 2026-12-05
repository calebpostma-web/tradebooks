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
// 3. writeStripeTabs(env)   Writes each quarter's payouts to a tab in the books
//                           sheet, columns A–M lined up with her Bank tab so
//                           rows can be copied straight across.
//
// HST is split at 13/113 for now. Phase 2 replaces that with the tax on the
// sale's own invoice (status-card sales are 5%).
// ════════════════════════════════════════════════════════════════════

import { getGoogleAccessToken, getUserSheetId } from './_google.js';

const SHEETS_API = 'https://sheets.googleapis.com/v4/spreadsheets/';

const STRIPE_API = 'https://api.stripe.com/v1/';
const TZ = 'America/Toronto';
// Workers Free allows 50 subrequests per run (fetches and D1 calls). A payout
// costs 3–4, so a backlog is worked through a few payouts per run.
const MAX_PAYOUTS_PER_RUN = 5;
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

  let fetched = 0, pending = 0;
  // Oldest first, so a backlog fills in date order across runs
  payouts.sort((a, b) => a.arrival_date - b.arrival_date);
  const upserts = payouts.filter(p => { const k = known.get(p.id); return !k || k.status !== p.status; }).map(p => env.DB.prepare(
    `INSERT INTO stripe_payouts (id, arrival_date, amount, currency, status, automatic, created, lines_synced, synced_at)
     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, 0, datetime('now'))
     ON CONFLICT(id) DO UPDATE SET status = excluded.status, amount = excluded.amount, arrival_date = excluded.arrival_date, synced_at = datetime('now')`
  ).bind(p.id, utcDate(p.arrival_date), p.amount, p.currency, p.status, p.automatic ? 1 : 0, isoTime(p.created)));
  if (upserts.length) await env.DB.batch(upserts);

  for (const p of payouts) {
    const prev = known.get(p.id);
    if ((prev && prev.lines_synced) || !p.automatic || p.status === 'failed' || p.status === 'canceled') continue;
    if (fetched >= MAX_PAYOUTS_PER_RUN) { pending++; continue; }
    await syncPayoutLines(env, p.id);
    fetched++;
  }
  return { ok: true, payouts: payouts.length, updated: upserts.length, linesFetched: fetched, stillToFetch: pending };
}

// Balance transactions name their source (ch_, re_, ...) without needing the
// "balance transaction sources" permission. Charges and refunds are then read
// by their time window with the Charges and Refunds permission and joined.
async function syncPayoutLines(env, payoutId) {
  const txns = (await listAll(env, 'balance_transactions?payout=' + payoutId)).filter(t => t.type !== 'payout');
  const src = new Map();
  const pull = async (kind, ids) => {
    if (!ids.length) return;
    const times = txns.filter(t => ids.includes(t.source)).map(t => t.created);
    const range = `created%5Bgte%5D=${Math.min(...times) - 3600}&created%5Blte%5D=${Math.max(...times) + 3600}`;
    for (const o of await listAll(env, kind + '?' + range)) src.set(o.id, o);
  };
  await pull('charges', txns.filter(t => /^(ch|py)_/.test(t.source || '')).map(t => t.source));
  await pull('refunds', txns.filter(t => /^(re|pyr)_/.test(t.source || '')).map(t => t.source));
  // A refund's description lives on its charge
  const stmts = [];
  for (const t of txns) {
    const o = src.get(t.source) || {};
    const charge = o.object === 'refund' ? (src.get(o.charge) || {}) : o;
    const md = Object.assign({}, charge.metadata || {}, o.metadata || {});
    stmts.push(env.DB.prepare(
      `INSERT OR REPLACE INTO stripe_lines
        (id, payout_id, category, created, gross, fee, net, description, source_id, payment_intent, order_ref, invoice_no, customer)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).bind(
      t.id, payoutId, t.reporting_category || t.type, isoTime(t.created),
      t.amount, t.fee, t.net,
      String(charge.description || o.description || t.description || '').slice(0, 300),
      t.source || null, o.payment_intent || charge.payment_intent || null,
      md.orderNumber || md.order || null, md.invoice ? String(md.invoice) : null, md.customer || null,
    ));
  }
  stmts.push(env.DB.prepare('UPDATE stripe_payouts SET lines_synced = 1, line_count = ? WHERE id = ?').bind(txns.length, payoutId));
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
export function stripeTabValues(quarter, payouts, linesByPayout, syncedAt, waiting) {
  const values = [];
  const row = (cells, note) => { const r = cells.slice(); while (r.length < NOTE_COL) r.push(''); r.push(note || ''); values.push(r); };
  row(['Stripe payouts for the Bank tab', quarter.label], '');
  row(['', '', '', '', 'REVENUE', '', '', '', '', '', 'EXPENSES'], '');
  row(BANK_HEADER, 'Check');
  row(['', `Built by AI Bookkeeper from Stripe${syncedAt ? ', ' + syncedAt + ' UTC' : ''}. Columns A to M line up with the Bank tab. HST is 13/113 of each sale until invoices are linked.`
    + (waiting ? ` ${waiting} payout(s) still loading.` : '')], '');

  let totPayout = 0, totHst = 0, totRev = 0, totFee = 0, problems = 0;
  for (const p of payouts) {
    if (p.lines_synced === 0) {
      const cells = new Array(13).fill('');
      cells[0] = p.arrival_date; cells[1] = 'Stripe payout'; cells[2] = p.amount / 100; cells[3] = 'Stripe';
      row(cells, 'Transactions still loading from Stripe.');
      totPayout += p.amount;
      continue;
    }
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

/**
 * Write one tab per quarter for the given dates (default: today). One Google
 * token and one metadata read for all of them, to stay inside subrequest limits.
 */
export async function writeStripeTabs(env, userId, dates) {
  const quarters = [];
  for (const d of (dates && dates.length ? dates : [undefined])) {
    const q = quarterOf(d || localDate(new Date().toISOString()));
    if (!quarters.some(x => x.label === q.label)) quarters.push(q);
  }
  const sheetId = await getUserSheetId(env, userId);
  if (!sheetId) return [{ ok: false, error: 'No sheet connected' }];
  const tok = await getGoogleAccessToken(env, userId);
  if (!tok.ok) return [{ ok: false, error: tok.error }];
  const api = async (path, method, body) => {
    const r = await fetch(SHEETS_API + sheetId + path, {
      method: method || 'GET',
      headers: { Authorization: 'Bearer ' + tok.accessToken, 'Content-Type': 'application/json' },
      body: body ? JSON.stringify(body) : undefined,
    });
    const d = await r.json().catch(() => ({}));
    if (d.error) throw new Error('Sheets: ' + d.error.message);
    return d;
  };
  const meta = await api('?fields=' + encodeURIComponent('sheets(properties(sheetId,title))'));
  const tabs = (meta.sheets || []).map(s => s.properties);

  const out = [];
  for (const quarter of quarters) {
    try {
      const [ps, ls, last] = await env.DB.batch([
        env.DB.prepare("SELECT id, arrival_date, amount, status, lines_synced FROM stripe_payouts WHERE arrival_date BETWEEN ?1 AND ?2 AND status NOT IN ('failed','canceled') ORDER BY arrival_date, id").bind(quarter.start, quarter.end),
        env.DB.prepare('SELECT l.* FROM stripe_lines l JOIN stripe_payouts p ON p.id = l.payout_id WHERE p.arrival_date BETWEEN ?1 AND ?2').bind(quarter.start, quarter.end),
        env.DB.prepare('SELECT MAX(synced_at) s, SUM(lines_synced = 0) waiting FROM stripe_payouts WHERE arrival_date BETWEEN ?1 AND ?2').bind(quarter.start, quarter.end),
      ]);
      const payouts = ps.results || [];
      const linesByPayout = new Map();
      for (const l of ls.results || []) {
        if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []);
        linesByPayout.get(l.payout_id).push(l);
      }
      const info = (last.results || [])[0] || {};
      const values = stripeTabValues(quarter, payouts, linesByPayout, info.s, info.waiting);

      const title = '💳 Stripe ' + quarter.label;
      let tab = tabs.find(t => t.title === title);
      if (!tab) {
        const add = await api(':batchUpdate', 'POST', { requests: [{ addSheet: { properties: { title, gridProperties: { rowCount: 400, columnCount: NOTE_COL + 1, frozenRowCount: 3 } } } }] });
        tab = add.replies[0].addSheet.properties;
        tabs.push(tab);
      }
      await api(':batchUpdate', 'POST', { requests: [
        { updateCells: { range: { sheetId: tab.sheetId }, fields: 'userEnteredValue' } },
        { repeatCell: { range: { sheetId: tab.sheetId, startRowIndex: 4, startColumnIndex: 0, endColumnIndex: 1 },
            cell: { userEnteredFormat: { numberFormat: { type: 'DATE', pattern: 'mmm d, yyyy' } } }, fields: 'userEnteredFormat.numberFormat' } },
        { repeatCell: { range: { sheetId: tab.sheetId, startRowIndex: 3, startColumnIndex: 2, endColumnIndex: 13 },
            cell: { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: '#,##0.00' } } }, fields: 'userEnteredFormat.numberFormat' } },
        ...[[1, 2, 340], [2, 3, 170], [3, 4, 190], [NOTE_COL, NOTE_COL + 1, 420]].map(([a, b, px]) => (
          { updateDimensionProperties: { range: { sheetId: tab.sheetId, dimension: 'COLUMNS', startIndex: a, endIndex: b }, properties: { pixelSize: px }, fields: 'pixelSize' } })),
        { repeatCell: { range: { sheetId: tab.sheetId, startRowIndex: 2, endRowIndex: 3 },
            cell: { userEnteredFormat: { textFormat: { bold: true }, wrapStrategy: 'WRAP' } }, fields: 'userEnteredFormat(textFormat,wrapStrategy)' } },
      ] });
      await api('/values/' + encodeURIComponent(`'${title}'!A1`) + '?valueInputOption=USER_ENTERED', 'PUT', { values });
      out.push({ ok: true, tab: title, payouts: payouts.length, waiting: info.waiting || 0 });
    } catch (e) {
      out.push({ ok: false, tab: quarter.label, error: e.message });
    }
  }
  return out;
}
