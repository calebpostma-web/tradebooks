// Shared by the statements routes.
import { loadBooksData, buildJobs } from './_jobs.js';
import { bankRows, withPendingBmo, amexRows, vendorChoiceLookup, vendorKey, CATS } from './_bank.js';
import { localDate } from './_stripe.js';
import { HEADING, NOT_EXPENSE } from './_payables.js';

export const WORKER_SYNC = 'https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync';

/** Ask the order-intake Worker to rebuild the quarterly tabs (it throttles itself to once a minute). */
export function rebuildTabs(ctx, date) {
  const url = WORKER_SYNC + (date ? '?quarter=' + date : '');
  const p = fetch(url).catch(() => null);
  if (ctx && ctx.waitUntil) ctx.waitUntil(p);
  return p;
}

/** "Always for this vendor" key: the person for e-transfers; none for deposits and payouts (each one is different). */
function keyFor(desc, name) {
  if (/E-?TRANSFER/i.test(desc)) {
    const who = String(name).replace(/^E-transfer\s+(from|to)\s+/i, '').replace(/\(.*$/, '').replace(/PCT-\S+|#\d+/g, '').trim();
    return /^E-transfer/i.test(who) ? '' : vendorKey(who);
  }
  if (/DEPOSIT|STRIPE|PAYMENT RECEIVED/i.test(desc)) return '';
  return vendorKey(desc);
}

/** Bank + Amex rows exactly as the tabs show them, for [from, to]. */
export async function statementRows(env, from, to) {
  const data = await loadBooksData(env, from, to);
  data.today = localDate(new Date().toISOString());
  return statementRowsFrom(data, from, to);
}

/** Bank and Amex tab rows (all statement lines) + the job records, from loaded books data. */
export function buildStatementTabs(data) {
  const built = buildJobs(data);
  const { hstByLine, etransfers, deposits } = built;
  const linesByPayout = new Map();
  for (const l of data.lines) { if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []); linesByPayout.get(l.payout_id).push(l); }
  const choices = new Map((data.lineChoices || []).map(c => [c.line_id, c]));
  const marks = new Map((data.lineReceipts || []).map(m => [m.line_id, m]));
  const vendorChoice = vendorChoiceLookup(choices);
  const sl = data.statementLines || [];
  const bank = bankRows(withPendingBmo(sl, data), { payouts: data.payouts, linesByPayout, hstByLine, etransferRows: etransfers || [], deposits, choices, vendorChoice, receipts: data.receipts || [], marks });
  const amex = amexRows(sl.filter(l => l.account === 'AMEX'), { tdgDocs: data.tdgDocs || [], choices, vendorChoice, receipts: data.receipts || [], marks });
  return { ...built, bank, amex };
}

export function statementRowsFrom(data, from, to) {
  const { hstByLine, etransfers, deposits } = buildJobs(data);
  const linesByPayout = new Map();
  for (const l of data.lines) { if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []); linesByPayout.get(l.payout_id).push(l); }
  const choices = new Map((data.lineChoices || []).map(c => [c.line_id, c]));
  const marks = new Map((data.lineReceipts || []).map(m => [m.line_id, m]));
  const vendorChoice = vendorChoiceLookup(choices);
  const sl = (data.statementLines || []);
  const bank = bankRows(withPendingBmo(sl, data), { payouts: data.payouts, linesByPayout, hstByLine, etransferRows: etransfers || [], deposits, choices, vendorChoice, receipts: data.receipts || [], marks });
  const amex = amexRows(sl.filter(l => l.account === 'AMEX'), { tdgDocs: data.tdgDocs || [], choices, vendorChoice, receipts: data.receipts || [], marks });
  const byId = new Map(sl.map(l => [l.id, l]));
  const shape = (r, account) => {
    const src = byId.get(r.lineId) || {};
    return {
      lineId: r.lineId, account, date: r.date, name: r.cells[1], total: r.cells[2], card: r.card || null,
      description: src.description || '', vendorKey: keyFor(src.description || '', r.cells[1] || ''),
      category: r.cat && r.cat !== 'hstSalesSplit' ? r.cat : (r.cat === 'hstSalesSplit' ? (r.revCat || 'tireSales') : null),
      pick: !!r.pick, chosen: !!r.chosen, note: r.note || '', receipt: !!r.cells[3], receiptMark: r.marked || null,
    };
  };
  const inRange = r => r.lineId && r.date >= from && r.date <= to && r.cells[0];
  return {
    statements: (data.statements || []).filter(s => s.period_end >= from && s.period_start <= to),
    lines: [...bank.filter(inRange).map(r => shape(r, 'BMO')), ...amex.filter(inRange).map(r => shape(r, 'AMEX'))],
    categories: Object.entries(CATS).filter(([k]) => !['hstSales', 'hstPaid'].includes(k)).map(([k, v]) => ({ key: k, label: v[0], bank: v[1] != null, amex: v[2] != null,
      heading: ['tireSales', 'consulting', 'lawn', 'keepChange'].includes(k) ? 'Sales (money in)' : HEADING[k] === null ? 'Not an expense' : (HEADING[k] || 'Other') })),
  };
}
