// ════════════════════════════════════════════════════════════════════
// Writes the generated tabs for each quarter asked for:
//   💳 Stripe Q…   payouts in the Bank-tab layout (phase 1)
//   🧾 Sales Q…    job records in the Sales Invoices layout (phase 2)
//   🛞 TDG Q…      TDG invoices and credits in the Amex layout (phase 3)
//   🔁 E-transfers Q…  BMO Interac e-Transfers, in and out (phase 4a)
//   🏦 Bank Q… / 🟦 Amex Q…  uploaded statements in Andrea's Bank and Amex layouts (phase 4b)
//   📌 AR & AP     who owes what today (_arap.js), one tab, rewritten each run
//   🧮 HST Q…      Andrea's HST Report from the Bank + Amex tabs (_hst.js)
//   📕 Payables Q…  payables journal + totals by the accountant's headings (_payables.js)
// One data load, one Google token and one metadata read per run.
// ════════════════════════════════════════════════════════════════════

import { mirrorPayments, mirrorPrices } from './_site_sync.js';
import { syncReceiptAsks } from './_receipt_asks.js';
import { quarterOf, localDate, stripeTabValues, openSheets, writeTab, STRIPE_TAB_OPTS } from './_stripe.js';
import { loadBooksData, buildJobs, jobsForQuarter, salesTabValues, tdgTabValues } from './_jobs.js';
import { etransferTabValues, ETRANSFER_TAB_OPTS } from './_etransfer.js';
import { bankRows, withPendingBmo, withPendingAmex, amexRows, statementTabValues, STATEMENT_TAB_OPTS, vendorChoiceLookup } from './_bank.js';
import { payablesRows, payablesTabValues, PAYABLES_TAB_OPTS } from './_payables.js';
import { arapFrom, arapTabValues, ARAP_TAB_OPTS } from './_arap.js';
import { hstReport, hstTabValues, salesJournalHst, HST_TAB_OPTS } from './_hst.js';
import { homeSummary, homeTabValues, HOME_TAB_OPTS } from './_home.js';
import { receiptReport, receiptsTabValues, RECEIPTS_TAB_OPTS } from './_receipts_report.js';
import { tidyBooksSheet } from './_tidy.js';

const TDG_TAB_OPTS = { cols: 40, money: [[2, 3], [9, 10], [19, 20]], widths: [[1, 260], [3, 130], [39, 360]] };
const SALES_TAB_OPTS = { cols: 23, money: [[5, 8], [10, 11], [15, 20]], widths: [[1, 200], [4, 190], [11, 170], [12, 190], [22, 420]] };

export async function writeBooksTabs(env, userId, dates) {
  const quarters = [];
  for (const d of (dates && dates.length ? dates : [undefined])) {
    const q = quarterOf(d || localDate(new Date().toISOString()));
    if (!quarters.some(x => x.label === q.label)) quarters.push(q);
  }
  const today = localDate(new Date().toISOString());
  const fyStart = fiscalStart(today);
  // From the start of the fiscal year at least, so the AR & AP tab sees every open sale
  const from = [fyStart, ...quarters.map(q => q.start)].sort()[0];
  const to = [today, ...quarters.map(q => q.end)].sort().slice(-1)[0];
  const data = await loadBooksData(env, from, to);
  const { jobs, hstByLine, tdg, etransfers, deposits } = buildJobs(data);
  // The pctires.ca reader shows what the books know was paid / changed (functions/_site_sync.js)
  try {
    const on = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'site_sync'").first();
    if (on && on.value === 'on') { await mirrorPayments(env, jobs); await mirrorPrices(env); }
  } catch (e) { console.warn('site sync', e.message); }
  // E-transfers the books put on an order by themselves: a question for Caleb / Andrea before any receipt goes out
  try { await syncReceiptAsks(env, jobs, today); } catch (e) { console.warn('receipt asks', e.message); }

  let sheets;
  try { sheets = await openSheets(env, userId); }
  catch (e) { return [{ ok: false, error: e.message }]; }

  const linesByPayout = new Map();
  for (const l of data.lines) {
    if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []);
    linesByPayout.get(l.payout_id).push(l);
  }
  const syncedAt = new Date().toISOString().slice(0, 19).replace('T', ' ');
  const choices = new Map((data.lineChoices || []).map(c => [c.line_id, c]));
  const sl = data.statementLines || [];
  const vendorChoice = vendorChoiceLookup(choices);
  const marks = new Map((data.lineReceipts || []).map(m => [m.line_id, m]));   // "I have the receipt" ticks show in the Receipt column
  const bRows = bankRows(withPendingBmo(sl, data), { payouts: data.payouts, linesByPayout, hstByLine, etransferRows: etransfers || [], deposits: deposits || new Map(), choices, vendorChoice, receipts: data.receipts || [], marks });
  const aRows = amexRows(withPendingAmex(sl, data), { tdgDocs: data.tdgDocs || [], tdgDeposits: data.tdgDeposits || [], choices, vendorChoice, receipts: data.receipts || [], marks });
  const out = [];
  try {
    data.today = today;
    const x = arapFrom(data, fyStart, today);
    await writeTab(sheets, '📌 AR & AP', arapTabValues(x, syncedAt), ARAP_TAB_OPTS);
    out.push({ ok: true, arap: { ar: x.arTotal, ap: x.apTotal, customers: x.ar.customers.length } });
  } catch (e) { out.push({ ok: false, arap: e.message }); }
  // 💬 Questions: what was asked in the app's Ask box, newest first (to see what to build next)
  try {
    const qs = (await env.DB.prepare('SELECT asked_at, question, answer, error FROM ask_log ORDER BY id DESC LIMIT 200').all()).results || [];
    if (qs.length) {
      const flag = a => !a.answer ? 'No answer: ' + (a.error || '') : /\b(isn'?t in|not in the (data|books)|can'?t (tell|see|find)|don'?t (have|see)|no record|missing)\b/i.test(a.answer) ? 'Books were missing something' : '';
      await writeTab(sheets, '💬 Questions', [
        ['Questions asked in the app', `Newest first. "Books were missing something" = the answer said the data wasn't there: those are what to build next. Updated ${syncedAt}.`],
        [],
        ['Asked (UTC)', 'Question', 'Answer', 'Flag'],
        // typed text is never read as a formula
        ...qs.map(a => [a.asked_at, a.question, String(a.answer || '').slice(0, 2000), flag(a)].map(x => /^[=+\-@]/.test(String(x)) ? "'" + x : x)),
      ], { cols: 4, money: [], widths: [[0, 150], [1, 360], [2, 620], [3, 220]] });
    }
  } catch (e) { /* ask_log not there yet */ }
  let homeBills = [], homeRate = 0.2;
  try {
    homeBills = (await env.DB.prepare('SELECT * FROM home_bills WHERE bill_date >= ?1').bind(from).all()).results || [];
    const hr = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'home_office_rate'").first();
    if (hr) homeRate = +hr.value;
  } catch (e) { /* home office tables not migrated yet */ }
  for (const q of quarters) {
    try {
      const home = homeSummary(homeBills, homeRate, q.start, q.end);
      if (home.rows.length) await writeTab(sheets, '🏠 Home Office ' + q.label, homeTabValues(q, home, syncedAt), HOME_TAB_OPTS);
      const payouts = data.payouts.filter(p => p.arrival_date >= q.start && p.arrival_date <= q.end);
      const waiting = payouts.filter(p => !p.lines_synced).length;
      await writeTab(sheets, '💳 Stripe ' + q.label,
        stripeTabValues(q, payouts, linesByPayout, syncedAt, waiting, hstByLine), STRIPE_TAB_OPTS);
      const qJobs = jobsForQuarter(jobs, q);
      await writeTab(sheets, '🧾 Sales ' + q.label, salesTabValues(q, qJobs, data.websiteOk), SALES_TAB_OPTS);
      await writeTab(sheets, '🛞 TDG ' + q.label, tdgTabValues(q, tdg, jobs), TDG_TAB_OPTS);
      const qEt = etransfers.filter(r => r.e.et_date >= q.start && r.e.et_date <= q.end);
      if (qEt.length) await writeTab(sheets, '🔁 E-transfers ' + q.label, etransferTabValues(q, etransfers, syncedAt), ETRANSFER_TAB_OPTS);
      const inQ = r => r.date >= q.start && r.date <= q.end;
      const qb = bRows.filter(inQ), qa = aRows.filter(inQ);
      if (qb.length) await writeTab(sheets, '🏦 Bank ' + q.label, statementTabValues('bank', q, bRows, data.statements || [], syncedAt), STATEMENT_TAB_OPTS);
      if (qa.length) await writeTab(sheets, '🟦 Amex ' + q.label, statementTabValues('amex', q, aRows, data.statements || [], syncedAt), STATEMENT_TAB_OPTS);
      const pay = payablesRows(bRows, aRows, data.tdgDocs || [], data.statements || [], q.start, q.end);
      if (pay.length) await writeTab(sheets, '📕 Payables ' + q.label, payablesTabValues(q, pay, syncedAt), PAYABLES_TAB_OPTS);
      // 📎 Receipts: every purchase of the quarter against the receipts on file, and the ones with none (Caleb, Dec 17)
      let rcpt = null;
      if (qb.length || qa.length) {
        rcpt = receiptReport(bRows, aRows, q.start, q.end);
        if (rcpt.total.purchases) await writeTab(sheets, '📎 Receipts ' + q.label, receiptsTabValues(q, rcpt, syncedAt), RECEIPTS_TAB_OPTS);
      }
      let hst = null;
      if (qb.length || qa.length) {
        hst = hstReport(q, bRows, aRows, data.statements || [], today, {
          jobs, salesHst: salesJournalHst(jobs, q),
          expensesBefore: Math.round(pay.filter(r => r.expense).reduce((t, r) => t + r.before, 0) * 100) / 100 });
        await writeTab(sheets, '🧮 HST ' + q.label, hstTabValues(hst, syncedAt), HST_TAB_OPTS);
      }
      out.push({ ok: true, quarter: q.label, payouts: payouts.length, waiting, sales: qJobs.length, tdgDocs: tdg.docs.filter(x => x.doc_date >= q.start && x.doc_date <= q.end).length,
        etransfers: qEt.length, etMatched: qEt.filter(r => r.kind === 'sale').length,
        bankLines: qb.filter(r => r.lineId && r.cells[0]).length, bankToPick: qb.filter(r => r.pick).length,
        amexLines: qa.length, amexToPick: qa.filter(r => r.pick).length, payables: pay.length, receipts: rcpt ? { purchases: rcpt.total.purchases, missing: rcpt.total.missing } : null, hst: hst ? { net: hst.net, complete: hst.complete } : null });
    } catch (e) {
      out.push({ ok: false, quarter: q.label, error: e.message });
    }
  }
  // 📖 Start here first, the few tabs to read next to it, the workings hidden (Andrea, Dec 7)
  try {
    // only when this run built the current quarter, so the to-do counts are right
    const cur = out.find(o => o.ok && o.quarter === quarterOf(today).label);
    if (cur) out.push({ ok: true, tidy: await tidyBooksSheet(sheets, today, { syncedAt, ...cur }) });
  } catch (e) { out.push({ ok: false, tidy: e.message }); }
  return out;
}

/** Apr 1 that starts the fiscal year containing ymd (year ends March 31). */
export function fiscalStart(ymd) {
  const y = +ymd.slice(0, 4), m = +ymd.slice(5, 7);
  return `${m >= 4 ? y : y - 1}-04-01`;
}
