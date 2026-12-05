// ════════════════════════════════════════════════════════════════════
// Writes the generated tabs for each quarter asked for:
//   💳 Stripe Q…   payouts in the Bank-tab layout (phase 1)
//   🧾 Sales Q…    job records in the Sales Invoices layout (phase 2)
//   🛞 TDG Q…      TDG invoices and credits in the Amex layout (phase 3)
//   🔁 E-transfers Q…  BMO Interac e-Transfers, in and out (phase 4a)
// One data load, one Google token and one metadata read per run.
// ════════════════════════════════════════════════════════════════════

import { quarterOf, localDate, stripeTabValues, openSheets, writeTab, STRIPE_TAB_OPTS } from './_stripe.js';
import { loadBooksData, buildJobs, jobsForQuarter, salesTabValues, tdgTabValues } from './_jobs.js';
import { etransferTabValues, ETRANSFER_TAB_OPTS } from './_etransfer.js';

const TDG_TAB_OPTS = { cols: 40, money: [[2, 3], [9, 10], [19, 20]], widths: [[1, 260], [3, 130], [39, 360]] };
const SALES_TAB_OPTS = { cols: 23, money: [[5, 8], [10, 11], [15, 20]], widths: [[1, 200], [4, 190], [11, 170], [12, 190], [22, 420]] };

export async function writeBooksTabs(env, userId, dates) {
  const quarters = [];
  for (const d of (dates && dates.length ? dates : [undefined])) {
    const q = quarterOf(d || localDate(new Date().toISOString()));
    if (!quarters.some(x => x.label === q.label)) quarters.push(q);
  }
  const from = quarters.map(q => q.start).sort()[0];
  const to = quarters.map(q => q.end).sort().slice(-1)[0];
  const data = await loadBooksData(env, from, to);
  const { jobs, hstByLine, tdg, etransfers } = buildJobs(data);

  let sheets;
  try { sheets = await openSheets(env, userId); }
  catch (e) { return [{ ok: false, error: e.message }]; }

  const linesByPayout = new Map();
  for (const l of data.lines) {
    if (!linesByPayout.has(l.payout_id)) linesByPayout.set(l.payout_id, []);
    linesByPayout.get(l.payout_id).push(l);
  }
  const syncedAt = new Date().toISOString().slice(0, 19).replace('T', ' ');
  const out = [];
  for (const q of quarters) {
    try {
      const payouts = data.payouts.filter(p => p.arrival_date >= q.start && p.arrival_date <= q.end);
      const waiting = payouts.filter(p => !p.lines_synced).length;
      await writeTab(sheets, '💳 Stripe ' + q.label,
        stripeTabValues(q, payouts, linesByPayout, syncedAt, waiting, hstByLine), STRIPE_TAB_OPTS);
      const qJobs = jobsForQuarter(jobs, q);
      await writeTab(sheets, '🧾 Sales ' + q.label, salesTabValues(q, qJobs, data.websiteOk), SALES_TAB_OPTS);
      await writeTab(sheets, '🛞 TDG ' + q.label, tdgTabValues(q, tdg, jobs), TDG_TAB_OPTS);
      const qEt = etransfers.filter(r => r.e.et_date >= q.start && r.e.et_date <= q.end);
      if (qEt.length) await writeTab(sheets, '🔁 E-transfers ' + q.label, etransferTabValues(q, etransfers, syncedAt), ETRANSFER_TAB_OPTS);
      out.push({ ok: true, quarter: q.label, payouts: payouts.length, waiting, sales: qJobs.length, tdgDocs: tdg.docs.filter(x => x.doc_date >= q.start && x.doc_date <= q.end).length,
        etransfers: qEt.length, etMatched: qEt.filter(r => r.kind === 'sale').length });
    } catch (e) {
      out.push({ ok: false, quarter: q.label, error: e.message });
    }
  }
  return out;
}
