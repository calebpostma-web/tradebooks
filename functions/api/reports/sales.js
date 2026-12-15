// ════════════════════════════════════════════════════════════════════
// GET /api/reports/sales?from=YYYY-MM-DD&to=YYYY-MM-DD
//
// Sales log + breakdowns for the Reports page. Built fresh from the job
// records (website orders and invoices, Stripe, TDG, e-transfers) — the same
// data as the Sales tab, so the two always agree.
//
// Needs D1 bindings DB (tradebooks-db) and WEBSITE_DB (pctires-invoices,
// read-only) on the Pages project. Without WEBSITE_DB, walk-in invoices and
// cash / debit payments are missing and the response says so.
// ════════════════════════════════════════════════════════════════════

import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { buildStatementTabs } from '../../_statements.js';
import { moneyNoInvoice } from '../../_noinvoice.js';
import { nextInvoiceNumber } from '../../_invnum.js';
import { localDate } from '../../_stripe.js';
import { salesLog, groupRows, WEEKDAY_ORDER } from '../../_reports.js';

const YMD = /^\d{4}-\d{2}-\d{2}$/;
const TYPE_ORDER = ['Tire sale', 'Tire swap', 'Flat repair', 'Balance & rotation', 'Install', 'TPMS', 'Other service', 'Consulting', 'Other invoice', 'Unsorted'];

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);

  const url = new URL(request.url);
  const today = localDate(new Date().toISOString());
  const from = YMD.test(url.searchParams.get('from') || '') ? url.searchParams.get('from') : today.slice(0, 8) + '01';
  const to = YMD.test(url.searchParams.get('to') || '') ? url.searchParams.get('to') : today;
  if (from > to) return json({ error: '"from" is after "to"' }, 400);

  try {
    const data = await loadBooksData(env, from, to);
    data.today = today;
    const built = buildStatementTabs(data);
    const { jobs, etransfers } = built;
    // Money in the bank in this window, booked as a sale, with no invoice behind it
    let noInvoice = { items: [], hidden: [], total: 0 };
    try { noInvoice = moneyNoInvoice(data, built, from, to); } catch (e) { noInvoice.error = String(e.message || e); }
    const log = salesLog(jobs, from, to);

    // Customer e-transfers in this window that no sale explains (walk-ins before Nov 10,
    // contracting work, family money) — reported, not counted as sales.
    const loose = (etransfers || []).filter(r => r.kind === 'unmatched-in' && r.e.et_date >= from && r.e.et_date <= to);

    return json({
      from, to,
      websiteOk: !!data.websiteOk,
      sales: log,
      totals: groupRows(log, () => 'All')[0] || { jobs: 0, revenue: 0, hst: 0, total: 0, profit: 0, owing: 0, avg: 0, margin: 0 },
      byType: groupRows(log, r => r.type, TYPE_ORDER),
      byWeekday: groupRows(log, r => r.weekday, WEEKDAY_ORDER),
      byMonth: groupRows(log, r => r.date.slice(0, 7)).sort((a, b) => a.key.localeCompare(b.key)),
      noInvoice,
      nextNumber: await nextInvoiceNumber(env).catch(() => null),
      unmatchedEtransfers: {
        count: loose.length,
        total: Math.round(loose.reduce((s, r) => s + r.e.amount, 0) * 100) / 100,
        items: loose.map(r => ({ date: r.e.et_date, name: r.e.name, amount: r.e.amount, memo: r.e.memo || '' })),
      },
      notes: [
        'Profit = sale before HST − TDG tire cost (before HST) − Stripe fee. Shop supplies (Prema), rent, wages and other overhead are not taken off.',
        'Walk-in jobs are typed from the website invoice description; the website has numbered walk-ins since Nov 10, 2026. Earlier walk-ins show as Unsorted.',
        'Cash and debit sales are in the books only if they were entered on the website.',
      ],
    });
  } catch (e) {
    return json({ error: 'Report failed: ' + e.message }, 500);
  }
}
