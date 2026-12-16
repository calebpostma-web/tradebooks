// GET /api/reports/hst?date=YYYY-MM-DD → the HST report for the fiscal quarter containing date (default today).
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate, quarterOf } from '../../_stripe.js';
import { buildStatementTabs } from '../../_statements.js';
import { hstReport, salesJournalHst } from '../../_hst.js';
import { payablesRows } from '../../_payables.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  const d = new URL(request.url).searchParams.get('date');
  const q = quarterOf(/^\d{4}-\d{2}-\d{2}$/.test(d || '') ? d : today);
  try {
    const data = await loadBooksData(env, q.start, q.end);
    data.today = today;
    const t = buildStatementTabs(data);
    const pay = payablesRows(t.bank, t.amex, data.tdgDocs || [], data.statements || [], q.start, q.end);
    const x = hstReport(q, t.bank, t.amex, data.statements || [], today, {
      jobs: t.jobs, salesHst: salesJournalHst(t.jobs, q), expensesBefore: Math.round(pay.filter(r => r.expense).reduce((s, r) => s + r.before, 0) * 100) / 100 });
    return json(x);
  } catch (e) { return json({ error: 'Could not build the HST report: ' + e.message }, 500); }
}
