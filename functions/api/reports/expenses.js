// GET /api/reports/expenses?from=YYYY-MM-DD&to=YYYY-MM-DD → every purchase in the period under the accountant's
// headings, for the Expenses page. Same rows as the Bank / Amex / Payables tabs and the HST report.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate, quarterOf } from '../../_stripe.js';
import { buildStatementTabs } from '../../_statements.js';
import { expensesReport } from '../../_expenses.js';

const YMD = /^\d{4}-\d{2}-\d{2}$/;
export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const url = new URL(request.url);
  const today = localDate(new Date().toISOString());
  const q = quarterOf(today);
  const from = YMD.test(url.searchParams.get('from') || '') ? url.searchParams.get('from') : q.start;
  const to = YMD.test(url.searchParams.get('to') || '') ? url.searchParams.get('to') : today;
  if (from > to) return json({ error: '"from" is after "to"' }, 400);
  try {
    const data = await loadBooksData(env, from, to);
    data.today = today;
    return json(expensesReport(buildStatementTabs(data), data, from, to));
  } catch (e) { return json({ error: 'Could not build the expenses: ' + e.message }, 500); }
}
