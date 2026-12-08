// GET /api/reports/arap → who owes PC Tires money, and what PC Tires owes, today (functions/_arap.js).
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate } from '../../_stripe.js';
import { arapFrom } from '../../_arap.js';
import { fiscalStart } from '../../_books_tabs.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  const from = fiscalStart(today);
  try {
    const data = await loadBooksData(env, from, today);
    data.today = today;
    return json({ websiteOk: data.websiteOk !== false, ...arapFrom(data, from, today) });
  } catch (e) { return json({ error: 'Could not load the books: ' + e.message }, 500); }
}
