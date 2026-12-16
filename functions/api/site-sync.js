// GET /api/site-sync[?dry=1] → copy the books' payments and price changes on website orders to pctires.ca (functions/_site_sync.js).
// dry=1 lists what would change. The tabs rebuild runs the same thing on its own.
import { authenticateRequest, json, options } from '../_shared.js';
import { loadBooksData, buildJobs } from '../_jobs.js';
import { fiscalStart } from '../_books_tabs.js';
import { localDate } from '../_stripe.js';
import { mirrorPayments, mirrorPrices } from '../_site_sync.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const dry = new URL(request.url).searchParams.get('dry') === '1';
  const today = localDate(new Date().toISOString());
  try {
    const data = await loadBooksData(env, fiscalStart(today), today);
    data.today = today;
    const { jobs } = buildJobs(data);
    const payments = await mirrorPayments(env, jobs, dry);
    const prices = await mirrorPrices(env, dry);
    return json({ ok: true, dry, payments, prices });
  } catch (e) { return json({ error: e.message }, 500); }
}
