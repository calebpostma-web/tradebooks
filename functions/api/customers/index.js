// GET /api/customers → the customer file: one card per customer from the sale records (a view, never stored),
// plus installs booked from today on. Read-only; nothing is sent to anyone.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData, buildJobs } from '../../_jobs.js';
import { localDate } from '../../_stripe.js';
import { customersFrom } from '../../_customers.js';
import { loadVinScans, loadVehicleLinks, matchVehicles } from '../../_vehicles.js';

export const onRequestOptions = () => options();
const BOOKS_FROM = '2026-04-01';   // the first day the books hold

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  // two years of history is plenty for a tire shop, and keeps the build inside the host's limits
  const twoYears = `${+today.slice(0, 4) - 2}${today.slice(4)}`;
  const from = twoYears > BOOKS_FROM ? twoYears : BOOKS_FROM;
  try {
    const data = await loadBooksData(env, from, today);
    data.today = today;
    const { jobs } = buildJobs(data);   // same sale records as the AR list
    const mine = jobs.filter(j => j.date >= from);
    // Vehicles: the VIN photos from the bay, put on the sale they belong to
    const [scans, links] = await Promise.all([loadVinScans(env, from), loadVehicleLinks(env)]);
    const veh = scans.length ? matchVehicles(mine, scans, links) : null;
    return json({ from, today, websiteOk: !!data.websiteOk, scans: scans.length, ...customersFrom(mine, today, veh) });
  } catch (e) { return json({ error: 'Could not build the customer list: ' + e.message }, 500); }
}
