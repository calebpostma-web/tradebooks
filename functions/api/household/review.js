// GET /api/household/review?year=YYYY  — everything the Household page shows for one calendar year
// POST /api/household/review {account, label, owner} — name an account and say whose it is
import { authenticateRequest, json, options } from '../../_shared.js';
import { HH_CATS, HH_GROUPS, loadHousehold, spendingSummary, taxSummary, homeBillsFrom } from '../../_household.js';
import { refreshHousehold } from '../../_household_sheet.js';

export const onRequestOptions = () => options();

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const url = new URL(request.url);
  const year = /^\d{4}$/.test(url.searchParams.get('year') || '') ? +url.searchParams.get('year') : new Date().getFullYear();
  try {
    const h = await loadHousehold(env, `${year}-01-01`, `${year}-12-31`);
    let sheetId = null;
    try { sheetId = ((await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'household_sheet_id'").first()) || {}).value || null; } catch (e) {}
    return json({
      year, sheetUrl: sheetId ? `https://docs.google.com/spreadsheets/d/${sheetId}/edit` : null,
      cats: Object.entries(HH_CATS).map(([key, [label, group]]) => ({ key, label, group })), groups: HH_GROUPS,
      accounts: h.accounts, statements: h.statements,
      rows: h.rows, picks: h.rows.filter(r => r.pick).length,
      spending: spendingSummary(h.rows, year), tax: taxSummary(h.rows, year), home: homeBillsFrom(h.rows),
      company: { pairs: h.links.pairs.map(p => ({ date: p.hh.line_date, amount: p.hh.amount, household: p.hh.description, company: p.biz.desc, companyDate: p.biz.date, cat: p.cat })),
        onlyCompany: h.links.onlyCompany, onlyHousehold: h.links.onlyHousehold },
    });
  } catch (e) { return json({ error: 'Could not load the household books: ' + e.message }, 500); }
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b; try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (!b.account) return json({ error: 'account is needed' }, 400);
  const owner = ['Caleb', 'Andrea', 'Joint'].includes(b.owner) ? b.owner : null;
  await env.DB.prepare('UPDATE hh_accounts SET label = COALESCE(?2, label), owner = ?3 WHERE account = ?1')
    .bind(String(b.account), b.label ? String(b.label).slice(0, 60) : null, owner).run();
  refreshHousehold(env, { waitUntil });
  return json({ ok: true });
}
