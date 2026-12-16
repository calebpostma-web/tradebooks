// GET /api/reports/t2[?date=YYYY-MM-DD] → this fiscal year's (Apr 1 – Mar 31) revenue and expenses so far, from the
// same Bank / Amex rows as the HST report, grouped onto the lines of the app's T2 form (CRA Tax Filing → T2).
// Amounts are before HST (her columns already are). Cash basis, so it is an estimate until year-end adjustments.
import { authenticateRequest, json, options } from '../../_shared.js';
import { loadBooksData } from '../../_jobs.js';
import { localDate } from '../../_stripe.js';
import { buildStatementTabs } from '../../_statements.js';
import { BANK_HEADER, AMEX_HEADER } from '../../_bank.js';
import { ccaForYear } from '../../_cca.js';

export const onRequestOptions = () => options();
const r2 = n => Math.round(n * 100) / 100;

// column index on each tab → T2 form line (see app/index.html #cra-panel-t2). Columns not listed are HST, card
// payments, owner money and CRA payments: not income or expenses.
const BANK = { 5: '8000', 6: '8090', 7: '8000', 8: '8230', 12: '8710', 13: '8520', 14: '9060', 16: '9040', 17: 'other', 18: 'other',
  19: '8760', 20: '9281', 21: '8690', 22: '9281', 23: '8710', 24: '8960', 25: '8810', 26: '9180', 27: '9220', 28: '9936', 29: '8200',
  30: '9040', 31: '9270', 33: '9040', 34: '9270' };
const AMEX = { 5: '8000', 6: '8090', 7: '8230', 11: 'other', 12: '8760', 13: '9281', 14: '8690', 15: '9281', 16: '8710', 17: '8960',
  18: '8810', 19: '8518', 20: '9180', 21: '9220', 22: '9040', 23: '9936', 24: '9040', 25: '9040', 26: '8518', 27: '8518', 28: '9270',
  29: '9040', 30: '8520', 31: '8200', 32: '8520', 33: 'other', 34: '9270', 35: 'other', 37: '8200' };
const REVENUE = new Set(['8000', '8090', '8230']);

export async function onRequestGet({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  const today = localDate(new Date().toISOString());
  const d = new URL(request.url).searchParams.get('date');
  const ref = /^\d{4}-\d{2}-\d{2}$/.test(d || '') ? d : today;
  const y = +ref.slice(0, 4), m = +ref.slice(5, 7);
  const start = `${m >= 4 ? y : y - 1}-04-01`, end = `${m >= 4 ? y + 1 : y}-03-31`;
  const until = end < today ? end : today;
  try {
    const data = await loadBooksData(env, start, end);
    data.today = today;
    const t = buildStatementTabs(data);
    const lines = {}, detail = {};
    const add = (rows, map, header, layout) => {
      for (const r of rows) {
        if (!r.date || r.date < start || r.date > end) continue;
        for (const [c, line] of Object.entries(map)) {
          let v = +r.cells[+c] || 0;
          if (!v) continue;
          // Bank expense columns are positive for money out; Amex columns positive for a charge. Revenue on the Amex
          // tab (refunds of sales) is negative there already.
          lines[line] = r2((lines[line] || 0) + v);
          const k = `${line}|${header[+c] || c}`;
          detail[k] = r2((detail[k] || 0) + v);
        }
      }
    };
    // Fixed assets (migration 0028): their purchase lines come out of the expenses; CCA goes in (line 8670)
    let assets = [];
    try { assets = (await env.DB.prepare('SELECT * FROM fixed_assets').all()).results || []; } catch (e) { /* not migrated */ }
    const assetLines = new Set(assets.map(a => a.line_id).filter(Boolean));
    const isAsset = r => assetLines.has(r.lineId);
    add(t.bank.filter(r => !isAsset(r)), BANK, BANK_HEADER, 'bank');
    add(t.amex.filter(r => !isAsset(r)), AMEX, AMEX_HEADER, 'amex');
    const cca = ccaForYear(assets, +start.slice(0, 4));
    if (cca.cca) { lines['8670'] = cca.cca; detail['8670|Capital cost allowance (Fixed assets)'] = cca.cca; }
    const revenue = r2([...REVENUE].reduce((s, k) => s + (lines[k] || 0), 0));
    const expenses = r2(Object.entries(lines).filter(([k]) => !REVENUE.has(k)).reduce((s, [k, v]) => s + (k === '8960' ? v / 2 : v), 0));
    const months = (data.statements || []).reduce((a, s) => { (a[s.account] = a[s.account] || []).push(s.period_end); return a; }, {});
    return json({ start, end, until, lines, cca, revenue, expenses, net: r2(revenue - expenses), picks: [...t.bank, ...t.amex].filter(r => r.pick && r.date >= start && r.date <= end).length,
      lastStatement: { BMO: (months.BMO || []).sort().slice(-1)[0] || null, AMEX: (months.AMEX || []).sort().slice(-1)[0] || null },
      detail: Object.entries(detail).map(([k, v]) => ({ line: k.split('|')[0], column: k.split('|')[1], amount: v })).sort((a, b) => a.line.localeCompare(b.line)) });
  } catch (e) { return json({ error: 'Could not build the T2 numbers: ' + e.message }, 500); }
}
