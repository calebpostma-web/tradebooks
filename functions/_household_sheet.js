// ════════════════════════════════════════════════════════════════════
// The household's own Google Sheet ("Postma Household Books"), separate from
// the company's books sheet. Created the first time it's needed; its id is in
// app_settings.household_sheet_id. Written by the order-intake Worker
// (GET /household-sync), which the household routes ping after every change.
// ════════════════════════════════════════════════════════════════════
import { getGoogleAccessToken } from './_google.js';
import { writeTab } from './_stripe.js';
import { loadHousehold, spendingSummary, taxSummary, homeBillsFrom, syncHomeBills, HH_GROUPS } from './_household.js';

const WORKER = 'https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/household-sync';
const SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets';
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** After any household change: home office bills follow the statements, then the sheet is rewritten. */
export function refreshHousehold(env, ctx) {
  const p = (async () => {
    try { const h = await loadHousehold(env, '2000-01-01', '2100-12-31'); await syncHomeBills(env, h.rows); } catch (e) { console.error('home bills sync', e.message); }
    try { await fetch(WORKER + '?t=' + Date.now()); } catch (e) { /* the Worker retries on the next change */ }
  })();
  if (ctx && ctx.waitUntil) ctx.waitUntil(p);
  return p;
}

async function openHouseholdSheet(env, userId) {
  const tok = await getGoogleAccessToken(env, userId);
  if (!tok.ok) throw new Error(tok.error);
  const auth = { Authorization: 'Bearer ' + tok.accessToken, 'Content-Type': 'application/json' };
  let id = ((await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'household_sheet_id'").first()) || {}).value;
  if (!id) {
    const r = await fetch(SHEETS, { method: 'POST', headers: auth, body: JSON.stringify({ properties: { title: 'Postma Household Books' }, sheets: [{ properties: { title: '📖 Start here' } }] }) });
    const d = await r.json();
    if (d.error) throw new Error('Could not create the household sheet: ' + d.error.message);
    id = d.spreadsheetId;
    await env.DB.prepare("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('household_sheet_id', ?1)").bind(id).run();
  }
  const api = async (path, method, body) => {
    const r = await fetch(`${SHEETS}/${id}${path}`, { method: method || 'GET', headers: auth, body: body ? JSON.stringify(body) : undefined });
    const d = await r.json().catch(() => ({}));
    if (d.error) throw new Error('Sheets: ' + d.error.message);
    return d;
  };
  const meta = await api('?fields=' + encodeURIComponent('sheets(properties(sheetId,title))'));
  return { id, api, tabs: (meta.sheets || []).map(s => s.properties) };
}

const money = n => (n ? Math.round(n * 100) / 100 : '');

export async function writeHouseholdSheet(env, userId, year) {
  const y = year || +new Date().toISOString().slice(0, 4);
  // Home office bills follow every household statement (all years), then the year's tabs
  let home = null;
  try { home = await syncHomeBills(env, (await loadHousehold(env, '2000-01-01', '2100-12-31')).rows); } catch (e) { home = { ok: false, error: e.message }; }
  const h = await loadHousehold(env, `${y}-01-01`, `${y}-12-31`);
  if (!h.rows.length && !h.statements.length) return { ok: true, skipped: 'no household statements yet' };
  const sheets = await openHouseholdSheet(env, userId);
  const at = new Date().toISOString().slice(0, 16).replace('T', ' ') + ' UTC';
  const T = { lines: `💵 Lines ${y}`, spend: `📊 Spending ${y}`, tax: `🧾 Tax ${y}`, co: `🔁 Company ${y}`, home: `🏠 Home office ${y}` };

  // Lines
  const lv = [[`Household lines ${y}`, `Every line from the personal statements uploaded in the app (Household page). + money in, − money out. Picks are made in the app. Updated ${at}.`], [],
    ['Date', 'Account', 'Description', 'Amount', 'Category', 'Group', 'Whose', 'How it was placed', 'Note']];
  for (const r of h.rows) lv.push([r.date, r.accountLabel, "'" + r.desc, r.amount, r.cat ? r.catLabel : '❓ to pick', r.group ? HH_GROUPS[r.group] : '', r.person,
    { picked: 'picked', vendor: 'always for this vendor', company: 'matched to the company books', rule: 'rule' }[r.how] || '', r.note || '']);
  await writeTab(sheets, T.lines, lv, { cols: 9, money: [[3, 4]], widths: [[1, 170], [2, 360], [4, 230], [8, 360]] });

  // Spending by month
  const s = spendingSummary(h.rows, y);
  const sv = [[`Where the money went ${y}`, `By category and month. Moving our own money (card payments, transfers) and investments in / out left out (see the Tax tab). Updated ${at}.`], [],
    ['Category', 'Group', ...MON, 'Total']];
  for (const c of s.cats) sv.push([c.label, HH_GROUPS[c.group] || '', ...c.months.map(money), c.total]);
  sv.push([]); sv.push(['Money in', '', ...new Array(12).fill(''), s.inTotal]); sv.push(['Money out', '', ...new Array(12).fill(''), -s.outTotal]);
  await writeTab(sheets, T.spend, sv, { cols: 15, money: [[2, 15]], widths: [[0, 260], [1, 170]] });

  // Tax items
  const t = taxSummary(h.rows, y);
  const tv = [[`Personal tax items ${y}`, `From the statements: a starting list for the T1s, not the slips themselves. Updated ${at}.`], [],
    ['Item', 'Whose', 'Amount', 'What is needed']];
  for (const g of t) tv.push([g.label, g.person, g.total, g.note]);
  tv.push([]); tv.push(['Detail']); tv.push(['Date', 'Item', 'Amount', 'Description']);
  for (const g of t) for (const r of g.lines) tv.push([r.date, g.label, g.cat === 'capReturn' ? r.amount : -r.amount, "'" + r.desc]);
  await writeTab(sheets, T.tax, tv, { cols: 4, money: [[2, 3]], widths: [[0, 280], [1, 120], [3, 520]] });

  // Company ↔ household
  const cv = [[`Company ↔ household ${y}`, `The same money seen from both sides (company books and household statements). Unmatched lines are what the accountant will ask about. Updated ${at}.`], [],
    ['Household date', 'Amount (household)', 'Household line', 'Company date', 'Company line', 'What it is']];
  const catLabel = k => ({ payFromCo: 'Pay from the company', coRepaid: 'Company paid us back', toCo: 'Money put into the company' })[k] || k;
  for (const p of h.links.pairs) cv.push([p.hh.line_date, p.hh.amount, "'" + p.hh.description, p.biz.date, "'" + p.biz.desc, catLabel(p.cat)]);
  cv.push([]); cv.push(['Only in the company books (no household line found yet)']);
  for (const b of h.links.onlyCompany) cv.push(['', '', '', b.date, "'" + b.desc + ` (${b.amount})`, 'Upload the household statement for this date, or check where it went']);
  cv.push([]); cv.push(['Only on a household statement (names the company, nothing matching in the company books)']);
  for (const x of h.links.onlyHousehold) cv.push([x.date, x.amount, "'" + x.desc, '', '', 'Check: company books may be missing this']);
  await writeTab(sheets, T.co, cv, { cols: 6, money: [[1, 2]], widths: [[2, 340], [4, 340], [5, 320]] });

  // Home office bills found
  const hb = homeBillsFrom(h.rows);
  const hv = [[`Home office bills found ${y}`, `Household bills the company claims for home office (20%). These go straight into the company's Home Office tab. Updated ${at}.`], [],
    ['Date', 'Bill', 'Total', 'HST (est.)', 'Note']];
  for (const b of hb) hv.push([b.bill_date, b.kind, b.total, b.hst || '', b.note]);
  const mort = h.rows.filter(r => r.cat === 'mortgage');
  if (mort.length) { hv.push([]); hv.push(['Mortgage payments: only the INTEREST part counts. It comes from the mortgage statement, not the bank line.']); for (const r of mort) hv.push([r.date, 'Mortgage payment', -r.amount, '', r.accountLabel]); }
  await writeTab(sheets, T.home, hv, { cols: 5, money: [[2, 4]], widths: [[1, 170], [4, 380]] });

  // Start here (first)
  const picks = h.rows.filter(r => r.pick).length;
  const gid = title => (sheets.tabs.find(x => x.title === title) || {}).sheetId;
  const link = (title, text) => `=HYPERLINK("#gid=${gid(title)}","${text}")`;
  const accounts = h.accounts.map(a => `${a.label || a.account}${a.owner ? ' (' + a.owner + ')' : ''}`).join(', ') || 'none yet';
  const cover = (h.statements || []).length ? (() => { const by = {}; for (const st of h.statements) (by[st.account] = by[st.account] || []).push(st.period_end); return Object.entries(by).map(([a, e]) => `${a}: to ${e.sort().slice(-1)[0]}`).join('; '); })() : '';
  const startV = [['Postma Household Books', 'The family\'s personal accounts. 100% separate from the company books (Postma Contracting Inc).'], [],
    ['What', 'Where'],
    ['Every line', link(T.lines, T.lines)], ['Where the money went', link(T.spend, T.spend)], ['Personal tax items', link(T.tax, T.tax)],
    ['Money between the company and us', link(T.co, T.co)], ['Home office bills found', link(T.home, T.home)], [],
    ['Lines still to pick', picks ? `${picks} — pick them in the app: aibookkeeper.ca → 🏡 Household` : 'None'],
    ['Accounts', accounts], ['Statements up to', cover], ['Updated', at]];
  await writeTab(sheets, '📖 Start here', startV, { cols: 2, widths: [[0, 260], [1, 560]] });
  // Order: Start here first; drop Google's empty "Sheet1"
  const order = ['📖 Start here', T.lines, T.spend, T.tax, T.co, T.home];
  const reqs = order.map((title, i) => gid(title) != null ? { updateSheetProperties: { properties: { sheetId: gid(title), index: i }, fields: 'index' } } : null).filter(Boolean);
  const blank = sheets.tabs.find(x => /^Sheet1$/.test(x.title));
  if (blank) reqs.push({ deleteSheet: { sheetId: blank.sheetId } });
  if (reqs.length) await sheets.api(':batchUpdate', 'POST', { requests: reqs });
  return { ok: true, sheet: sheets.id, year: y, lines: h.rows.length, picks, home };
}
