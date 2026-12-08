// ════════════════════════════════════════════════════════════════════
// POST /api/household/upload — a PERSONAL statement into the household books
// Body: { filename, statement: { account: 'BMO'|'AMEX'|…, accountNo, periodStart, periodEnd, checks, lines } }
// Same checks as the business upload (it must add up), then saved to hh_* only.
// Refuses a statement that is already in the business books (and the business
// upload refuses one that is here): the two never share a statement.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../../_shared.js';
import { refreshHousehold } from '../../_household_sheet.js';

const r2 = n => Math.round(n * 100) / 100;
const YMD = /^\d{4}-\d{2}-\d{2}$/;

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let body;
  try { body = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const st = body.statement || {};
  const bank = String(st.account || '').toUpperCase().replace(/[^A-Z]/g, '').slice(0, 12);
  const lines = Array.isArray(st.lines) ? st.lines : [];
  if (!bank || !YMD.test(st.periodEnd || '') || !YMD.test(st.periodStart || '') || !lines.length || lines.length > 3000)
    return json({ error: 'Not a statement the app can read (account, period and lines are needed).' }, 400);
  for (const l of lines) if (!YMD.test(l.date || '') || typeof l.amount !== 'number' || !isFinite(l.amount) || !l.desc)
    return json({ error: 'A statement line is missing its date, amount or description.' }, 400);
  const isCard = bank === 'AMEX' || st.kind === 'card';
  const c = st.checks || {};

  // It must add up (same rules as the business upload)
  if (!isCard) {
    let bal = c.opening;
    if (bal == null) return json({ error: 'No opening balance on this statement.' }, 400);
    for (const l of lines) { bal = r2(bal + l.amount); if (l.balance != null && Math.abs(bal - l.balance) > 0.005) return json({ error: `Running balance doesn't add up at ${l.date} ${l.desc}` }, 400); }
    if (c.statementClosing != null && Math.abs(bal - c.statementClosing) > 0.005) return json({ error: 'Closing balance does not match the statement.' }, 400);
  } else if (bank === 'AMEX') {
    const charges = r2(lines.filter(l => l.card !== 'Payments').reduce((s, l) => s + l.amount, 0));
    if (c.purchases != null && Math.abs(charges - r2(c.purchases - (c.credits || 0) + (c.fees || 0) + (c.interest || 0) + (c.otherCharges || 0) + (c.advances || 0))) > 0.005)
      return json({ error: 'Charges do not add up to the statement total.' }, 400);
  } else if (c.previous != null && c.newBalance != null) {
    // Other cards (PC Mastercard): previous balance + every line = statement balance
    const sum = r2(lines.reduce((s, l) => s + l.amount, 0));
    if (Math.abs(r2(c.previous + sum) - c.newBalance) > 0.005) return json({ error: 'The lines do not add up to the statement balance.' }, 400);
  }

  // Never only the account number: last 4 digits name the account
  const last4 = String(st.accountNo || '').replace(/\D/g, '').slice(-4) || '0000';
  const account = `${bank}-${last4}`;
  const opening = isCard ? (c.previous ?? null) : (c.opening ?? null);
  const closing = isCard ? (c.newBalance ?? null) : (c.closing ?? null);

  // Walled off: a statement already in the business books can't come in here
  try {
    const biz = await env.DB.prepare(`SELECT id FROM statements WHERE account = ?1 AND period_end = ?2 AND ABS(COALESCE(opening,0) - ?3) < 0.005 AND ABS(COALESCE(closing,0) - ?4) < 0.005`)
      .bind(bank === 'AMEX' ? 'AMEX' : 'BMO', st.periodEnd, opening || 0, closing || 0).first();
    if (biz) return json({ error: 'This is a BUSINESS statement (it is already in the company books). Upload it on the Statements page, not here.' }, 409);
  } catch (e) { /* business tables missing: nothing to clash with */ }

  const id = `${account}|${st.periodEnd}`;
  const seen = {};
  // Household view: + money in, − money out. A card charge (+ on the Amex statement) is money out.
  const rows = lines.map((l, i) => {
    const amt = isCard ? r2(-l.amount) : r2(l.amount);
    const k = `${account}|${l.date}|${amt.toFixed(2)}`;
    seen[k] = (seen[k] || 0) + 1;
    return { id: `${k}|${seen[k]}`, l, amt, i };
  });
  const debits = r2(-rows.filter(r => r.amt < 0).reduce((s, r) => s + r.amt, 0));
  const credits = r2(rows.filter(r => r.amt > 0).reduce((s, r) => s + r.amt, 0));
  const stmts = [
    env.DB.prepare(`INSERT OR IGNORE INTO hh_accounts (account, kind, label, owner) VALUES (?1, ?2, ?3, 'Joint')`)
      .bind(account, isCard ? 'card' : 'bank', `${bank === 'AMEX' ? 'Amex' : bank} ${isCard ? 'card' : 'account'} …${last4}`),
    env.DB.prepare('DELETE FROM hh_lines WHERE statement_id = ?1').bind(id),
    env.DB.prepare(`INSERT OR REPLACE INTO hh_statements (id, account, period_start, period_end, opening, closing, debits, credits, line_count, filename)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(id, account, st.periodStart, st.periodEnd, opening, closing, debits, credits, lines.length, String(body.filename || '').slice(0, 200)),
  ];
  for (const { id: lid, l, amt, i } of rows) {
    stmts.push(env.DB.prepare(`INSERT OR REPLACE INTO hh_lines (id, statement_id, account, line_date, posted, description, amount, balance, card, seq)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(lid, id, account, l.date, l.posted || null, String(l.desc).slice(0, 300), amt, l.balance ?? null, l.card || null, i));
  }
  for (let i = 0; i < stmts.length; i += 90) await env.DB.batch(stmts.slice(i, i + 90));
  refreshHousehold(env, { waitUntil });
  return json({ ok: true, id, account, periodStart: st.periodStart, periodEnd: st.periodEnd, lines: lines.length, moneyIn: credits, moneyOut: debits });
}
