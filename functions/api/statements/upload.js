// ════════════════════════════════════════════════════════════════════
// POST /api/statements/upload
// Body: { filename, statement: { account: 'BMO'|'AMEX', accountNo, periodStart, periodEnd, checks, lines: [...] } }
// The browser reads the PDF (app/js/statements.js) and only sends statements
// that add up. Checked again here, then saved: re-uploading the same statement
// replaces it. Kicks off a rebuild of the Bank / Amex tabs.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../../_shared.js';
import { rebuildTabs } from '../../_statements.js';

const r2 = n => Math.round(n * 100) / 100;
const YMD = /^\d{4}-\d{2}-\d{2}$/;

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let body;
  try { body = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const st = body.statement || {};
  const account = st.account === 'BMO' || st.account === 'AMEX' ? st.account : null;
  const lines = Array.isArray(st.lines) ? st.lines : [];
  if (!account || !YMD.test(st.periodEnd || '') || !YMD.test(st.periodStart || '') || !lines.length || lines.length > 2000)
    return json({ error: 'Not a statement the app can read (account, period and lines are needed).' }, 400);
  for (const l of lines) if (!YMD.test(l.date || '') || typeof l.amount !== 'number' || !isFinite(l.amount) || !l.desc)
    return json({ error: 'A statement line is missing its date, amount or description.' }, 400);

  // Check it adds up, again
  const c = st.checks || {};
  if (account === 'BMO') {
    let bal = c.opening;
    for (const l of lines) { bal = r2(bal + l.amount); if (l.balance != null && Math.abs(bal - l.balance) > 0.005) return json({ error: `Running balance doesn't add up at ${l.date} ${l.desc}` }, 400); }
    if (c.statementClosing != null && Math.abs(bal - c.statementClosing) > 0.005) return json({ error: 'Closing balance does not match the statement.' }, 400);
  } else {
    const charges = r2(lines.filter(l => l.card !== 'Payments').reduce((s, l) => s + l.amount, 0));
    if (c.purchases != null && Math.abs(charges - r2(c.purchases - (c.credits || 0) + (c.fees || 0) + (c.interest || 0) + (c.otherCharges || 0) + (c.advances || 0))) > 0.005)
      return json({ error: 'Charges do not add up to the statement total.' }, 400);
  }

  // Walled off: a statement already in the household books can't come into the company's
  try {
    const hh = await env.DB.prepare(`SELECT id FROM hh_statements WHERE account LIKE ?1 AND period_end = ?2 AND ABS(COALESCE(opening,0) - ?3) < 0.005 AND ABS(COALESCE(closing,0) - ?4) < 0.005`)
      .bind(account + '-%', st.periodEnd, (account === 'BMO' ? c.opening : c.previous) || 0, (account === 'BMO' ? c.closing : c.newBalance) || 0).first();
    if (hh) return json({ error: 'This is a PERSONAL statement (it is already in the household books). Upload it on the Household page, not here.' }, 409);
  } catch (e) { /* household tables missing */ }

  const id = `${account}|${st.periodEnd}`;
  const seen = {};
  const rows = lines.map((l, i) => {
    const k = `${account}|${l.date}|${l.amount.toFixed(2)}`;
    seen[k] = (seen[k] || 0) + 1;
    return { id: `${k}|${seen[k]}`, l, i };
  });
  const debits = r2(-lines.filter(l => l.amount < 0).reduce((s, l) => s + l.amount, 0));
  const credits = r2(lines.filter(l => l.amount > 0).reduce((s, l) => s + l.amount, 0));
  const opening = account === 'BMO' ? c.opening : c.previous;
  const closing = account === 'BMO' ? c.closing : c.newBalance;
  const stmts = [
    env.DB.prepare('DELETE FROM statement_lines WHERE statement_id = ?1').bind(id),
    env.DB.prepare(`INSERT OR REPLACE INTO statements (id, account, period_start, period_end, opening, closing, debits, credits, line_count, filename)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(id, account, st.periodStart, st.periodEnd, opening ?? null, closing ?? null, debits, credits, lines.length, String(body.filename || '').slice(0, 200)),
  ];
  for (const { id: lid, l, i } of rows) {
    stmts.push(env.DB.prepare(`INSERT OR REPLACE INTO statement_lines (id, statement_id, account, line_date, posted, description, amount, balance, card, seq)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(lid, id, account, l.date, l.posted || null, String(l.desc).slice(0, 300), l.amount, l.balance ?? null, l.card || null, i));
  }
  // A real statement replaces any temporary one it covers (BMO's transaction history, loaded before the month's
  // statement came: filename 'provisional: …'). Lines with the same id were already moved over by INSERT OR REPLACE
  // (so picks made on them carry over); whatever is left of the temporary one goes.
  if (!/^provisional:/i.test(String(body.filename || ''))) {
    const prov = `SELECT id FROM statements WHERE account = ?1 AND id <> ?2 AND filename LIKE 'provisional:%' AND period_start <= ?4 AND period_end >= ?3`;
    stmts.push(env.DB.prepare(`DELETE FROM statement_lines WHERE statement_id IN (${prov})`).bind(account, id, st.periodStart, st.periodEnd));
    stmts.push(env.DB.prepare(`DELETE FROM statements WHERE id IN (${prov})`).bind(account, id, st.periodStart, st.periodEnd));
  }
  // D1 batches are transactions: all or nothing
  for (let i = 0; i < stmts.length; i += 90) await env.DB.batch(stmts.slice(i, i + 90));
  rebuildTabs({ waitUntil }, st.periodEnd);
  return json({ ok: true, id, account, periodStart: st.periodStart, periodEnd: st.periodEnd, lines: lines.length, debits, credits });
}
