// ════════════════════════════════════════════════════════════════════
// POST /api/statements/upload
// Body: { filename, statement: { account: 'BMO'|'AMEX', accountNo, periodStart, periodEnd, checks, lines: [...] } }
// The browser reads the PDF (app/js/statements.js) and only sends statements
// that add up. Checked again here, then saved: re-uploading the same statement
// replaces it. Kicks off a rebuild of the Bank / Amex tabs.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../../_shared.js';
import { rebuildTabs } from '../../_statements.js';
import { carryPicks } from '../../_bank.js';

const r2 = n => Math.round(n * 100) / 100;
const YMD = /^\d{4}-\d{2}-\d{2}$/;

export const onRequestOptions = () => options();

// A category, HST or split picked on a line before its statement came (a scanned receipt's line, an e-transfer
// or payout known from its email) is copied onto the statement line that takes its place. Never over a pick the
// statement line already has. Returns the statements to add to the upload's batch.
async function carriedPicks(env, account, rows) {
  try {
    const picks = (await env.DB.prepare(`SELECT * FROM line_choices WHERE line_id LIKE 'PENDING|%'`).all()).results || [];
    if (!picks.length) return [];
    const ids = picks.map(p => /^PENDING\|RCPT\|(\d+)$/.exec(p.line_id)).filter(Boolean).map(m => +m[1]).slice(0, 90);
    const receipts = ids.length ? (await env.DB.prepare(`SELECT id, rcpt_date, total, account FROM receipts WHERE id IN (${ids.map((_, i) => '?' + (i + 1)).join(',')})`).bind(...ids).all()).results || [] : [];
    const by = new Map(picks.map(p => [p.line_id, p]));
    return carryPicks(account, rows.map(r => ({ id: r.id, date: r.l.date, posted: r.l.posted, amount: r.l.amount })), picks, receipts).map(({ from, to }) => {
      const p = by.get(from);
      return env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note, parts) VALUES (?1,?2,?3,?4,?5,?6) ON CONFLICT(line_id) DO NOTHING`)
        .bind(to, p.category, p.hst_mode, p.name || null, p.note || null, p.parts || null);
    });
  } catch (e) { return []; }
}

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let body;
  try { body = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  if (body.provisional) return provisional(env, body, waitUntil);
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
  // A real statement takes the place of the bank-download lines it covers, and ONLY those. (Until Jan 1 2027 it
  // wiped every download it overlapped, so a CSV that ran a few days past the statement's end lost those days.)
  // Lines with the same id were already moved over by INSERT OR REPLACE, picks and all. A download line left over is
  // covered when the statement has a line of the same amount within 3 days that nothing else claimed (the bank can
  // date one a day off): it goes, and its pick moves to the statement's line. Anything else in the download stays.
  const real = !/^provisional:/i.test(String(body.filename || ''));
  if (real) {
    const provLines = (await env.DB.prepare(`SELECT l.id, l.line_date, l.posted, l.amount FROM statement_lines l JOIN statements s ON s.id = l.statement_id
        WHERE l.account = ?1 AND s.id <> ?2 AND s.filename LIKE 'provisional:%'`).bind(account, id).all()).results || [];
    const provIds = new Set(provLines.map(o => o.id)), mine = new Set(rows.map(r => r.id));
    const free = rows.filter(r => !provIds.has(r.id)), used = new Set();
    const near = (o, l) => Math.min(...[o.line_date, o.posted].filter(Boolean).flatMap(x => [l.date, l.posted].filter(Boolean).map(y => apart(x, y))));
    for (const o of provLines) {
      if (mine.has(o.id)) continue;                       // same id: it IS the statement's line now
      const k = free.findIndex((r, i) => !used.has(i) && Math.abs(r.l.amount - o.amount) < 0.005 && near(o, r.l) <= 3);
      if (k < 0) continue;
      used.add(k);
      stmts.push(env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note, parts)
          SELECT ?2, category, hst_mode, name, note, parts FROM line_choices WHERE line_id = ?1 ON CONFLICT(line_id) DO NOTHING`).bind(o.id, free[k].id));
      // her "I have the receipt" tick and a receipt file tied to the line move with it too
      stmts.push(env.DB.prepare(`INSERT INTO line_receipts (line_id, mark, drive_url) SELECT ?2, mark, drive_url FROM line_receipts WHERE line_id = ?1 ON CONFLICT(line_id) DO NOTHING`).bind(o.id, free[k].id));
      stmts.push(env.DB.prepare('UPDATE OR IGNORE receipt_ties SET line_id = ?2 WHERE line_id = ?1').bind(o.id, free[k].id));
      stmts.push(env.DB.prepare('DELETE FROM statement_lines WHERE id = ?1').bind(o.id));
    }
  }
  stmts.push(...await carriedPicks(env, account, rows));
  // D1 batches are transactions: all or nothing
  for (let i = 0; i < stmts.length; i += 90) await env.DB.batch(stmts.slice(i, i + 90));
  if (real) {
    // What is left of a download: nothing → its statement row goes; something → it now starts from this statement
    try {
      const newer = await env.DB.prepare(`SELECT 1 AS x FROM statements WHERE account = ?1 AND period_end > ?2 AND COALESCE(filename,'') NOT LIKE 'provisional:%' LIMIT 1`).bind(account, st.periodEnd).first();
      const prov = (await env.DB.prepare(`SELECT s.id, COUNT(l.id) AS n, MIN(l.line_date) AS a, COALESCE(SUM(CASE WHEN l.amount < 0 THEN -l.amount ELSE 0 END), 0) AS deb,
          COALESCE(SUM(CASE WHEN l.amount > 0 THEN l.amount ELSE 0 END), 0) AS cred, COALESCE(SUM(l.amount), 0) AS tot
          FROM statements s LEFT JOIN statement_lines l ON l.statement_id = s.id WHERE s.account = ?1 AND s.filename LIKE 'provisional:%' GROUP BY s.id`).bind(account).all()).results || [];
      const tidy = [];
      for (const p of prov) {
        if (!p.n) tidy.push(env.DB.prepare('DELETE FROM statements WHERE id = ?1').bind(p.id));
        else if (!newer && closing != null) tidy.push(env.DB.prepare('UPDATE statements SET period_start = ?2, opening = ?3, closing = ?4, debits = ?5, credits = ?6, line_count = ?7 WHERE id = ?1')
          .bind(p.id, p.a > st.periodEnd ? p.a : addDays(st.periodEnd, 1), closing, r2(closing + p.tot), r2(p.deb), r2(p.cred), p.n));
        else tidy.push(env.DB.prepare('UPDATE statements SET debits = ?2, credits = ?3, line_count = ?4 WHERE id = ?1').bind(p.id, r2(p.deb), r2(p.cred), p.n));
      }
      if (tidy.length) await env.DB.batch(tidy);
    } catch (e) { /* the lines are right; the download's own totals are refreshed by the next download */ }
  }
  rebuildTabs({ waitUntil }, st.periodEnd);
  return json({ ok: true, id, account, periodStart: st.periodStart, periodEnd: st.periodEnd, lines: lines.length, debits, credits });
}

// ── A transaction-history CSV (no balances): a PROVISIONAL statement ─────────────
// Opening = the last real statement's closing. Lines that statement already has are dropped (same amount, within
// 3 days, each used once); the rest become one provisional statement for the account, replacing any earlier one.
// The real statement replaces it when uploaded (see the delete above).
const addDays = (d, n) => { const t = new Date(d + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };
const apart = (a, b) => Math.abs(Math.round((Date.parse(a + 'T12:00:00Z') - Date.parse(b + 'T12:00:00Z')) / 864e5));

async function provisional(env, body, waitUntil) {
  const st = body.statement || {};
  const account = st.account === 'BMO' || st.account === 'AMEX' ? st.account : null;
  const lines = (Array.isArray(st.lines) ? st.lines : []).filter(l => l && YMD.test(l.date || '') && typeof l.amount === 'number' && isFinite(l.amount) && l.desc);
  if (!account || !lines.length || lines.length > 2000) return json({ error: 'No transactions the app can read in this file.' }, 400);
  const last = await env.DB.prepare(`SELECT * FROM statements WHERE account = ?1 AND COALESCE(filename,'') NOT LIKE 'provisional:%' ORDER BY period_end DESC LIMIT 1`).bind(account).first();
  if (!last) return json({ error: `Upload at least one ${account === 'BMO' ? 'BMO' : 'Amex'} PDF statement first: the app needs its closing balance to start from.` }, 400);
  const minDate = lines.reduce((a, l) => l.date < a ? l.date : a, '9999');
  const have = (await env.DB.prepare(`SELECT l.line_date, l.posted, l.amount FROM statement_lines l JOIN statements s ON s.id = l.statement_id
      WHERE l.account = ?1 AND COALESCE(s.filename,'') NOT LIKE 'provisional:%' AND l.line_date >= ?2`).bind(account, addDays(minDate, -4)).all()).results || [];
  const used = new Set();
  const keep = lines.filter(l => {
    // closest of the transaction / posting dates on either side (an Amex credit can post days after its date)
    const near = h => Math.min(...[h.line_date, h.posted].filter(Boolean).flatMap(a => [l.date, l.posted].filter(Boolean).map(b => apart(a, b))));
    const i = have.findIndex((h, k) => !used.has(k) && Math.abs(h.amount - l.amount) < 0.005 && near(h) <= 3);
    if (i >= 0 && (l.posted || l.date) <= addDays(last.period_end, 3)) { used.add(i); return false; }
    return (l.posted || l.date) > last.period_end || i < 0;
  });
  if (!keep.length) return json({ ok: true, account, lines: 0, note: `Nothing new: every line is already on the statement to ${last.period_end}.` });

  // A personal account's file must not land in the company's books
  try {
    const hh = (await env.DB.prepare(`SELECT line_date, amount FROM hh_lines WHERE account LIKE ?1 AND line_date >= ?2`).bind(account + '-%', addDays(minDate, -2)).all()).results || [];
    const hits = keep.filter(l => hh.some(h => Math.abs(h.amount - l.amount) < 0.005 && apart(h.line_date, l.date) <= 1) || hh.some(h => Math.abs(h.amount + l.amount) < 0.005 && apart(h.line_date, l.date) <= 1)).length;
    if (hits >= 3 && hits >= keep.length / 2) return json({ error: 'This looks like a PERSONAL account (its lines are in the household books). Nothing was saved.' }, 409);
  } catch (e) { /* no household tables */ }

  // A later download often covers only the newest days (Jan 1 2027: Andrea's second BMO file ran Dec 16-30 and the
  // first one's Dec 1-15 lines were thrown away with the statement it replaced). So the lines already loaded since
  // the last real statement STAY, and the new file only adds what they don't have (same day and amount, each once).
  const old = ((await env.DB.prepare(`SELECT l.line_date AS date, l.posted, l.description AS desc, l.amount, l.card FROM statement_lines l
      JOIN statements s ON s.id = l.statement_id WHERE l.account = ?1 AND s.filename LIKE 'provisional:%' ORDER BY l.line_date, l.seq`).bind(account).all()).results || [])
    .filter(o => (o.posted || o.date) > last.period_end || !have.some(h => Math.abs(h.amount - o.amount) < 0.005 && h.line_date === o.date));
  const oldCount = {};
  const dayKey = l => `${l.date}|${l.amount.toFixed(2)}`;
  for (const o of old) oldCount[dayKey(o)] = (oldCount[dayKey(o)] || 0) + 1;
  const added = keep.filter(l => { const k = dayKey(l); if (oldCount[k] > 0) { oldCount[k]--; return false; } return true; });
  if (!added.length) return json({ ok: true, account, lines: 0, note: 'Nothing new: every line in this file is already loaded.' });
  const newCount = added.length, fileLines = lines.length;
  keep.length = 0;
  keep.push(...old, ...added);
  keep.sort((a, b) => (a.posted || a.date).localeCompare(b.posted || b.date));
  const periodStart = addDays(last.period_end, 1);
  const periodEnd = keep.reduce((a, l) => (l.posted || l.date) > a ? (l.posted || l.date) : a, periodStart);
  const id = `${account}|${periodEnd}`;
  const opening = last.closing;
  let bal = opening;
  const seen = {};
  const rows = keep.map((l, i) => {
    const k = `${account}|${l.date}|${l.amount.toFixed(2)}`;
    seen[k] = (seen[k] || 0) + 1;
    if (account === 'BMO' && bal != null) bal = r2(bal + l.amount);
    return { id: `${k}|${seen[k]}`, l, i, balance: account === 'BMO' && bal != null ? bal : null };
  });
  const closing = account === 'BMO' ? bal : (opening != null ? r2(opening + keep.reduce((a, l) => a + l.amount, 0)) : null);
  const debits = r2(-keep.filter(l => l.amount < 0).reduce((a, l) => a + l.amount, 0));
  const credits = r2(keep.filter(l => l.amount > 0).reduce((a, l) => a + l.amount, 0));
  const prov = `SELECT id FROM statements WHERE account = ?1 AND filename LIKE 'provisional:%'`;
  const stmts = [
    env.DB.prepare(`DELETE FROM statement_lines WHERE statement_id IN (${prov})`).bind(account),
    env.DB.prepare(`DELETE FROM statements WHERE id IN (${prov})`).bind(account),
    env.DB.prepare(`INSERT OR REPLACE INTO statements (id, account, period_start, period_end, opening, closing, debits, credits, line_count, filename)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(id, account, periodStart, periodEnd, opening ?? null, closing ?? null, debits, credits, keep.length,
      ('provisional: ' + String(body.filename || 'transaction history')).slice(0, 200)),
  ];
  for (const { id: lid, l, i, balance } of rows) {
    stmts.push(env.DB.prepare(`INSERT OR REPLACE INTO statement_lines (id, statement_id, account, line_date, posted, description, amount, balance, card, seq)
      VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10)`).bind(lid, id, account, l.date, l.posted || null, String(l.desc).slice(0, 300), l.amount, balance, l.card || null, i));
  }
  stmts.push(...await carriedPicks(env, account, rows));
  for (let i = 0; i < stmts.length; i += 90) await env.DB.batch(stmts.slice(i, i + 90));
  rebuildTabs({ waitUntil }, periodEnd);
  return json({ ok: true, provisional: true, id, account, periodStart, periodEnd, lines: newCount, total: keep.length, dropped: fileLines - newCount, opening, closing, debits, credits });
}
