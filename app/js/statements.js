// ════════════════════════════════════════════════════════════════════
// Statement readers for BMO Business Banking and American Express (Canada)
// PDF statements. Runs in the browser (the app loads it with import()) and in
// Node for tests. No AI: the layouts are fixed, and every result is checked
// against the statement's own totals before anything is saved.
//
//   const lines = await pdfLines(pdfjsLib, arrayBuffer);   // text lines, like pdftotext -layout
//   const st = readStatement(lines);                         // { ok, account, lines, checks, ... }
// ════════════════════════════════════════════════════════════════════

const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const money = s => Math.round(parseFloat(String(s).replace(/[$,\s]/g, '')) * 100) / 100;
const r2 = n => Math.round(n * 100) / 100;

/** PDF → text lines. Items on the same baseline are joined left to right; wide gaps become 3 spaces. */
export async function pdfLines(pdfjsLib, data) {
  const doc = await pdfjsLib.getDocument({ data, useSystemFonts: true, isEvalSupported: false }).promise;
  const out = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const rows = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const x = it.transform[4], y = it.transform[5], w = it.width || 0;
      const h = Math.abs(it.transform[3]) || 8;
      let row = rows.find(r => Math.abs(r.y - y) <= Math.max(1.5, h * 0.3));
      if (!row) { row = { y, items: [] }; rows.push(row); }
      row.items.push({ x, w, s: it.str, h });
    }
    rows.sort((a, b) => b.y - a.y);
    for (const r of rows) {
      r.items.sort((a, b) => a.x - b.x);
      let line = '', end = null;
      for (const it of r.items) {
        if (end != null) {
          const cw = it.h * 0.5;              // rough character width
          const gap = it.x - end;
          line += gap > cw * 1.6 ? '   ' : (gap > cw * 0.15 ? ' ' : '');
        }
        line += it.s;
        end = it.x + it.w;
      }
      out.push(line.replace(/\s+$/, ''));
    }
    out.push(`--- page ${p} ---`);
  }
  return out;
}

function ymd(mon, day, year) {
  const m = MON[String(mon).slice(0, 3).toLowerCase()];
  return `${year}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

/** Year for a "Mon DD" date on a statement that ends on endYmd (handles Dec → Jan statements). */
function yearFor(mon, endYmd) {
  const endY = +endYmd.slice(0, 4), endM = +endYmd.slice(5, 7);
  const m = MON[String(mon).slice(0, 3).toLowerCase()];
  return m > endM + 1 ? endY - 1 : endY;
}

export function readStatement(lines) {
  const text = lines.join('\n');
  if (/American Express/i.test(text) && /Statement of Account/i.test(text)) return readAmex(lines);
  // Business and personal BMO statements share the transaction layout (Opening balance … running balance)
  if (/BMO|Bank of Montreal/i.test(text) && /Business Banking statement|Transaction details|Opening balance/i.test(text)) {
    const st = readBmo(lines);
    st.personal = !/Business Banking|Business Account/i.test(text);   // the Statements page refuses these: they go on Household
    return st;
  }
  return { ok: false, error: 'Not a BMO or American Express statement the app can read yet.' };
}

// ── BMO Business Banking ────────────────────────────────────────────

export function readBmo(lines) {
  const text = lines.join('\n');
  const endM = /period ending\s+([A-Z][a-z]+)\s+(\d{1,2}),\s+(\d{4})/i.exec(text);
  if (!endM) return { ok: false, error: 'BMO statement: no "period ending" date found' };
  const periodEnd = ymd(endM[1], endM[2], endM[3]);
  const acct = (/Business Account\s*#\s*([\d\s-]{6,})/.exec(text) || /Account\s*(?:#|No\.?|number)\s*:?\s*([\d\s-]{6,})/i.exec(text) || [])[1];
  const sum = /(?:#\s*[\d\s-]{6,}?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$/m.exec(text);
  const out = [];
  let bal = null, opening = null, closingTotals = null, last = null;
  for (const raw of lines) {
    const ln = raw.replace(/ /g, ' ');
    let m;
    if ((m = /^\s*([A-Z][a-z]{2})\s+(\d{1,2})\s+Opening balance\s+([\d,]+\.\d{2})\s*$/.exec(ln))) { opening = money(m[3]); bal = opening; last = null; continue; }
    if ((m = /Closing totals\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})/.exec(ln))) { closingTotals = { debits: money(m[1]), credits: money(m[2]) }; last = null; continue; }
    if ((m = /^\s*([A-Z][a-z]{2})\s+(\d{1,2})\s+(\S.*?)\s{2,}([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$/.exec(ln)) && bal != null) {
      const amt = money(m[4]), nb = money(m[5]);
      let sign;
      if (r2(bal + amt) === nb) sign = 1; else if (r2(bal - amt) === nb) sign = -1;
      else return { ok: false, error: `BMO statement: running balance doesn't add up at "${ln.trim()}"` };
      bal = nb;
      last = { date: ymd(m[1], m[2], yearFor(m[1], periodEnd)), desc: m[3].replace(/\s{2,}/g, ' ').trim(), amount: sign * amt, balance: nb };
      out.push(last);
      continue;
    }
    // Continuation of a description ("1NOV2026, COSTCO ANNUAL RENEWA ON"): the line right after a transaction
    if (last && !last._cont) {
      const t = ln.trim();
      last._cont = true;
      if (t && t.length < 70 && !/^[A-Z][a-z]{2}\s+\d{1,2}\s/.test(t) && !/[\d,]+\.\d{2}\s*$/.test(t)
          && !/continued|Page \d|Amounts|Balance|Business|Closing|Number of items|Transaction details|^---/i.test(t)) {
        last.desc += ' ' + t.replace(/\s{2,}/g, ' ');
      }
      continue;
    }
  }
  for (const l of out) delete l._cont;
  const debits = r2(-out.filter(l => l.amount < 0).reduce((s, l) => s + l.amount, 0));
  const credits = r2(out.filter(l => l.amount > 0).reduce((s, l) => s + l.amount, 0));
  const checks = {
    opening, closing: bal, debits, credits,
    statementDebits: closingTotals ? closingTotals.debits : (sum ? money(sum[2]) : null),
    statementCredits: closingTotals ? closingTotals.credits : (sum ? money(sum[3]) : null),
    statementClosing: sum ? money(sum[4]) : null,
  };
  const problems = [];
  if (opening == null) problems.push('no opening balance');
  if (checks.statementDebits != null && checks.statementDebits !== debits) problems.push(`debits ${debits} ≠ statement ${checks.statementDebits}`);
  if (checks.statementCredits != null && checks.statementCredits !== credits) problems.push(`credits ${credits} ≠ statement ${checks.statementCredits}`);
  if (checks.statementClosing != null && checks.statementClosing !== bal) problems.push(`closing ${bal} ≠ statement ${checks.statementClosing}`);
  const periodStart = out.length ? out[0].date.slice(0, 8) + '01' : periodEnd.slice(0, 8) + '01';
  return {
    ok: !problems.length && out.length > 0, error: problems.length ? 'BMO statement does not add up: ' + problems.join('; ') : null,
    account: 'BMO', accountNo: acct ? acct.replace(/\s+/g, ' ').trim() : '', periodStart, periodEnd, lines: out, checks,
  };
}

// ── American Express (Canada) ───────────────────────────────────────

export function readAmex(lines) {
  const text = lines.join('\n');
  const dates = /Opening Date\s+Closing Date[\s\S]*?([A-Z][a-z]{2}\s+\d{1,2},\s+\d{4})\s+([A-Z][a-z]{2}\s+\d{1,2},\s+\d{4})/.exec(text);
  if (!dates) return { ok: false, error: 'Amex statement: no opening / closing dates found' };
  const d = s => { const m = /([A-Z][a-z]{2})\s+(\d{1,2}),\s+(\d{4})/.exec(s); return ymd(m[1], m[2], m[3]); };
  const periodStart = d(dates[1]), periodEnd = d(dates[2]);
  const grab = label => { const m = new RegExp(label + '\\s+\\$?(-?[\\d,]+\\.\\d{2})').exec(text); return m ? money(m[1]) : null; };
  const summary = {
    previous: grab('Previous\\s+Balance'), payments: grab('Less\\s+Payments'), credits: grab('Less\\s+Other\\s+Credits'),
    interest: grab('Plus\\s+Interest'), purchases: grab('Plus\\s+Purchases'), fees: grab('Plus\\s+Fees'), newBalance: grab('Equals\\s+New\\s+Balance'),
  };
  const out = [];
  let card = 'Payments', last = null;
  for (const raw of lines) {
    const ln = raw.replace(/ /g, ' ');
    let m;
    if ((m = /New Transactions for\s+(.+?)\s*$/.exec(ln))) { card = m[1].trim(); last = null; continue; }
    if (/^\s*New Payments\b/.test(ln)) { card = 'Payments'; continue; }
    if ((m = /^\s*([A-Z][a-z]{2})\s+(\d{1,2})\s+([A-Z][a-z]{2})\s+(\d{1,2})\s+(\S.*?)\s+(-?[\d,]+\.\d{2})\s*$/.exec(ln))) {
      const [, tm, td, pm, pd, desc, amt] = m;
      last = {
        date: ymd(tm, td, yearFor(tm, periodEnd)), posted: ymd(pm, pd, yearFor(pm, periodEnd)),
        desc: desc.replace(/\s{2,}/g, ' | ').trim(), amount: money(amt), card,
      };
      // A credit listed under New Payments (points redeemed, travel credit) is not a payment from the bank
      if (card === 'Payments' && !/PAYMENT RECEIVED/i.test(desc)) last.card = 'Credits';
      out.push(last);
      continue;
    }
    if (last && /^\s{10,}(Reference|[A-Z0-9])/.test(ln) && /Reference\s+\S+/.test(ln)) last.ref = ln.trim().replace(/^Reference\s+/, '');
  }
  const pay = r2(out.filter(l => l.card === 'Payments').reduce((s, l) => s + l.amount, 0));
  const purch = r2(out.filter(l => l.card !== 'Payments').reduce((s, l) => s + l.amount, 0));
  const problems = [];
  if (summary.payments != null && r2(-pay) !== summary.payments) problems.push(`payments ${-pay} ≠ statement ${summary.payments}`);
  const expectedNew = summary.purchases != null ? r2(summary.purchases - (summary.credits || 0) + (summary.fees || 0) + (summary.interest || 0)) : null;
  if (expectedNew != null && purch !== expectedNew) problems.push(`charges ${purch} ≠ statement ${expectedNew}`);
  return {
    ok: !problems.length && out.length > 0, error: problems.length ? 'Amex statement does not add up: ' + problems.join('; ') : null,
    account: 'AMEX', accountNo: ((/Account Number\s+(X[X\s\d]+)/.exec(text) || [])[1] || '').trim(), periodStart, periodEnd, lines: out,
    checks: { payments: -pay, charges: purch, ...summary },
  };
}
