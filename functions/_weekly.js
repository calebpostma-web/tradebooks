// Weekly "what's unfinished" email (Caleb, Dec 10 2026): every Monday morning the Worker
// lists what still needs a person: statement lines with no category, months with no
// statement, bigger purchases with no receipt on file, customers who owe, household
// lines to pick. Built from the same data as the tabs; read-only.
import { loadBooksData } from './_jobs.js';
import { statementRowsFrom, buildStatementTabs } from './_statements.js';
import { moneyNoInvoice } from './_noinvoice.js';
import { arapFrom } from './_arap.js';
import { loadHousehold } from './_household.js';
import { localDate, quarterOf as fiscalQuarter } from './_stripe.js';

const NOT_A_PURCHASE = new Set(['amexPay', 'wages', 'andreaLoan', 'craTax', 'shareholder', 'tireSales', 'consulting', 'lawn', 'keepChange', 'bank', 'tiresCogs', 'insurance', 'propTax']);
const RECEIPT_OVER = 100;
const money = n => '$' + (Math.round(Math.abs(n) * 100) / 100).toLocaleString('en-CA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fyStart = today => { const y = +today.slice(0, 4), m = +today.slice(5, 7); return `${m >= 4 ? y : y - 1}-04-01`; };
const quarterOf = d => { const m = +d.slice(5, 7); return m >= 4 && m <= 6 ? 'Apr–Jun' : m >= 7 && m <= 9 ? 'Jul–Sep' : m >= 10 ? 'Oct–Dec' : 'Jan–Mar'; };

/** Months from `from` up to last month that have no statement covering their 15th. */
function missingMonths(statements, account, from, today) {
  const out = [];
  let y = +from.slice(0, 4), m = +from.slice(5, 7);
  const endKey = today.slice(0, 7);
  while (`${y}-${String(m).padStart(2, '0')}` < endKey) {
    const mid = `${y}-${String(m).padStart(2, '0')}-15`;
    if (!statements.some(s => s.account === account && s.period_start <= mid && s.period_end >= mid)) out.push(new Date(mid + 'T12:00:00Z').toLocaleString('en-CA', { month: 'short', year: 'numeric', timeZone: 'UTC' }));
    if (++m > 12) { m = 1; y++; }
  }
  return out;
}

export async function weeklyReport(env) {
  const today = localDate(new Date().toISOString());
  const from = fyStart(today);
  const data = await loadBooksData(env, from, today);
  data.today = today;
  const built = buildStatementTabs(data);
  const st = statementRowsFrom(data, from, today, built);
  // Money in the bank this quarter, counted as a sale, with no invoice behind it
  let noInvoice = { items: [], total: 0 };
  try { noInvoice = moneyNoInvoice(data, built, fiscalQuarter(today).start, today); } catch (e) { /* extra */ }
  const real = st.lines.filter(l => !String(l.lineId).startsWith('PENDING'));
  const picks = real.filter(l => l.pick);
  const noReceipt = real.filter(l => !l.pick && !l.receipt && l.category && !NOT_A_PURCHASE.has(l.category)
    && (l.account === 'AMEX' ? l.total >= RECEIPT_OVER : l.total <= -RECEIPT_OVER));
  const ar = arapFrom(data, from, today);
  let hhPicks = null;
  try { hhPicks = (await loadHousehold(env, today.slice(0, 4) + '-01-01', today)).rows.filter(r => r.pick).length; } catch (e) { hhPicks = null; }
  const miss = { BMO: missingMonths(data.statements || [], 'BMO', from, today), AMEX: missingMonths(data.statements || [], 'AMEX', from, today) };
  const customers = (ar.ar && ar.ar.customers) || [];
  return { today, from, picks, noReceipt, customers, arTotal: ar.ar ? ar.ar.customersTotal : 0, hhPicks, miss, noInvoice,
    counts: { noInvoice: noInvoice.items.length, picks: picks.length, noReceipt: noReceipt.length, owing: customers.length, hhPicks, missingBmo: miss.BMO.length, missingAmex: miss.AMEX.length } };
}

export function weeklyEmail(r) {
  // Markdown: the Worker turns it into an HTML email with real tables (and a plain-text fallback).
  const L = [`What still needs you in the books, as of ${r.today}.`, ''];
  const cell = v => String(v == null ? '' : v).replace(/\|/g, '/').trim();
  const lineTable = ls => ['| Date | Account | What | Amount |', '|---|---|---|---:|',
    ...ls.map(l => `| ${l.date} | ${l.account === 'AMEX' ? 'Amex' : 'BMO'} | ${cell(String(l.name || l.description).slice(0, 44))} | ${money(l.total).trim()} |`)];
  const ni = (r.noInvoice && r.noInvoice.items) || [];
  const nothing = !ni.length && !r.picks.length && !r.noReceipt.length && !r.customers.length && !r.hhPicks && !r.miss.BMO.length && !r.miss.AMEX.length;
  if (nothing) L.push('Nothing. Every line is sorted, every statement is in, nobody owes.', '');

  if (r.miss.BMO.length || r.miss.AMEX.length) {
    L.push('## Statements not uploaded yet');
    if (r.miss.BMO.length) L.push('- BMO: ' + r.miss.BMO.join(', '));
    if (r.miss.AMEX.length) L.push('- Amex: ' + r.miss.AMEX.join(', '));
    L.push('Drop the PDFs in the app under Statements.', '');
  }
  if (r.picks.length) {
    L.push(`## Lines with no category (${r.picks.length})`);
    const byQ = new Map();
    for (const l of r.picks) { const q = quarterOf(l.date); if (!byQ.has(q)) byQ.set(q, []); byQ.get(q).push(l); }
    for (const [q, ls] of byQ) { L.push(`**${q}** (${ls.length})`, ...lineTable(ls.slice(0, 15))); if (ls.length > 15) L.push(`… and ${ls.length - 15} more`); }
    L.push('Reply to this email to say what they were, or pick them in the app under Statements (the ❓ lines).', '');
  }
  if (r.noReceipt.length) {
    const tot = r.noReceipt.reduce((t, l) => t + Math.abs(l.total), 0);
    L.push(`## Purchases over ${money(RECEIPT_OVER).trim()} with no receipt on file (${r.noReceipt.length}, ${money(tot).trim()})`);
    L.push(...lineTable([...r.noReceipt].sort((a, b) => Math.abs(b.total) - Math.abs(a.total)).slice(0, 15)));
    if (r.noReceipt.length > 15) L.push(`… and ${r.noReceipt.length - 15} smaller ones`);
    L.push('If you have it, tick "I have the receipt" on the Statements page (there is a view of just these). A paper receipt: take a photo at aibookkeeper.ca/scan. An emailed one: forward it to this address.', '');
  }
  if (ni.length) {
    L.push(`## Money in this quarter with no invoice (${ni.length}, ${money(r.noInvoice.total).trim()})`, '| Came in | From | How | Amount |', '|---|---|---|---:|');
    for (const i of ni.slice(0, 20)) L.push(`| ${i.date} | ${cell(String(i.who || i.label).slice(0, 30))} | ${cell(i.how)} | ${money(i.amount).trim()} |`);
    if (ni.length > 20) L.push(`… and ${ni.length - 20} more`);
    L.push('It is counted as a sale already. To give it an invoice number: Reports page in the app (top), or "Money with no invoice" on the phone. One tap fills in the name, the amount and the day it came.', '');
  }
  if (r.customers.length) {
    L.push(`## Customers who owe (${r.customers.length}, ${money(r.arTotal).trim()})`, '| Date | Invoice | Customer | Owing |', '|---|---|---|---:|');
    for (const c of r.customers.slice(0, 20)) L.push(`| ${c.date} | ${cell([c.invoice, c.order].filter(Boolean).join(' '))} | ${cell(String(c.customer).slice(0, 24))}${c.age > 30 ? ' (' + c.age + ' days)' : ''} | ${money(c.owing).trim()} |`);
    L.push('');
  }
  if (r.hhPicks) L.push(`**Household books:** ${r.hhPicks} line(s) with no category this year. Pick them in the app under Household.`, '');
  L.push('Open the app: https://aibookkeeper.ca/app', '');
  L.push('## You can reply to this email', 'Tell me what a line was ("the Oct 4 Canadian Tire charge was tools"), or ask anything about the books. I send back what I would change, and nothing is saved until you reply YES.');
  const c = r.counts, bits = [];
  if (c.noInvoice) bits.push(`${c.noInvoice} deposit${c.noInvoice === 1 ? "" : "s"} with no invoice`);
  if (c.picks) bits.push(`${c.picks} to sort`);
  if (c.noReceipt) bits.push(`${c.noReceipt} receipts missing`);
  if (c.owing) bits.push(`${c.owing} owing`);
  if (c.missingBmo + c.missingAmex) bits.push('statements missing');
  return { subject: 'Books this week: ' + (bits.join(', ') || 'all caught up'), text: L.join('\n') };
}
