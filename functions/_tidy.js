// ════════════════════════════════════════════════════════════════════
// TIDY — Andrea opened the books sheet and found too much in it (Dec 7).
// The sheet keeps every tab the app writes, but only a few are for reading:
//   📖 Start here  first tab: what to look at, links, what's still to do
//   visible        this quarter's and last quarter's Sales / Bank / Amex /
//                  Payables / Receipts / HST / Home Office
//   hidden         the app's workings (TDG, E-transfers, AR & AP,
//                  Questions, older quarters) and the original setup tabs.
//                  Hidden, never deleted: ☰ All sheets (bottom left) shows them.
// Tabs the app doesn't know are left alone.
// ════════════════════════════════════════════════════════════════════

import { quarterOf, writeTab } from './_stripe.js';

export const START_TAB = '📖 Start here';
const MAIN = [
  ['🏦 Bank ', 'Your Bank tab, filled from the BMO statements.'],
  ['💳 Stripe ', 'Every card sale inside each Stripe payout, with the website invoice # and customer. The Bank tab has one line per payout.'],
  ['🟦 Amex ', 'Your Amex tab, filled from the Amex statements.'],
  ['🧾 Sales ', 'Sales journal: every sale, what was paid and what is still owing.'],
  ['📕 Payables ', 'Everything bought, with totals under the accountant\'s headings.'],
  ['📎 Receipts ', 'Every purchase against the receipts on file, and the list of the ones with no receipt yet.'],
  ['🧮 HST ', 'The HST return numbers (your HST Report).'],
  ['🏠 Home Office ', 'Home bills paid from the personal account and the 20% the company claims.'],
];
const WORKINGS = ['🛞 TDG ', '🔁 E-transfers ', '📌 AR & AP', '💬 Questions'];
const LEGACY = ['Dashboard', 'Categories', 'Transactions', 'Invoices', 'HST Returns', 'Year-End', 'Payroll', 'Work Log', 'CRA Remittances', 'Account Balances', 'Adjusting Entries', 'Fixed Assets', 'T2 Worksheet'];

export async function tidyBooksSheet(sheets, today, status) {
  const cur = quarterOf(today);
  const prevDay = new Date(cur.start + 'T12:00:00Z'); prevDay.setUTCDate(prevDay.getUTCDate() - 1);
  const prev = quarterOf(prevDay.toISOString().slice(0, 10));
  const tabs = sheets.tabs;
  const find = t => tabs.find(x => x.title === t);
  const link = t => `=HYPERLINK("#gid=${find(t).sheetId}","${t.replace(/"/g, '""')}")`;

  const v = [];
  v.push(['Start here', `Updated ${status.syncedAt}`]);
  v.push(['You don\'t need most of this sheet. The app (aibookkeeper.ca) does the work; these tabs are the finished books in your own layout, for you and MNP. Nothing here needs typing.']);
  v.push(['Tab', 'What it is']);
  for (const q of [cur, prev]) {
    const have = MAIN.filter(([p]) => find(p + q.label));
    if (!have.length) continue;
    v.push([]);
    v.push([q === cur ? `This quarter: ${q.label}` : `Last quarter: ${q.label}`]);
    for (const [p, what] of have) v.push([link(p + q.label), what]);
  }
  v.push([]);
  v.push(['Still to do this quarter']);
  const todo = [];
  if (status.bankToPick) todo.push(`Pick ${status.bankToPick} BMO line${status.bankToPick === 1 ? '' : 's'} (app → 🏦 Statements, the ❓ lines).`);
  if (status.amexToPick) todo.push(`Pick ${status.amexToPick} Amex line${status.amexToPick === 1 ? '' : 's'} (app → 🏦 Statements, the ❓ lines).`);
  if (status.hst && !status.hst.complete) todo.push('Upload every month\'s BMO and Amex statement PDF for the quarter (app → 🏦 Statements). The HST tab says what\'s missing.');
  if (!todo.length) todo.push('Nothing. The quarter is complete.');
  for (const t of todo) v.push(['•', t]);
  v.push([]);
  v.push(['Questions?', 'Use the 💬 Ask button in the app (bottom right). It answers from these books.']);
  v.push(['Hidden tabs', 'The app\'s workings (TDG, e-transfers, AR & AP, questions, older quarters) and the original setup tabs are hidden, not deleted. To see one: ☰ All sheets, bottom left.']);

  await writeTab(sheets, START_TAB, v, { cols: 2, money: [], widths: [[0, 300], [1, 640]] });

  const visible = new Set([START_TAB]);
  for (const q of [cur, prev]) for (const [p] of MAIN) if (find(p + q.label)) visible.add(p + q.label);
  const ours = t => MAIN.some(([p]) => t.startsWith(p)) || WORKINGS.some(p => t.startsWith(p)) || LEGACY.some(s => t.endsWith(' ' + s) || t === s);
  const order = [START_TAB, ...[cur, prev].flatMap(q => MAIN.map(([p]) => p + q.label)).filter(t => visible.has(t))];
  const requests = [];
  order.forEach((t, i) => requests.push({ updateSheetProperties: { properties: { sheetId: find(t).sheetId, index: i, hidden: false }, fields: 'index,hidden' } }));
  for (const t of tabs) if (!visible.has(t.title) && ours(t.title)) requests.push({ updateSheetProperties: { properties: { sheetId: t.sheetId, hidden: true }, fields: 'hidden' } });
  requests.push({ repeatCell: { range: { sheetId: find(START_TAB).sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 1 },
    cell: { userEnteredFormat: { textFormat: { bold: true, fontSize: 14 } } }, fields: 'userEnteredFormat.textFormat' } });
  requests.push({ repeatCell: { range: { sheetId: find(START_TAB).sheetId, startRowIndex: 1, endRowIndex: 2 },
    cell: { userEnteredFormat: { wrapStrategy: 'OVERFLOW_CELL' } }, fields: 'userEnteredFormat.wrapStrategy' } });
  requests.push({ repeatCell: { range: { sheetId: find(START_TAB).sheetId, startRowIndex: 3, startColumnIndex: 1, endColumnIndex: 2 },
    cell: { userEnteredFormat: { wrapStrategy: 'WRAP' } }, fields: 'userEnteredFormat.wrapStrategy' } });
  await sheets.api(':batchUpdate', 'POST', { requests });
  return { visible: order.length, hidden: requests.filter(r => r.updateSheetProperties && r.updateSheetProperties.properties.hidden).length };
}
