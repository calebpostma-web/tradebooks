// 📎 Receipts Q… (Caleb, Dec 17 2026): at the end of the quarter, every BMO and Amex purchase against the
// receipts on file, and the list of the ones with no receipt. Built from the same Bank / Amex rows as the tabs,
// so a purchase "has a receipt" when its Receipt column is filled: a scanned photo, an emailed receipt, the TDG
// invoice PDF, or Andrea's "I have the receipt" tick.
import { CATS } from './_bank.js';

// Money out that never has a receipt: card payments, payroll, CRA, owner money, sales, bank fees, insurance, property tax
export const NO_RECEIPT_EXPECTED = new Set(['amexPay', 'wages', 'andreaLoan', 'craTax', 'shareholder', 'tireSales', 'consulting', 'lawn', 'keepChange', 'bank', 'insurance', 'propTax', 'priorQuarter', 'hstSalesSplit']);
const r2 = n => Math.round(n * 100) / 100;
const label = k => (CATS[k] && CATS[k][0]) || '';

/** bRows / aRows: bankRows() / amexRows() output (with marks attached). Purchases dated start..end. */
export function receiptReport(bRows, aRows, start, end) {
  const out = { accounts: {}, missing: [], have: [] };
  const take = (rows, account) => {
    const a = out.accounts[account] = { purchases: 0, have: 0, missing: 0, missingTotal: 0 };
    for (const r of rows) {
      if (!r.lineId || !r.cells || !r.cells[0] || r.date < start || r.date > end) continue;
      const total = Number(r.cells[2]) || 0;
      const spent = account === 'AMEX' ? total : -total;   // a BMO purchase is money out; an Amex purchase is a charge
      if (!(spent > 0)) continue;
      if (!r.pick && (!r.cat || NO_RECEIPT_EXPECTED.has(r.cat))) continue;
      const item = { date: r.date, account, vendor: String(r.cells[1] || ''), amount: r2(spent),
        category: r.pick ? 'Not sorted yet' : label(r.cat), receipt: r.cells[3] || '' };
      a.purchases++;
      if (item.receipt) { a.have++; out.have.push(item); }
      else { a.missing++; a.missingTotal = r2(a.missingTotal + item.amount); out.missing.push(item); }
    }
  };
  take(bRows, 'BMO');
  take(aRows, 'AMEX');
  out.missing.sort((x, y) => y.amount - x.amount || x.date.localeCompare(y.date));
  out.have.sort((x, y) => x.date.localeCompare(y.date));
  const b = out.accounts.BMO, m = out.accounts.AMEX;
  out.total = { purchases: b.purchases + m.purchases, have: b.have + m.have, missing: b.missing + m.missing, missingTotal: r2(b.missingTotal + m.missingTotal) };
  return out;
}

export const RECEIPTS_TAB_OPTS = { cols: 12, money: [[3, 4], [11, 12]], widths: [[1, 80], [2, 320], [4, 210], [5, 230], [7, 80], [9, 120], [11, 110]] };

export function receiptsTabValues(q, rep, syncedAt) {
  const safe = v => (/^[=+\-@]/.test(String(v)) ? "'" + v : v);   // a vendor name is never read as a formula
  const side = [['BMO', rep.accounts.BMO], ['Amex', rep.accounts.AMEX], ['Both', rep.total]]
    .map(([n, a]) => [n, a.purchases, a.have, a.missing, a.missingTotal]);
  const rows = [];
  rows.push(['Receipts', q.label, '', '', '', `Updated ${syncedAt}.`]);
  rows.push(['', 'Every BMO and Amex purchase this quarter and whether a receipt is on file: a scanned photo, an emailed receipt, a TDG invoice, or the "I have the receipt" tick in the app. Card payments, payroll, CRA, owner money, bank fees, insurance and property tax are left out: they never have one.']);
  rows.push(['Date', 'Account', 'Vendor', 'Amount', 'Category', 'Receipt', '', 'Account', 'Purchases', 'Have a receipt', 'Missing', 'Missing total']);
  rows.push(['', '', rep.total.missing ? `NO RECEIPT YET: ${rep.total.missing} purchase${rep.total.missing === 1 ? '' : 's'}, biggest first` : 'Every purchase has a receipt.', rep.total.missingTotal || '', '', '', '', ...side[0]]);
  const list = rep.missing.map(i => [i.date, i.account === 'AMEX' ? 'Amex' : 'BMO', safe(i.vendor), i.amount, i.category, 'missing']);
  while (list.length < 2) list.push(['', '', '', '', '', '']);
  list[0] = [...list[0], '', ...side[1]];
  list[1] = [...list[1], '', ...side[2]];
  rows.push(...list);
  rows.push([]);
  rows.push(['', '', `HAVE A RECEIPT: ${rep.total.have}`]);
  for (const i of rep.have) rows.push([i.date, i.account === 'AMEX' ? 'Amex' : 'BMO', safe(i.vendor), i.amount, i.category, i.receipt]);
  return rows;
}
