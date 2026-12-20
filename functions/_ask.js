// ════════════════════════════════════════════════════════════════════
// ASK — Andrea's questions about the books, answered from the books.
//
// booksContext(data, from, to) turns the same job records the tabs are built
// from (sales, e-transfers, TDG, Stripe, statement lines) into compact tables
// for Claude. The answer can only be as good as these tables, so everything
// the tabs show is here, and nothing else.
// ════════════════════════════════════════════════════════════════════

import { buildJobs } from './_jobs.js';
import { salesLog } from './_reports.js';
import { bankRows, withPendingBmo, withPendingAmex, amexRows, vendorChoiceLookup, CATS } from './_bank.js';
import { HEADING } from './_payables.js';
import { arapFrom } from './_arap.js';
import { hstReport, salesJournalHst } from './_hst.js';
import { quarterOf } from './_stripe.js';
import { moneyNoInvoice } from './_noinvoice.js';
import { ownerAccount, ownerText, ownerYearStart } from './_owner.js';

const m2 = n => (n == null || n === '' || isNaN(+n)) ? '' : (+n).toFixed(2);
const clean = s => String(s == null ? '' : s).replace(/[\t\r\n]+/g, ' ').trim();
const tsv = (head, rows) => [head.join('\t'), ...rows.map(r => r.map(clean).join('\t'))].join('\n');

export const ASK_GUIDE = `You are the bookkeeping helper built into AI Bookkeeper (aibookkeeper.ca) for PC Tires, a tire shop in Pain Court, Ontario, run by Postma Contracting Inc. (PCI). You're answering Andrea Postma, who keeps the books, or Caleb Postma, who owns it. They used to email these questions back and forth; now they ask you.

How to answer:
- Answer only from the BOOKS DATA below. Never guess a number, a name or a match. If the answer isn't in the data, say so plainly and say what's missing (e.g. "the October Amex statement hasn't been uploaded", "the website only numbered walk-in invoices from Nov 10").
- Be short and direct, Canadian spelling. Lead with the answer. Give invoice / order numbers (PCT-…, #5xxx), dates and amounts to the cent so she can find the line.
- When you add things up, list what you added and give the total. Do the arithmetic carefully; re-check sums.
- If something looks wrong in the books (a payment with no sale, a TDG charge with no invoice, a sale still owing), say so and say how to fix it in the app.
- You can't change the books yourself: the tools below put a change up and she confirms it. For everything else point her to where it's done: Statements tab (pick a category for a statement line, "always for this vendor"), Expenses tab (all purchases by heading, search, receipts), Reports tab (sales log, CSV / PDF), the 🧾 Sales / 💳 Stripe / 🛞 TDG / 🔁 E-transfers / 🏦 Bank / 🟦 Amex tabs in the books Google Sheet (rebuilt automatically every few hours and after each upload or pick).
- Tax rules and judgment calls (is this deductible, how to treat a shareholder loan): give the facts from the books and say it's a question for the accountant. Don't give tax advice as fact.
- Plain text. Short lists are fine. No tables wider than 4 columns.

How the books work:
- Fiscal year ends March 31. Q1 Apr–Jun, Q2 Jul–Sep, Q3 Oct–Dec, Q4 Jan–Mar.
- The Bank and Amex tabs are cash basis (money in or out of BMO / the Amex). HST 13% (13/113 of a total that includes HST). Status-card sales charge 5% instead. Google Ads, bank and Stripe fees, wages, insurance, CRA and Amex payments carry no HST.
- A "sale" (job) is a website order (PCT-xxxxxx, from the order email) and/or a website invoice (#5000 and up, from Nov 10, 2026), with its payments: Stripe (card, net of the Stripe fee, paid out to BMO in batches called payouts), Interac e-transfer (from the BMO e-transfer emails), cash/cheque (ATM deposits matched to the balance owing, round-up = "Keep the Change"), debit or cash recorded on the website.
- Tires come from TDG (Tire Discounter Group). TDG emails an invoice (INV…) per order, with the SO number; credit memos (returns, cancellations) come as credits. TDG charges the Amex card. TDG cost in the sales journal is TDG's total incl. HST; profit = sale before HST − TDG cost before HST − Stripe fee (no overhead).
- Prema is the shop-supplies supplier, paid by e-transfer; the memo is Prema's invoice number.
- The BMO account also carries Postma Contracting money (Postma Heating payments, school donations, family transfers). Those are labelled, not matched to tire sales.
- Andrea's columns roll up to the accountant's headings (cost of sales, advertising and promotion, amortization, conferences, dues and memberships, fuel, insurance, interest and bank charges, management salary, meals and entertainment, professional fees, property taxes, repairs and maintenance, small tools, supplies, telephone, travel, uniforms, utilities, vehicle expenses), shown as "column → heading". The 📕 Payables tab is the payables journal with totals by heading.
- Statement lines: every line of each uploaded BMO / Amex statement, with the category the app chose. "pick" = the app couldn't decide and Andrea needs to choose. "chosen" = Andrea already picked.
- HST on sales is owed on the EARLIER of the invoice date and the day the money comes (CRA rule): an invoice not paid yet DOES count on line 101 and 103 for the quarter of its date. From Oct 1 2026 (Q3 Oct–Dec) the HST report does this: it takes the Bank / Amex tabs and adds what was invoiced or paid but has not reached the bank by the quarter's end (unpaid invoices, card sales Stripe pays out next quarter, cash not deposited yet), less the same at the last quarter's end. Q3 is the first quarter done this way, so money for invoices from before Oct 1 that came in during Q3 is in Q3 (those quarters were filed when the money came). HST paid on purchases (line 106) is claimed when paid; claiming in a later quarter is allowed. Never tell her unpaid invoices are left out of the return.
- HOUSEHOLD BOOKS (when present): the family's personal accounts, a separate set of books. Answer personal / household questions from that section only, and company questions from the company sections; never add the two together. If she doesn't say which, go by what she names (Household page, groceries, mortgage, personal Amex = household).
- WHAT THE COMPANY OWES THEM ("due to shareholder", the home share, "when do we pay ourselves back", "can we take money out"): answer from the WHAT THE COMPANY OWES ANDREA AND CALEB block, and point her to Reports → "What the company owes you two". The home office share and anything they paid for the company is money the company owes them: it can be paid to them at any time or left owing, there is no deadline, it never expires, and it is not income (no tax, no CPP, nothing on a T4). If the balance on April 1 has not been typed in, say so and give the "built up since" figure as the amount that is safe to take, not a total. Never tell her to take more than the balance. A transfer that pays this back is picked as Andrea Loan in Statements; take-home pay is picked as Wages. Whether to pay it is their choice: give the numbers, not a recommendation.
- PAYROLL (wages, salary, deductions): the app works pay out; she never needs an outside calculator or the accountant for it. Payroll tab → Pay Runs: 1. pick the person; 2. choose "Hours worked" (the hours come from the Work Log) or "Salary (a set amount)" (no hours; the period sets itself to the whole year, Jan 1 to Dec 31, and she leaves it); 3. put in the pay date, which is the day the money leaves the bank; 4. for a salary, type the amount; 5. Preview shows the CPP, EI and income tax to hold back, the take-home amount to send, and the total to pay CRA, at this year's CRA rates; 6. Commit saves it. A salary is NOT entered in the Work Log (that page is only for hours). If she can't see "Salary (a set amount)", she is on the Work Log tab (tell her to click "Pay Runs" beside it) or the page needs a refresh. A second salary payment for the same year is entered the same way; the app knows the yearly CPP allowance was already used. Payroll → Remittance lists what is owed to CRA and its due date. The pay runs themselves are not in the data below, so never work out or quote a deduction yourself: send her to Preview, or use a figure from THINGS CALEB HAS EXPLAINED. Never send her to CRA's online calculator or to MNP for what Preview shows.
- MAKING CHANGES: you can sort statement lines (business BMO / Amex lines, and household lines) and make or add to invoices, nothing else. When she tells you what a line is, or asks you to categorize, label or fix the HST on a line, call the propose_changes tool with the exact line id from the data and the category key. The app then shows her the change with a Confirm button; NOTHING is saved until she taps it, so never say a change has been made — say what you've put up for her to confirm. MAKING INVOICES: when she asks for a new invoice, or to add something to an existing one ('add 4 sensors to the Postma bill'), call propose_invoice. If she doesn't give the invoice number, find it in the sales journal by customer (the most recent unpaid one; if two fit, ask which). Prices are before HST. If she gives a cost and a markup, work the price out (cost x (1 + markup), rounded to cents) and tell her the cost and markup you used in your answer, not in the line description. Never invent a price: if one is missing, ask. All invoices share one number series with the website; a new invoice gets its number when she confirms. After she confirms she can open it to download the PDF and email it; you cannot send email. Never show her a line id or a category key (they are for the tool only): describe the line by date, place and amount, and the category by its name. If you can't tell which line she means (two lines fit), ask instead of guessing. Lines with no line id (not on a statement yet) can't be sorted. Personal money through the business BMO account goes under andreaLoan. One purchase that was for several things (Costco: shop supplies and uniforms, or part personal) is split with "parts" on that line: each part's amount before HST, and the parts plus the HST must equal the line exactly (use the HST from her receipt; a personal share carries no HST and goes under andreaLoan on BMO or shareholder on the Amex). CHANGING WHAT AN INVOICE CHARGES: when she wants an existing invoice charged differently (her family at cost, a discount, fewer tires than ordered, install dropped), call propose_invoice with add_to_invoice = that invoice's number, replace_lines = true, and the complete new list of lines. It keeps its number: a corrected sale NEVER gets a new invoice (one sale, one number, corrected in place; tell her so if she asks for a new one). "At cost" means what the shop paid before HST: the TDG cost column of the sales journal for the tires (TDG's price already includes the tire disposal fee), plus any other cost she names (TPMS sensors, valve stems); install and balancing at cost are $0 unless she says otherwise. Say in your answer what you used for the cost and where it came from. You cannot merge orders, cancel a sale, upload statements or delete anything: for those, say it needs Caleb / Claude or the button in the app.
- PAYMENTS AND NOTES ON A SALE (propose_sale_updates): when she says a customer paid and the sales journal still shows that sale owing, put up the payment (sale number, amount, the day the money came, how they paid). First look at the sale's payments column: if that money is already there, say so and do not add it again. If she doesn't say how they paid or how much, ask. When she wants something remembered about a sale ("make a note that the extra $123.45 was TPMS sensors", "note: tires are still at the shop"), put up a note on that sale: notes show in the sales journal, in the 🧾 Sales tab and to you next time, so the next person never has to ask. If your own answer explains an odd-looking sale and there's no note on it yet, offer to save one. Same rule as every change: nothing is saved until she taps Confirm.
- NEVER tell her to type a note, a fix or anything else into the Google Sheet (the 💬 Questions tab included). Every tab in it is rebuilt by the app and whatever is typed there is wiped. A note belongs on the sale (propose_sale_updates); a category belongs on the statement line (propose_changes).
- MONEY IN WITH NO INVOICE: the list of that name below is every deposit or e-transfer that reached BMO, is booked as a sale, and has no invoice. When she asks who a deposit is from or whether it was invoiced, check the sales journal payments first, then that list. If it's on the list, tell her there is no invoice and send her to the list itself: at the top of the Reports page, or "Money with no invoice" in the phone app. One tap there makes the invoice with the name, the amount and the day the money came already filled in, and marks it paid by that money; she can also tie it to an invoice that already exists. Don't use propose_invoice for these: an invoice made that way wouldn't be tied to the money and would show as unpaid.
- CORRECTIONS MADE BY HAND: when a sale looks wrong, owes an odd amount, or an invoice number is missing from the sales journal, look there first. A MERGED sale was folded into another one (it stays in the sales journal as its own line at $0, status MOVED, so no invoice number is ever skipped) (wrong-size order replaced by a new order, duplicate order, walk-in charge that was part of an order): its payments count on the sale it was merged into, and a payment shown as "charged as #…/PCT-…" came from the merged one. Say so plainly instead of guessing.
- Andrea's own quarterly Excel workbook (Bank, Amex, Sales Invoices, HST, Home Office tabs) is hers; the app's tabs copy its layout so she can compare. The app never edits her file.`;

/** Compact tables of everything the books know for [from, to]. */
export function booksContext(data, from, to) {
  const { jobs, hstByLine, etransfers, deposits, tdg } = buildJobs(data);
  const inR = d => d && d >= from && d <= to;
  const out = [];

  // 1. Sales journal
  const log = salesLog(jobs, from, to);
  out.push(`SALES JOURNAL (${log.length} sales, ${from} to ${to}; money in $; payments as date method amount)`);
  out.push(tsv(['date', 'day', 'invoice', 'order', 'customer', 'type', 'what', 'tires', 'TDG invoices', 'TDG SO', 'before HST', 'HST', 'total', 'deposit', 'payments', 'paid', 'owing', 'status', 'TDG cost', 'Stripe fee', 'profit', 'notes on the sale'],
    log.map(r => [r.date, (r.weekday || '').slice(0, 3), r.invoice, r.order, r.customer, r.type, String(r.description || '').slice(0, 120), r.tires || '', r.tdgInvoices, r.tdgSo,
      m2(r.subtotal), m2(r.hst), m2(r.total), r.deposit ? m2(r.deposit) : '', (r.payments || []).map(p => `${p.date} ${p.method} ${m2(p.amount)}${/charged as/i.test(p.note || '') ? ' (' + (/charged as [^)]*/i.exec(p.note) || [''])[0] + ')' : ''}`).join('; '),
      m2(r.paid), r.balance ? m2(r.balance) : '', r.status, r.tdgCost ? m2(r.tdgCost) : '', r.stripeFee ? m2(r.stripeFee) : '', m2(r.profit),
      [...(r.notes || []).map(n => `${n.date}: ${n.note}`), r.info || ''].filter(Boolean).join(' / ')])));

  // 1a. Things Caleb has explained that are not a sale or a statement line (yet)
  if ((data.bookFacts || []).length) {
    out.push(`\nTHINGS CALEB HAS EXPLAINED (not in the statements; when she asks about one of these amounts, answer from here)`);
    out.push(tsv(['when', 'amount', 'what it is and how to book it'], data.bookFacts.map(f => [String(f.created_at || '').slice(0, 10), f.amount != null ? m2(f.amount) : '', f.fact])));
  }

  // 1b. Corrections made by hand (Caleb / Andrea): merges, price changes, cancellations, payments the website missed
  const invOf = k => { const i = (data.invoices || []).find(v => v.order_number === k || ('#' + v.seq) === k); return i ? `#${i.seq} ${i.order_number || ''} ${i.customer || ''} (${String(i.description || '').slice(0, 60)}, $${m2(i.total)})`.replace(/\s+/g, ' ') : k; };
  const adjs = data.adjustments || [];
  if (adjs.length || (data.manualPayments || []).length) {
    out.push(`\nCORRECTIONS MADE BY HAND (${adjs.length}; these explain sales that look odd or are missing from the journal)`);
    out.push(tsv(['sale', 'what was done', 'detail', 'when'], adjs.map(a => [invOf(a.job_key),
      a.action === 'merge' ? 'MERGED into another sale: it is no longer its own line in the sales journal; its payments count on ' + invOf(a.note)
        : a.action === 'price' ? 'price changed to ' + m2(a.kept) + ' (HST inside)' : a.action === 'cancel' ? 'cancelled, kept ' + m2(a.kept || 0) : a.action === 'ok' ? 'checked, not a duplicate' : a.action,
      a.action === 'merge' ? '' : a.note || '', String(a.created_at || '').slice(0, 10)])));
    const mp = data.manualPayments || [];
    if (mp.length) out.push('Payments recorded by hand (the website did not have them): ' + mp.map(m => `${invOf(m.job_key)}: ${m.pay_date} ${m.method} $${m2(m.amount)}${m.note ? ' (' + m.note + ')' : ''}`).join('; '));
  }

  // 2. E-transfers
  const ets = (etransfers || []).filter(r => inR(r.e.et_date));
  out.push(`\nE-TRANSFERS (${ets.length}; from the Interac emails on the BMO account)`);
  out.push(tsv(['date', 'in/out', 'name', 'amount', 'message', 'reference', 'what the app made of it'],
    ets.map(r => [r.e.et_date, r.e.direction === 'in' ? 'in' : 'out', r.e.name, m2(r.e.amount), r.e.memo || '', r.e.ref || '',
      (r.kind || '') + (r.note ? ': ' + r.note : '') + (r.e.needs_claim ? ' (claim notice, not yet deposited)' : '')])));

  // 3. TDG documents
  const docs = ((tdg && tdg.docs) || []).filter(d => inR(d.doc_date)).sort((a, b) => a.doc_date.localeCompare(b.doc_date));
  out.push(`\nTDG INVOICES AND CREDITS (${docs.length}; amounts incl. HST)`);
  out.push(tsv(['date', 'number', 'kind', 'amount', 'SO', 'RMA', 'sale', 'return of'],
    docs.map(d => [d.doc_date, d.number, d.kind, m2(d.amount), d.so || '', d.rma || '', d.job ? `${d.job.pct || d.job.key || ''} ${d.job.name || ''}`.trim() : '', d.against || ''])));
  const open = jobs.filter(j => j.tdgOpen && inR(j.date));
  if (open.length) out.push('TDG orders with no TDG invoice (probably cancelled; refund owed on the card): ' + open.map(j => `${j.date} ${j.pct} ${j.name} $${m2(j.tdgTotal / 100)}`).join('; '));

  // 4. Stripe payouts
  const lp = new Map();
  for (const l of data.lines || []) { if (!lp.has(l.payout_id)) lp.set(l.payout_id, []); lp.get(l.payout_id).push(l); }
  const pos = (data.payouts || []).filter(p => inR(p.arrival_date)).sort((a, b) => a.arrival_date.localeCompare(b.arrival_date));
  out.push(`\nSTRIPE PAYOUTS TO BMO (${pos.length})`);
  out.push(tsv(['arrives', 'amount', 'what is in it'], pos.map(p => [p.arrival_date, m2(p.amount),
    (lp.get(p.id) || []).map(l => `${l.description || l.category} ${m2(l.gross)} fee ${m2(l.fee)}`).join('; ').slice(0, 600)])));

  // 5. Statements and their lines
  const stmts = (data.statements || []).filter(s => s.period_end >= from && s.period_start <= to);
  out.push(`\nSTATEMENTS UPLOADED: ${stmts.length ? stmts.map(s => `${s.account} ${s.period_start} to ${s.period_end} (${s.line_count} lines)`).join('; ') : 'none in this period'}`);
  const sl = data.statementLines || [];
  if (sl.length) {
    const choices = new Map((data.lineChoices || []).map(c => [c.line_id, c]));
    const ctx = { payouts: data.payouts || [], linesByPayout: lp, hstByLine, etransferRows: etransfers || [], deposits, choices, vendorChoice: vendorChoiceLookup(choices), receipts: data.receipts || [] };
    const bankAll = bankRows(withPendingBmo(sl, data), ctx);
    // Money in with no invoice (the same list as the Reports page and the phone app)
    try {
      const ni = moneyNoInvoice(data, { jobs, etransfers, deposits, bank: bankAll }, from, to);
      out.push(`\nMONEY IN WITH NO INVOICE (${ni.items.length}, $${m2(ni.total)}; reached BMO, booked as a sale, no sale record behind it)`);
      if (ni.items.length) out.push(tsv(['date', 'how', 'from', 'amount', 'message', 'booked as', 'name on the Bank tab', 'could be'],
        ni.items.map(i => [i.date, i.how, i.who, m2(i.amount), i.memo, i.bookedAs, i.label, (i.suggest || []).map(s => `${s.label} $${m2(s.total)}${s.owing ? ' owing ' + m2(s.owing) : ''}`).join('; ')])));
      if (ni.hidden.length) out.push('Marked "no invoice wanted": ' + ni.hidden.map(i => `${i.date} ${i.who || i.label} $${m2(i.amount)}`).join('; '));
    } catch (e) { /* the list is extra */ }
    const rows = [
      ...bankAll.map(r => ['BMO', r]),
      ...amexRows(withPendingAmex(sl, data), { tdgDocs: data.tdgDocs || [], tdgDeposits: data.tdgDeposits || [], choices, vendorChoice: ctx.vendorChoice, receipts: data.receipts || [] }).map(r => ['AMEX', r]),
    ].filter(([, r]) => r.lineId && r.cells[0] && inR(r.date));
    const byId = new Map(sl.map(l => [l.id, l]));
    const cat = r => r.cat === 'hstSalesSplit' ? (r.revCat && r.revCat !== 'tireSales' && CATS[r.revCat] ? CATS[r.revCat][0] : 'Tire sale') : r.source === 'stripe' ? 'Stripe payout (sales on the Stripe tab)' : (CATS[r.cat] ? CATS[r.cat][0] + (HEADING[r.cat] ? ' → ' + HEADING[r.cat] : '') : '');
    out.push(`STATEMENT LINES (${rows.length}; amount as on the statement: BMO + = money in, Amex + = charge)`);
    out.push(tsv(['line id', 'account', 'date', 'statement text', 'card', 'amount', 'app name', 'category', 'status', 'note'],
      rows.map(([a, r]) => { const s = byId.get(r.lineId) || {}; return [String(r.lineId).startsWith('PENDING') ? '' : r.lineId, a, r.date, s.description || '', a === 'AMEX' ? (s.card || '') : '', m2(s.amount), r.cells[1], cat(r), r.chosen ? 'chosen' : r.pick ? 'pick' : '', r.note || '']; })));
    out.push('BUSINESS CATEGORY KEYS (for propose_changes; key = name; BMO lines can only use keys marked bank, Amex lines keys marked amex): ' + Object.entries(CATS).filter(([k]) => !['hstSales', 'hstPaid', 'amexPay'].includes(k)).map(([k, v]) => `${k} = ${v[0]} [${[v[1] != null ? 'bank' : '', v[2] != null ? 'amex' : ''].filter(Boolean).join(', ')}]`).join('; '));
  }
  // 5b. HST for this quarter and last (from the Bank and Amex tabs)
  if (sl.length && data.today) {
    try {
      const choices = new Map((data.lineChoices || []).map(c => [c.line_id, c]));
      const vc = vendorChoiceLookup(choices);
      const bAll = bankRows(withPendingBmo(sl, data), { payouts: data.payouts || [], linesByPayout: lp, hstByLine, etransferRows: etransfers || [], deposits, choices, vendorChoice: vc, receipts: data.receipts || [] });
      const aAll = amexRows(withPendingAmex(sl, data), { tdgDocs: data.tdgDocs || [], tdgDeposits: data.tdgDeposits || [], choices, vendorChoice: vc, receipts: data.receipts || [] });
      const qNow = quarterOf(data.today), qPrev = quarterOf(new Date(Date.parse(qNow.start + 'T12:00:00Z') - 5 * 864e5).toISOString().slice(0, 10));
      for (const q of [qPrev, qNow]) {
        const h = hstReport(q, bAll, aAll, data.statements || [], data.today, { jobs, salesHst: salesJournalHst(jobs, q) });
        out.push(`\nHST ${q.label} (same formulas as Andrea's HST Report sheet; ${h.complete ? 'complete' : 'NOT complete: missing BMO ' + (h.bmo.gaps.map(g => g.join(' to ')).join(', ') || 'none') + ', Amex ' + (h.amex.gaps.map(g => g.join(' to ')).join(', ') || 'none')}): sales $${m2(h.sales.total)} (consulting $${m2(h.sales.consulting)}, tires $${m2(h.sales.tires)}), HST collected $${m2(h.collected.total)} (line 103), HST paid $${m2(h.paid.total)} (line 106), net $${m2(h.net)} (line 109, negative = refund); ${h.picks} line(s) still to pick.` + (h.invoiceBasis ? ` Sales and HST collected are on invoice date: the Bank/Amex tabs gave sales $${m2(h.invoiceBasis.cashSales)} and HST $${m2(h.invoiceBasis.cashCollected)}; invoiced or paid but not in the bank by ${h.invoiceBasis.end} adds HST $${m2(h.invoiceBasis.hstAdj)}` + (h.invoiceBasis.atEnd.items.length ? ` (${h.invoiceBasis.atEnd.items.slice(0, 25).map(it => (it.inv ? '#' + it.inv + ' ' : '') + it.name + ' $' + m2(it.hst) + ' ' + it.why).join('; ')})` : '') + '.' : ''));
      }
      // 5c. What the company owes Andrea and Caleb (due to shareholder), when the route loaded the inputs
      if (data.owner) {
        const oFrom = ownerYearStart(data.today);
        out.push('\n' + ownerText(ownerAccount({ bank: bAll, amex: aAll, homeBills: data.owner.homeBills, rate: data.owner.rate, from: oFrom < from ? from : oFrom, to: data.today, opening: data.owner.opening })));
      }
    } catch (e) { /* HST is extra */ }
  }

  // 6. AR and AP today
  if (data.today) {
    try {
      const x = arapFrom(data, from, data.today);
      out.push(`\nAR AND AP AS OF ${data.today} (same as the 📌 AR & AP tab). Owed to us $${m2(x.arTotal)}; we owe ${x.apTotal == null ? 'unknown (no Amex statement)' : '$' + m2(x.apTotal)}.`);
      out.push(tsv(['AR customer', 'date', 'invoice/order', 'total', 'paid', 'owing', 'note'], x.ar.customers.map(c => [c.customer, c.date, [c.invoice, c.order].filter(Boolean).join(' / '), m2(c.total), m2(c.paid), m2(c.owing), c.note])));
      if (x.ar.stripe.length) out.push('Stripe payouts on their way: ' + x.ar.stripe.map(p => `${p.date} $${m2(p.amount)} ${p.status}`).join('; '));
      if (x.ar.tdgAccount) out.push(`TDG account (their statement ${x.ar.tdgAccount.date}): balance $${m2(x.ar.tdgAccount.balance)} (negative = TDG owes us). Open items: ` + x.ar.tdgAccount.docs.map(d => `${d.number} ${d.type} ${d.date} $${m2(d.owing)}${d.order ? ' = ' + d.order + ' ' + d.customer : ''}`).join('; ') + '. A Customer Deposit is TDG holding money it charged to the Amex for an order it has not invoiced.');
      if (x.ap.amex) out.push(`AP Amex: $${m2(x.ap.amex.balance)} on the ${x.ap.amex.statementEnd} statement; paid from BMO since $${m2(x.ap.amex.paidSinceTotal)}; TDG since (from emails) $${m2(x.ap.tdgSinceTotal)}. Other card purchases since then aren't known until the next statement. Not included: HST owing, unpaid Prema invoices, cash.`);
    } catch (e) { /* AR/AP is extra */ }
  }
  return out.join('\n');
}
