// ════════════════════════════════════════════════════════════════════
// BANK + AMEX TABS (Phase 4b)
//
// Turns uploaded statement lines into rows in Andrea's own Bank and Amex
// layouts (same columns as her quarterly workbook), using everything the app
// already knows:
//   BMO  Stripe payout      → the payout row + one row per sale inside it (_stripe.js)
//        e-Transfer         → the e-transfer email: who, which sale, Prema invoice
//        deposits           → matched to a sale's open balance (_jobs.js)
//        fees, Amex bill    → fixed rules
//   AMEX TDG charge         → TDG's own invoice / credit memo (_tdg.js)
//        payment            → AMEX Payment
//   both other purchases    → Andrea's habits (VENDOR_RULES), else flagged for her to pick
// Her own picks (line_choices) always win.
// ════════════════════════════════════════════════════════════════════

import { bankRowsForPayout, shortDate } from './_stripe.js';

const r2 = n => Math.round(n * 100) / 100;
const hst13 = total => r2(total * 13 / 113);

// Category keys → column (0-based) in each layout. Columns follow her Q3 workbook.
export const CATS = {
  //            label shown in the app                     Bank  Amex
  hstSales:   ['HST on sales',                              4,    4],
  consulting: ['Consulting revenue',                        5,    5],
  lawn:       ['Lawn Care Revenue',                         6,    6],
  tireSales:  ['Tires Sales and Install',                   7,    7],   // Amex: "Other Revenue"
  keepChange: ["Other Revenue, 'Keep the Change'",          8,    7],
  hstPaid:    ['HST paid on expenses',                      10,   9],
  amexPay:    ['Amex payment',                              11,   10],
  stripeFee:  ['Stripe Bank Fee',                           12,   16],
  advert:     ['Advertisement',                             13,   30],
  wages:      ['Wages',                                     14,   null],
  andreaLoan: ['Andrea Loan',                               15,   null],
  water:      ['Supplies: water bottles',                   16,   22],
  conference: ['Conferences',                               17,   11],
  travel:     ['Travel',                                    18,   33],
  dues:       ['Dues & Memberships',                        19,   12],
  fuel:       ['Fuel',                                      20,   13],
  insurance:  ['Insurance',                                 21,   14],
  vehicle:    ['Vehicle Repairs / Maintenance',             22,   15],
  bank:       ['Interest & Bank charges',                   23,   16],
  meals:      ['Meals & Entertainment',                     24,   17],
  prof:       ['Professional Fees (Legal & Accounting)',    25,   18],
  propTax:    ['Property taxes',                            26,   20],
  repairs:    ['Repairs & Maintenance',                     27,   21],
  smallTools: ['Small Tools',                               28,   23],
  equipment:  ['Equipment',                                 29,   31],
  shopSupply: ['Supplies for the tire shop',                30,   25],
  telephone:  ['Telephone, Internet',                       31,   28],
  craTax:     ['Canada Revenue Agency tax',                 32,   null],
  uniforms:   ['Uniforms',                                  33,   29],
  utilities:  ['Utilities',                                 34,   34],
  tiresCogs:  ['TIRES purchased (Materials COGS)',          30,   19],   // Bank: shop supplies column
  waiting:    ['Supplies for waiting room',                 16,   22],
  general:    ['Supplies – general / office',               16,   24],
  parts:      ['Parts for tires / shop',                    30,   26],
  onlineAds:  ['Online advertisement (Google Ads)',         13,   32],
  rental:     ['Rental',                                    null, 35],
  shareholder:['Shareholder (not a business expense)',      null, 36],
  assets:     ['Assets',                                    29,   37],
  // No column on either tab: money that reached the bank in this quarter but was already reported (and its HST
  // remitted) in the one before. Set by hand from Andrea's own workbook; not offered in the picker.
  priorQuarter: ['Already reported in an earlier quarter',  null, null],
};
const NO_HST = new Set(['amexPay', 'wages', 'andreaLoan', 'bank', 'craTax', 'onlineAds', 'insurance', 'shareholder', 'propTax']);

export const BANK_HEADER = ['Date', 'Name', 'Total', 'Receipt', 'HST on sales', 'Consulting revenue', 'Lawn Care Revenue', 'Tires Sales and Install',
  "Other Revenue, 'Keep the Change'", '', 'HST paid on expenses', 'Amex payment', 'Stripe Bank Fee', 'Advertisement', 'Wages', 'Andrea Loan',
  'Supplies: water bottles,', 'Conferences', 'Travel', 'Dues & Memberships', 'Fuel', 'Insurance', 'Vehicle Repairs', 'Interest & Bank charges',
  'Meals & Entertainment', 'Professional Fees (Legal & Accounting, ', 'Property taxes', 'Repairs & Maintenance', 'Small Tools', 'Equipment',
  'Supplies (tire shop supplies)', 'Telephone', 'Canadian Revenue Agency Tax', 'Uniforms', 'Utilities'];
export const AMEX_HEADER = ['Date', 'Name', 'Total', 'Receipt', 'HST on sales', 'Consulting revenue', 'Lawn Care Revenue', 'Other Revenue', '',
  'HST paid on expenses', 'AMEX Payment', 'Conferences', 'Dues & Memberships (Apple storage, AI, Name-Cheap', 'Fuel', 'Insurance',
  'Vehicle Repairs / Maintenance', 'Interest & Bank charges', 'Meals & Entertainment', 'Professional Fees (Legal & Accounting)',
  'TIRES purchased by Customer Inventory  - Materials COGS', 'Property taxes', 'Repairs & Maintenance, Waiting room, storage shop',
  'Supplies for Waiting room (snacks,drinks for customers)', 'Small Tools',
  'Supplies- General (office, cleaning), Office (cell phone, monitor, stripe terminal)',
  'Supplies for Tire Shop - Wheel weights, beads, sealer, mounting compound, Xtra-seal, valve stem, wax etc',
  'Parts for Tires/shop - (TPMS sensors, lug nuts, shut off valve, wheel balance cone)', 'For Job: Parks Greenhouse', 'Telephone, Internet',
  'Uniforms', 'Advertisement (not including online)', 'Equipment', 'Online Advertisement (google ads)', 'Travel', 'Utilities', 'Rental',
  'Shareholder ', 'Assets'];
const NOTE_COL = 39;   // column AN, past her last column in both layouts

// Andrea's habits from her Q2 and Q3 workbooks. First match wins.
// `pick: true` = it varies by what was bought, so it's a suggestion she confirms.
export const VENDOR_RULES = [
  { re: /GOOGLE \*?ADS|GOOGLE ADS/, name: 'Google Ads', cat: 'onlineAds' },
  { re: /\bPREMA\b/, name: null, cat: 'shopSupply' },   // install supplies (Caleb, Dec 7): a scanned Prema bill needs no pick
  { re: /APPLE\.COM|ANTHROPIC|CLAUDE\.AI|OPENAI|CHATGPT|NAMECHEAP|GOOGLE \*(GSUITE|WORKSPACE|GOOGLE ONE)/, name: null, cat: 'dues' },
  { re: /BELL MOBILITY|BELL CANADA|ROGERS|TELUS|FIDO|KOODO|FREEDOM MOB|TSI INTERNET|VOIP/, name: null, cat: 'telephone' },
  { re: /PETRO-?CANADA|SHELL|ESSO|PIONEER|ULTRAMAR|HUSKY|SUNOCO|MOBIL|FLYING J|ONROUTE|GAS BAR|TRUCK STOP|CENTRAL ONTARIO FS|1220130 ONTARIO|FAS GAS|CIRCLE K/, name: null, cat: 'fuel' },
  { re: /LINKS OF KENT - REST|DOMINO|MCDONALD|TIM HORTON|WENDY|BARBURRITO|CENTRO WOOD|TAVERN|PIZZA|SUBWAY|A&W|HARVEY|STARBUCKS|RESTAURANT|GRILL|KITCHEN|BURGER|SUSHI|SHAWARMA|EAST SIDE MARIO|BOSTON PIZZA|MONTANA|KELSEY|SWISS CHALET/, name: null, cat: 'meals' },
  { re: /GIANT TIGER|MARK'?S|WORKWEAR|WORK WEAR/, name: null, cat: 'uniforms' },
  { re: /SUDS|CAR WASH|JIFFY LUBE|MIDAS|MR\.? LUBE|KAL TIRE/, name: null, cat: 'vehicle' },
  { re: /STAPLES|STRIPE TERMINAL|BEST BUY/, name: null, cat: 'general' },
  { re: /INSURANCE|INTACT|AVIVA|ECONOMICAL|WAWANESA|CO-?OPERATORS/, name: null, cat: 'insurance' },
  { re: /HYDRO ONE|ENTEGRUS|ENBRIDGE|UNION GAS|PUC|WATER/, name: null, cat: 'utilities' },
  { re: /AMZN|AMAZON/, name: 'Amazon', cat: 'parts', pick: 'Amazon: depends on what was ordered (shop parts, shop supplies, office, waiting room, meals).' },
  { re: /CANADIAN TIRE/, name: 'Canadian Tire', cat: 'smallTools', pick: 'Canadian Tire: depends on what was bought (small tools, shop supplies, fuel at the gas bar, waiting room).' },
  { re: /HOME DEPOT|LOWE'?S|RONA|HOME HARDWARE/, name: null, cat: 'repairs', pick: 'Hardware store: repairs & maintenance, small tools or shop supplies?' },
  { re: /DOLLARAMA|DOLLAR TREE/, name: 'Dollarama', cat: 'general', pick: 'Dollarama: office/cleaning supplies or waiting room?' },
  { re: /RAY-?MAC|NAPA|PART SOURCE|PARTSOURCE|LORDCO|UAP/, name: null, cat: 'shopSupply', pick: 'Parts store: tire shop supplies, parts, or vehicle repairs?' },
  { re: /COSTCO/, name: 'Costco', cat: 'waiting', pick: 'Costco: membership (dues), waiting room supplies, or personal?' },
];

function vendorName(desc) {
  return desc.replace(/^(Debit Card Purchase|Point of Sale|POS Purchase|Bill Payment|Pre-authorized Debit),?\s*/i, '')
    .replace(/\s*\|.*$/, '').replace(/\s+#?\d{3,}.*$/, '').replace(/\*.*$/, '').trim()
    .toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
}

/** A row with category amounts. total: signed as on her tab (Bank: + in / − out; Amex: + charge / − credit). */
function rowFor(layout, date, name, total, cat, opts = {}) {
  const cells = new Array(38).fill('');
  cells[0] = date; cells[1] = name; cells[2] = total; cells[3] = opts.receipt || '';
  const col = c => CATS[c] && CATS[c][layout === 'bank' ? 1 : 2];
  // Expense amounts are positive on her tabs; a refund of an expense is negative.
  const mag = layout === 'bank' ? -total : total;   // bank: money out (−) is a positive expense
  if (cat === 'hstSalesSplit') {                     // money in from a sale
    const hst = opts.hst != null ? opts.hst : hst13(total);
    cells[col('hstSales')] = hst;
    cells[col(opts.revCat || 'tireSales')] = r2(total - hst - (opts.keepChange || 0));
    if (opts.keepChange) cells[col('keepChange')] = opts.keepChange;
  } else if (opts.parts && opts.parts.length > 1) {   // one purchase across several columns, one HST
    const hst = opts.hst != null ? opts.hst : hst13(mag);
    const sign = mag < 0 ? -1 : 1;
    if (hst) cells[col('hstPaid')] = r2(sign * Math.abs(hst));
    let left = r2(mag - (hst ? sign * Math.abs(hst) : 0));
    opts.parts.forEach((p, i) => {
      const c = col(p.category); if (c == null) return;
      const v = i === opts.parts.length - 1 ? left : r2(sign * p.amount);   // the last part takes any cent of rounding
      cells[c] = r2((+cells[c] || 0) + v); left = r2(left - v);
    });
  } else if (cat && col(cat) != null) {
    const hst = opts.hst != null ? opts.hst : (NO_HST.has(cat) ? 0 : hst13(mag));
    if (hst) cells[col('hstPaid')] = hst;
    cells[col(cat)] = r2(mag - hst);
  }
  return { cells, note: opts.note || '', pick: !!opts.pick, cat, revCat: cat === 'hstSalesSplit' ? (opts.revCat || 'tireSales') : null, parts: opts.parts && opts.parts.length > 1 ? opts.parts : undefined };
}

/**
 * A split pick (one purchase across several columns). line: { account, amount }. parts: [{category, amount}]
 * (before HST, positive). hstMode: 'auto' | 'none' | dollars. Returns { ok, parts, hst } or { ok:false, error }.
 */
export function checkParts(line, parts, hstMode) {
  if (!Array.isArray(parts) || parts.length < 2 || parts.length > 8) return { ok: false, error: 'A split needs 2 to 8 parts.' };
  const bank = line.account !== 'AMEX';
  const mag = Math.abs(line.amount);
  const purchase = bank ? line.amount < 0 : line.amount > 0;
  if (!purchase) return { ok: false, error: 'Only a purchase (money out, or a card charge) can be split.' };
  const out = [];
  for (const p of parts) {
    const c = CATS[p && p.category], amt = r2(+((p && p.amount) || 0));
    if (!c || ['hstSales', 'hstPaid', 'tireSales', 'consulting', 'lawn', 'keepChange', 'priorQuarter'].includes(p.category)) return { ok: false, error: `"${p && p.category}" can't be part of a split.` };
    if (c[bank ? 1 : 2] == null) return { ok: false, error: `"${c[0]}" has no column on the ${bank ? 'Bank' : 'Amex'} tab.` };
    if (!(amt > 0)) return { ok: false, error: 'Each part needs an amount.' };
    out.push({ category: p.category, amount: amt });
  }
  const hst = hstMode === 'none' ? 0 : hstMode && hstMode !== 'auto' && isFinite(+hstMode) ? r2(+hstMode) : hst13(mag);
  const sum = r2(out.reduce((a, p) => a + p.amount, 0));
  if (Math.abs(r2(sum + hst) - mag) > 0.011) return { ok: false, error: `The parts ($${sum.toFixed(2)}) plus HST ($${hst.toFixed(2)}) come to $${r2(sum + hst).toFixed(2)}, not $${mag.toFixed(2)}.` };
  return { ok: true, parts: out, hst };
}
export function partsLabel(parts) { return (parts || []).map(p => `${CATS[p.category] ? CATS[p.category][0] : p.category} $${(+p.amount).toFixed(2)}`).join(' + '); }

const daysApart = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);

function applyChoice(layout, line, choice, fallbackName) {
  if (!choice) return null;
  let hst;
  if (choice.hst_mode === 'none') hst = 0;
  else if (choice.hst_mode && choice.hst_mode !== 'auto' && !isNaN(+choice.hst_mode)) hst = +choice.hst_mode;
  const total = line.amount;
  const cat = choice.category;
  let parts = null;
  try { parts = choice.parts ? JSON.parse(choice.parts) : null; } catch (e) { parts = null; }
  if (Array.isArray(parts) && parts.length > 1) {
    const r = rowFor(layout, line.line_date, choice.name || fallbackName, total, parts[0].category, { hst, parts });
    r.note = 'Andrea split it: ' + partsLabel(parts) + (choice.note ? '. ' + choice.note : '');
    r.chosen = true; r.hstByHand = hst != null;
    return r;
  }
  const isSale = ['tireSales', 'consulting', 'lawn', 'keepChange'].includes(cat) && ((layout === 'bank' && total > 0) || (layout === 'amex' && total < 0));
  const r = isSale
    ? rowFor(layout, line.line_date, choice.name || fallbackName, total, 'hstSalesSplit', { revCat: cat, hst })
    : rowFor(layout, line.line_date, choice.name || fallbackName, total, cat, { hst });
  r.note = 'Andrea picked: ' + (CATS[cat] ? CATS[cat][0] : cat) + (choice.note ? '. ' + choice.note : '');
  r.chosen = true; r.hstByHand = hst != null;
  return r;
}

// ── BMO ─────────────────────────────────────────────────────────────

/**
 * ctx: { payouts, linesByPayout, hstByLine, etransferRows, deposits (Map lineId→{job,keepChange}), choices (Map) }
 * Returns { rows: [{cells, note, pick, lineId}], checks }
 */
export function bankRows(lines, ctx) {
  const out = [];
  const usedEt = new Set(), usedPo = new Set();
  for (const l of lines) {
    const D = l.description.toUpperCase();
    const amt = l.amount, date = l.line_date;
    const push = r => { r.lineId = l.id; r.date = date; out.push(r); };
    const choice = ctx.choices.get(l.id);
    // 0. A scanned receipt not on a statement yet (debit), or paid in cash
    if (l.rcpt) { push(receiptRow('bank', l, ctx)); continue; }
    // 1. Stripe payout → payout row + its sales
    if (/STRIPE/.test(D) && amt > 0) {
      const po = ctx.payouts.find(p => !usedPo.has(p.id) && Math.round(p.amount) === Math.round(amt * 100) && Math.abs(daysApart(p.arrival_date, date)) <= 4);
      if (po) {
        usedPo.add(po.id);
        const { rows, check } = bankRowsForPayout(po, ctx.linesByPayout.get(po.id) || [], ctx.hstByLine);
        // One line per payout (Andrea, Dec 7: "a Stripe tab so that my BMO tab does not have to
        // list all the Stripe transactions"). The sales inside it are on the 💳 Stripe tab;
        // here their HST, sales and fees are added up so the columns still balance.
        const kids = rows.slice(1);
        const cells = rows[0].cells.slice(); while (cells.length < 38) cells.push('');
        cells[0] = date;
        const sales = kids.filter(k => k.cells[4] !== '' || k.cells[7] !== '').length;
        cells[1] = `Stripe payout (${sales} sale${sales === 1 ? '' : 's'})`;
        cells[3] = 'Stripe tab';
        for (const c of [4, 7, 8, 12]) {
          const t = kids.reduce((a, k) => a + (typeof k.cells[c] === 'number' ? Math.round(k.cells[c] * 100) : 0), 0);
          cells[c] = t ? t / 100 : '';
        }
        const flagged = kids.filter(k => k.note && !/^Sale taxed at/.test(k.note)).length;
        const inCols = Math.round(((+cells[4] || 0) + (+cells[7] || 0) + (+cells[8] || 0) - (+cells[12] || 0)) * 100);
        const rest = Math.round(amt * 100) - inCols;
        const restNote = rest ? ` $${(Math.abs(rest) / 100).toFixed(2)} of it is ${rest > 0 ? 'not a sale' : 'taken back'} (Stripe minimum balance or adjustment): see the Stripe tab.` : '';
        push({ cells, note: (check.ok ? '' : check.detail + ' ') + 'Each sale is on the 💳 Stripe tab.' + restNote + (flagged ? ` ${flagged} line(s) there have a note to check.` : ''), pick: false, source: 'stripe' });
        continue;
      }
      push(rowFor('bank', date, 'Stripe payout', amt, null, { note: 'Stripe payout not found in Stripe yet: the next sync fills in the sales.', pick: true }));
      continue;
    }
    if (choice) { push(applyChoice('bank', l, choice, vendorName(l.description))); continue; }
    // 2. e-Transfers
    if (/E-?TRANSFER/.test(D) && !/FEE/.test(D) && !(ctx.deposits.get(l.id) || {}).tied) {
      const dir = /RECEIVED|DEPOSIT/.test(D) || amt > 0 ? 'in' : 'out';
      const cands = ctx.etransferRows.filter(r => !usedEt.has(r) && r.e.direction === dir && r.kind !== 'notice'
        && Math.abs(r.e.amount - Math.abs(amt)) < 0.005 && daysApart(r.e.et_date, date) >= -1 && daysApart(r.e.et_date, date) <= 5)
        .sort((a, b) => Math.abs(daysApart(a.e.et_date, date)) - Math.abs(daysApart(b.e.et_date, date)));
      const r = cands[0];
      if (r) {
        usedEt.add(r);
        const e = r.e, n0 = out.length;
        if (r.kind === 'sale' && r.job) {
          const j = r.job;
          const keep = r.keepCents > 0 ? r2(r.keepCents / 100) : j.balance < 0 && -j.balance <= 500 ? r2(-j.balance / 100) : 0;   // rounded up (cents)
          const rate = j.subtotal ? j.hst / j.subtotal : 0.13;
          const net = Math.abs(amt) - keep;
          const hst = r2(net - net / (1 + rate));
          push(rowFor('bank', date, `E-transfer from ${title(e.name)} ${j.pct || ''}${j.invoiceNo ? ' #' + j.invoiceNo : ''}`.replace(/\s+/g, ' ').trim(), amt, 'hstSalesSplit',
            { hst, keepChange: keep, note: r.note }));
        } else if (r.kind === 'refund' && r.job) {
          const j = r.job, rate = j.subtotal ? j.hst / j.subtotal : 0.13;
          const hst = r2(amt - amt / (1 + rate));            // amt is negative: takes back the sale and its HST
          push(rowFor('bank', date, `Refund to ${title(e.name)} ${j.pct || ''}`.trim(), amt, 'hstSalesSplit', { hst, note: r.note + (e.memo ? ' (' + e.memo + ')' : '') }));
        } else if (r.kind === 'tip') {
          // A tip sent to the business account: the money is here, but it belongs to whoever did the work.
          // Not a sale and no HST; it sits in Andrea Loan (owed to them) like a tip inside a cash deposit.
          push(rowFor('bank', date, `Tip from ${title(e.name)}${e.memo ? ' (' + e.memo + ')' : ''}: not the shop's money`, amt, 'andreaLoan',
            { note: 'A tip for whoever did the work. Not a sale, no HST. It came into the business account, so it is owed to them.' }));
        } else if (r.kind === 'prema') {
          push(rowFor('bank', date, `E-transfer to Prema South-Central Ontario${e.memo ? ' ' + e.memo : ''}`, amt, 'shopSupply', { note: r.note }));
        } else if (r.kind === 'owner' && /PAYROLL|WAGE|PAY PERIOD|BOOK ?KEEPING/i.test(e.memo || '')) {
          push(rowFor('bank', date, `Payroll to ${title(e.name)}`, amt, 'wages', { note: e.memo }));
        } else {
          const label = `E-transfer ${dir === 'in' ? 'from' : 'to'} ${title(e.name)}${e.memo ? ' (' + e.memo + ')' : ''}`;
          const vc = ctx.vendorChoice(e.name);
          const rule = matchRule(e.name);
          if (vc) push(applyChoice('bank', l, vc, label));
          else if (rule && !rule.pick) push(rowFor('bank', date, label, amt, rule.cat, {}));
          else if (dir === 'in' && /ANDREA\s+POSTMA|CALEB\s+POSTMA/i.test(e.name)) push(rowFor('bank', date, label, amt, 'andreaLoan', { pick: true, note: 'Money from Andrea or Caleb: a loan to the company or a correction, not a sale. Confirm, or pick what it was.' }));
          else if (dir === 'in') push(rowFor('bank', date, label, amt, 'hstSalesSplit', { pick: true, note: 'No sale found for this e-transfer. Put in as a tire sale for now: confirm, or pick what it was.' }));
          else push(rowFor('bank', date, label, amt, null, { pick: true, note: 'Pick a category.' }));
        }
        // Which e-transfer email this line is, and the sale it paid: used by the "money in with no invoice" list
        for (const x of out.slice(n0)) { x.et = e; if (r.job && (r.kind === 'sale' || r.kind === 'refund')) x.job = r.job; if (r.noInvoice) x.noInvoice = true; }
        continue;
      }
      if (!ctx.deposits.get(l.id)) {   // (tied by hand to a sale: handled just below)
        push(rowFor('bank', date, `E-transfer ${dir === 'in' ? 'received' : 'sent'}`, amt, null, { pick: true, note: 'No e-transfer email found for this one. Pick a category.' }));
        continue;
      }
    }
    // 3. Deposits matched to a sale
    const dep = ctx.deposits.get(l.id);
    if (dep && dep.split) { const dr = splitDepositRow(l, dep); push(dr); continue; }
    if (dep) {
      const j = dep.job;
      const rate = j.subtotal ? j.hst / j.subtotal : 0.13;
      const net = amt - dep.keepChange;
      const dr = rowFor('bank', date, `${/ABM|ATM/.test(D) ? 'Cash/cheque deposited' : /E-?TRANSFER/.test(D) ? 'E-transfer' : 'Deposit'} from ${j.name || ''} ${j.pct || ''}${j.invoiceNo ? ' #' + j.invoiceNo : ''}`.replace(/\s+/g, ' ').trim(),
        amt, 'hstSalesSplit', { revCat: j.invoice && j.invoice.kind === 'consulting' ? 'consulting' : undefined, hst: r2(net - net / (1 + rate)), keepChange: dep.keepChange, note: dep.tied ? 'Tied by hand to this sale.' : dep.recorded ? 'The payment recorded by hand on this sale, now on the statement.' : dep.cashOf ? 'The cash recorded against this sale, taken to the bank.' : `Matched to the sale's balance of $${(j.total / 100).toFixed(2)} less earlier payments.` });
      dr.job = j; push(dr);
      continue;
    }
    // 4. Fixed rules
    if (/FEE|SERVICE CHARGE|PLAN FEE|OVERDRAFT|INTEREST/.test(D) && amt < 0) { push(rowFor('bank', date, 'Banking fee', amt, 'bank', { note: l.description })); continue; }
    if (/AMEX|AMERICAN EXPRESS/.test(D) && amt < 0) { push(rowFor('bank', date, 'Amex bill payment', amt, 'amexPay')); continue; }
    if (/CRA|RECEIVER GENERAL|CANADA REVENUE/.test(D) && amt < 0) { push(rowFor('bank', date, 'Canada Revenue Agency', amt, 'craTax', { pick: true, note: 'CRA payment: HST, payroll or corporate tax? Log it in CRA Remittances too.' })); continue; }
    // Postma Heating pays PCI monthly for consulting (Andrea: "PCI-OCT2026" $34,465.09 → Consulting revenue + HST);
    // small deposits are tires it bought (Nov 6 $203.40 "Invoice #342317" → Tire sales + HST)
    if (/POSTMA/.test(D) && amt > 0) {
      if (amt >= 2500) push(rowFor('bank', date, 'Payment from Postma Heating & Cooling (PCI monthly)', amt, 'hstSalesSplit', { revCat: 'consulting', note: 'Consulting revenue from Postma Heating, HST 13% included.' }));
      else push(rowFor('bank', date, 'Payment from Postma Heating (tires)', amt, 'hstSalesSplit', { note: 'Tires sold to Postma Heating, HST 13% included. Add the invoice number in the name if you have it.' }));
      continue;
    }
    if (amt > 0 && /DEPOSIT/.test(D)) { push(rowFor('bank', date, l.description, amt, 'hstSalesSplit', { pick: true, note: 'Deposit with no matching sale balance. Put in as a tire sale for now: which sale was it?' })); continue; }
    // 5. Andrea's choice for this vendor, then her habits
    const rule = matchRule(l.description);
    const name = (rule && rule.name) || vendorName(l.description);
    const vc = ctx.vendorChoice(l.description);
    if (vc) { push(applyChoice('bank', l, vc, name)); continue; }
    if (rule) { push(rowFor('bank', date, name + (amt > 0 ? ' return' : ''), amt, rule.cat, { pick: !!rule.pick, note: rule.pick || '' })); continue; }
    push(rowFor('bank', date, name || l.description, amt, null, { pick: true, note: 'New vendor: pick a category once and the app will remember it.' }));
  }
  attachReceipts(out, 'bank', ctx.receipts);
  attachMarks(out, ctx.marks);
  // Money after the last BMO statement (from Stripe and the e-transfer emails): counted now, marked, never asked about
  for (const r of out) if (String(r.lineId || '').startsWith('PENDING|')) {
    r.pending = true; if (!r.fromReceipt) r.pick = false;
    const from = /\|STRIPE\|/.test(r.lineId) ? 'Stripe' : /\|DEP\|/.test(r.lineId) ? 'typed in from the BMO app' : /\|RCPT\|/.test(r.lineId) ? 'a scanned receipt' : 'the e-transfer email';
    r.note = 'Not on a BMO statement yet (' + from + '). Replaced by the statement line when it is uploaded.' + (r.note ? ' ' + r.note : '');
  }
  return out;
}

// ── AMEX ────────────────────────────────────────────────────────────

/** ctx: { tdgDocs, choices } */
export function amexRows(lines, ctx) {
  const out = [];
  const usedDoc = new Set();
  for (const l of lines) {
    const D = l.description.toUpperCase();
    const amt = l.amount, date = l.line_date;
    const push = r => { r.lineId = l.id; r.date = date; r.card = l.card; out.push(r); };
    if (l.rcpt) { push(receiptRow('amex', l, ctx)); continue; }
    if (l.card === 'Payments' || /PAYMENT RECEIVED/.test(D)) { push(rowFor('amex', date, 'Amex payment', amt, 'amexPay')); continue; }
    const choice = ctx.choices.get(l.id);
    if (choice) { push(applyChoice('amex', l, choice, vendorName(l.description))); continue; }
    if (/TIRE DISCOUNTER/.test(D)) {
      const credit = amt < 0;
      const doc = ctx.tdgDocs.find(d => !usedDoc.has(d.number) && (d.kind === 'credit') === credit && Math.abs(Math.abs(d.amount) - Math.abs(amt)) < 0.005
        && daysApart(date, d.doc_date) >= -3 && daysApart(date, d.doc_date) <= 12);
      if (doc) usedDoc.add(doc.number);
      // No invoice, and TDG's own statement lists this charge as a Customer Deposit (or this is that deposit coming back):
      // a deposit isn't a purchase until TDG applies it to an invoice (ETA 168(9)), so no HST on it either way.
      // Only when it is clearly not a live order: the refund itself, a charge whose refund is on the card, or a deposit
      // TDG has been sitting on for 30+ days at its latest statement. (A deposit TDG later applies to an invoice keeps
      // the usual HST, so the ITC isn't lost.)
      const dep = !doc && (ctx.tdgDeposits || []).find(c => Math.abs(c.amount - Math.abs(amt)) < 0.005
        && (credit ? daysApart(c.date, date) >= 0 : Math.abs(daysApart(c.date, date)) <= 3)
        && (credit || lines.some(x => x.amount < 0 && Math.abs(x.amount + amt) < 0.005 && /TIRE DISCOUNTER/i.test(x.description) && daysApart(date, x.line_date) > 0)
          || (c.open && c.age >= 30)));
      if (dep) {
        push(rowFor('amex', date, `Tire Discounter Group: deposit ${dep.number}${credit ? ' refunded' : ''}`, amt, 'tiresCogs', { hst: 0,
          note: credit ? `TDG gave back deposit ${dep.number}. No HST, same as the charge.` : `Deposit ${dep.number}: TDG charged the card before invoicing. No HST until an invoice uses it; if the order is cancelled the refund comes back the same way.` }));
        continue;
      }
      const name = `Tire Discounter Group ${doc ? doc.number : ''}${doc && doc.po ? ' ' + doc.po : ''}`.trim();
      push(rowFor('amex', date, name, amt, 'tiresCogs', {
        receipt: doc ? (doc.drive_url ? `=HYPERLINK("${String(doc.drive_url).replace(/"/g, '')}","${doc.number}")` : 'TDG email') : '',
        note: doc ? (doc.so ? (/^SO/i.test(doc.so) ? doc.so : 'SO ' + doc.so) : '') : (credit ? 'Card refund with no TDG credit memo: a cancelled order.' : 'No TDG invoice found for this charge (yet). If the order was cancelled, look for the refund.'),
      }));
      continue;
    }
    const rule = matchRule(l.description);
    const name = (rule && rule.name) || vendorName(l.description);
    const who = l.card && /ANDREA/i.test(l.card) ? ' (Andrea\'s card)' : '';
    const vc = ctx.vendorChoice(l.description);
    if (vc) { push(applyChoice('amex', l, vc, name + who)); continue; }
    if (rule) { push(rowFor('amex', date, name + who + (amt < 0 ? ' refund' : ''), amt, rule.cat, { pick: !!rule.pick, note: rule.pick || '' })); continue; }
    push(rowFor('amex', date, name + who, amt, null, { pick: true, note: 'New vendor: pick a category once and the app will remember it.' }));
  }
  attachReceipts(out, 'amex', ctx.receipts);
  attachMarks(out, ctx.marks);
  for (const r of out) if (String(r.lineId || '').startsWith('PENDING|')) {
    r.pending = true;
    r.note = 'Not on an Amex statement yet (a scanned receipt). Replaced by the statement line when it is uploaded.' + (r.note ? ' ' + r.note : '');
  }
  return out;
}

/** Stable key for "this vendor": statement text without store numbers, card refs and city. */
export function vendorKey(desc) {
  return String(desc || '').toUpperCase()
    .replace(/^(DEBIT CARD PURCHASE|POINT OF SALE|POS PURCHASE|BILL PAYMENT|PRE-AUTHORIZED DEBIT|RETURNED MERCHANDISE),?\s*/, '')
    .replace(/^RECURRING PYMNT\s+\S+,?\s*/, '')
    .replace(/\|.*$/, '').replace(/\*\S*/g, '').replace(/#\s*\d+/g, '').replace(/\b\d[\d-]{2,}\b/g, '')
    .replace(/[^A-Z& ]/g, ' ').replace(/\s+/g, ' ').trim().split(' ').slice(0, 3).join(' ');
}

/** Look-up for Andrea's vendor-wide picks (line_choices rows whose line_id is 'vendor:<key>'). */
export function vendorChoiceLookup(choices) {
  return desc => choices.get('vendor:' + vendorKey(desc)) || null;
}

function matchRule(s) {
  const D = String(s || '').toUpperCase();
  return VENDOR_RULES.find(r => r.re.test(D)) || null;
}
function title(s) { return String(s || '').toLowerCase().replace(/\b\w/g, c => c.toUpperCase()); }

// ── Deposits → sales (used by _jobs.js so the Sales tab shows them as paid) ──

/** BMO credits that are deposits (not Stripe, not e-transfers): match each to one open sale balance (exact or rounded up ≤ $5). */
export function matchDeposits(jobs, bmoLines, byHand) {
  const out = new Map();
  // 0b. One deposit split by hand across several sales (deposit_parts): each part pays its sale. Cash or a cheque
  //     already typed on the sale is linked to this deposit (counted once); otherwise the part is a new payment.
  const parts = (byHand && byHand.parts) || new Map();
  const findJob0 = (byHand && byHand.findJob) || (() => null);
  for (const l of parts.size ? bmoLines : []) {
    const ps = parts.get(l.id);
    if (!ps || !(l.amount > 0)) continue;
    const split = [];
    for (const p of ps) {
      const c = Math.round(p.amount * 100);
      if (p.kind !== 'sale' || !p.job_key) { split.push({ kind: p.kind === 'keep' ? 'keep' : 'tip', amount: r2(p.amount), note: p.note || '' }); continue; }
      const j = findJob0(p.job_key);
      if (!j) { split.push({ kind: 'sale', amount: r2(p.amount), missing: p.job_key }); continue; }
      const typed = j.payments.filter(x => !x.depositLine && !x.etRef && (x.source === 'website' || x.source === 'manual') && x.amount > 0
        && !/card|stripe|visa|mastercard|amex|debit|e-?transfer/i.test(x.method || '') && Math.abs(x.amount - c) <= 500)
        .sort((a, b) => Math.abs(a.amount - c) - Math.abs(b.amount - c))[0];
      if (typed) {
        typed.depositLine = l.id; typed.bankDate = l.line_date;
        split.push({ kind: 'sale', job: j, amount: r2(p.amount), keep: r2(Math.max(0, c - typed.amount) / 100), recorded: true });
        continue;
      }
      j.payments.push({ date: l.line_date, bankDate: l.line_date, method: /cheque/i.test(l.description) ? 'Cheque (deposited)' : 'Cash/cheque deposited', amount: c, fee: 0, source: 'deposit',
        note: `Part of the $${l.amount.toFixed(2)} deposit on ${l.line_date}`, depositLine: l.id });
      j.balance -= c;
      split.push({ kind: 'sale', job: j, amount: r2(p.amount), keep: 0 });
    }
    out.set(l.id, { split, tied: true });
  }
  // 0. Tied by hand to a sale ("make the invoice" / "it's this invoice" in the app): that line pays that sale.
  //    If the same money was already typed onto the sale, the line is linked to that payment, not added again.
  const links = (byHand && byHand.links) || new Map();
  const findJob = (byHand && byHand.findJob) || (() => null);
  for (const l of links.size ? bmoLines : []) {
    if (out.has(l.id)) continue;
    const lk = links.get('line:' + l.id);
    const j = lk && lk.job_key && l.amount > 0 ? findJob(lk.job_key) : null;
    if (!j) continue;
    const c = Math.round(l.amount * 100);
    const p = j.payments.find(p => !p.depositLine && !p.etRef && (p.source === 'website' || p.source === 'manual') && !/card|stripe|visa|mastercard|amex|debit/i.test(p.method || '')
      && p.amount > 0 && p.amount <= c && c - p.amount <= 500);
    if (p) {
      p.depositLine = l.id; p.bankDate = l.line_date;
      if (l.line_date < p.date) { p.recordedOn = p.date; p.date = l.line_date; }
      out.set(l.id, { job: j, keepChange: r2((c - p.amount) / 100), recorded: true, tied: true });
      continue;
    }
    const keep = j.balance > 0 && c > j.balance && c - j.balance <= 500 ? c - j.balance : 0;
    j.payments.push({ date: l.line_date, bankDate: l.line_date, fee: 0, source: 'deposit', note: l.description, depositLine: l.id, amount: c - keep,
      method: /E-?TRANSFER/i.test(l.description) ? 'E-transfer' : /POSTMA|DIRECT DEPOSIT|BILL PAYMENT/i.test(l.description) ? 'Direct deposit' : /ABM|ATM/i.test(l.description) ? 'Cash/cheque (ATM)' : 'Deposit' });
    j.balance -= c - keep;
    out.set(l.id, { job: j, keepChange: r2(keep / 100), tied: true });
  }
  const deps = bmoLines.filter(l => l.amount > 0 && /DEPOSIT/i.test(l.description) && !/STRIPE|E-?TRANSFER|DIRECT DEPOSIT/i.test(l.description))
    .sort((a, b) => a.line_date.localeCompare(b.line_date) || b.amount - a.amount);
  // Postma Heating pays its invoices straight into the account (bill payment / direct deposit, "POSTMA MSP/DIV"):
  // one that is exactly an open invoice's balance to them pays that invoice (tires or consulting).
  for (const l of bmoLines.filter(x => !out.has(x.id) && x.amount > 0 && /POSTMA/i.test(x.description) && !/E-?TRANSFER/i.test(x.description)).sort((a, b) => a.line_date.localeCompare(b.line_date))) {
    const c = Math.round(l.amount * 100);
    const j = jobs.filter(x => !x.test && x.balance > 0 && x.balance === c && /postma/i.test(x.name || '')
      && daysApart(x.date, l.line_date) >= -1 && daysApart(x.date, l.line_date) <= 120)
      .sort((a, b) => daysApart(b.date, l.line_date) - daysApart(a.date, l.line_date))[0];
    if (!j) {
      // Already recorded by hand on the sale as a direct deposit (Andrea saw it in the BMO app before the
      // statement came: #342282, $3,817.50): link the statement line to that payment, don't count it again.
      let hit = null;
      for (const x of jobs) for (const p of x.payments) if (!hit && !x.test && !p.depositLine && /direct deposit|eft/i.test(p.method || '') && p.amount === c
        && Math.abs(daysApart(p.date, l.line_date)) <= 14) hit = { j: x, p };
      if (hit) { hit.p.depositLine = l.id; hit.p.bankDate = l.line_date; out.set(l.id, { job: hit.j, keepChange: 0, recorded: true }); }
      continue;
    }
    j.payments.push({ date: l.line_date, bankDate: l.line_date, method: 'Direct deposit', amount: c, fee: 0, source: 'deposit', note: l.description });
    j.balance = 0;
    out.set(l.id, { job: j, keepChange: 0 });
  }
  for (const l of deps) {
    if (out.has(l.id)) continue;
    const c = Math.round(l.amount * 100);
    const cands = jobs.filter(j => !j.test && j.balance > 0 && c >= j.balance && c - j.balance <= 500
      && daysApart(j.date, l.line_date) >= -1 && daysApart(j.date, l.line_date) <= 75)
      .sort((a, b) => (c - a.balance) - (c - b.balance) || daysApart(b.date, l.line_date) - daysApart(a.date, l.line_date));
    if (!cands.length) {
      // Cash already recorded against a sale (website or the app), now taken to the bank
      const cash = [];
      for (const j of jobs) for (const p of j.payments) if (!j.test && !p.depositLine && !p.etRef && /cash|cheque/i.test(p.method || '') && p.amount > 0 && c >= p.amount && c - p.amount <= 500
        && daysApart(p.date, l.line_date) <= 45
        // usually typed before it is banked; typed up to a week after only when it is the exact amount
        // (Baute #5060: cheque banked Dec 11, entered on the reader as paid Dec 15)
        && (daysApart(p.date, l.line_date) >= 0 || (c === p.amount && daysApart(p.date, l.line_date) >= -7))) cash.push({ j, p });
      cash.sort((a, b) => (c - a.p.amount) - (c - b.p.amount) || daysApart(a.p.date, l.line_date) - daysApart(b.p.date, l.line_date));
      if (cash[0]) { cash[0].p.depositLine = l.id; cash[0].p.bankDate = l.line_date; out.set(l.id, { job: cash[0].j, keepChange: r2((c - cash[0].p.amount) / 100), cashOf: true }); }
      continue;
    }
    const j = cands[0];
    const keep = r2((c - j.balance) / 100);
    j.payments.push({ date: l.line_date, bankDate: l.line_date, method: /ABM|ATM/i.test(l.description) ? 'Cash/cheque (ATM)' : 'Deposit', amount: j.balance, fee: 0, source: 'deposit', note: l.description });
    j.balance = 0;
    out.set(l.id, { job: j, keepChange: keep });
  }
  return out;
}

// ── Tab values ─────────────────────────────────────────────────────

export function statementTabValues(layout, q, rows, stmts, syncedAt) {
  const header = layout === 'bank' ? BANK_HEADER : AMEX_HEADER;
  const values = [];
  const row = (cells, note) => { const r = cells.slice(0, 38); while (r.length < NOTE_COL) r.push(''); r.push(note || ''); values.push(r); };
  const band = new Array(38).fill('');
  band[4] = 'REVENUE'; band[layout === 'bank' ? 10 : 9] = 'EXPENSES';
  row([layout === 'bank' ? 'Bank (BMO)' : 'Amex', q.label], '');
  row(band, '');
  row(header, 'Notes');
  const inQ = rows.filter(r => r.date >= q.start && r.date <= q.end);
  const picks = inQ.filter(r => r.pick).length;
  const sts = stmts.filter(s => s.account === (layout === 'bank' ? 'BMO' : 'AMEX') && s.period_end >= q.start && s.period_start <= q.end)
    .sort((a, b) => a.period_end.localeCompare(b.period_end));
  row(['', `Built by AI Bookkeeper from the ${layout === 'bank' ? 'BMO' : 'Amex'} statements uploaded in the app (${sts.map(s => shortDate(s.period_end)).join(', ') || 'none yet'}), Stripe, the e-transfer emails${layout === 'amex' ? ' and TDG\'s invoices' : ''}. Updated ${syncedAt}. ${picks ? picks + ' line(s) marked ❓ need a category: pick them in the app under Statements.' : 'Every line has a category.'}`], '');
  if (layout === 'bank' && sts.length) {
    const first = sts[0];
    const o = new Array(38).fill(''); o[0] = 'Opening balance'; o[1] = `BMO statement ending ${shortDate(first.period_end)}`; o[2] = first.opening;
    row(o, '');
  }
  for (const r of inQ) row(r.cells, (r.pick ? '❓ ' : '') + (r.note || ''));
  row([], '');
  const tot = new Array(38).fill('');
  tot[1] = `Totals (${inQ.filter(r => r.cells[0]).length} lines)`;
  for (let c = 2; c < 38; c++) {
    if (c === 3) continue;
    const s = inQ.reduce((a, r) => a + (typeof r.cells[c] === 'number' && (c !== 2 || r.cells[0]) ? r.cells[c] : 0), 0);
    if (Math.abs(s) > 0.004) tot[c] = r2(s);
  }
  row(tot, '');
  if (layout === 'bank' && sts.length) {
    const last = sts[sts.length - 1];
    const c = new Array(38).fill(''); c[0] = 'Closing balance'; c[1] = `BMO statement ending ${shortDate(last.period_end)}`; c[2] = last.closing;
    row(c, '');
  }
  return values;
}

export const STATEMENT_TAB_OPTS = { cols: 40, money: [[2, 38]], widths: [[1, 300], [39, 380]] };

// ── Receipts from the app's Receipt Scanner ─────────────────────────

/** The scanner's category names → Andrea's columns. */
const RECEIPT_CAT = [
  [/meal|entertain/i, 'meals'], [/professional|legal|account/i, 'prof'], [/wage|salar/i, 'wages'], [/small tool|tool/i, 'smallTools'],
  [/office/i, 'general'], [/supplies/i, 'shopSupply'], [/uniform/i, 'uniforms'], [/dues|member/i, 'dues'], [/vehicle (repair|maint)/i, 'vehicle'],
  [/fuel|gas/i, 'fuel'], [/insurance/i, 'insurance'], [/interest|bank/i, 'bank'], [/repair|maint/i, 'repairs'], [/property tax/i, 'propTax'],
  [/telephone|phone|internet/i, 'telephone'], [/utilit/i, 'utilities'], [/conference/i, 'conference'], [/equipment/i, 'equipment'],
  [/inventory|materials|cogs/i, 'parts'], [/advertis|marketing/i, 'advert'], [/rent/i, 'rental'], [/travel/i, 'travel'],
];
export const receiptCatKey = name => { for (const [re, k] of RECEIPT_CAT) if (re.test(name || '')) return k; return null; };
const dayDiff = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);

/**
 * Attach scanned receipts to statement lines with the same amount, charged 2 days before to 7 days after
 * the receipt date. Fills the Receipt column with a link, uses the receipt's own HST, and settles ❓ lines.
 */
/** "I have the receipt" marks (line_receipts): Andrea's own filing counts, with a link when there is one. */
export function attachMarks(rows, marks) {
  if (!marks || !marks.size) return rows;
  for (const r of rows) {
    const m = r.lineId && marks.get(r.lineId);
    if (!m || r.cells[3]) continue;
    r.cells[3] = m.drive_url ? `=HYPERLINK("${String(m.drive_url).replace(/"/g, '')}","Receipt")` : '✓ ' + (m.mark || 'on file');
    r.marked = m.mark || 'on file';
  }
  return rows;
}

/** True when a Bank row is an e-transfer sent to the vendor a receipt names (first word of the vendor's name). */
const firstWord = v => (String(v || '').toLowerCase().match(/[a-z0-9]{3,}/) || [''])[0];
const paidLaterTo = (rowName, vendor) => { const w = firstWord(vendor); return !!w && /^e-?transfer to /i.test(String(rowName || '')) && String(rowName).toLowerCase().includes(w); };
/** A restaurant bill scanned without the card slip: the charge is the bill plus a tip (up to 30%), same place, same days. */
function billPlusTip(x, name, mag, date) {
  if (!x.rcpt_date || !(x.total > 0) || receiptCatKey(x.category) !== 'meals') return false;
  if (!(mag > x.total + 0.011 && mag <= x.total * 1.3 + 0.005)) return false;
  const d = dayDiff(x.rcpt_date, date);
  if (!(d >= -1 && d <= 4)) return false;
  const words = String(x.vendor || '').toLowerCase().split(/[^a-z0-9]+/).filter(w => w.length > 2 && !['the', 'and', 'restaurant'].includes(w)).slice(0, 2);
  const n = String(name || '').toLowerCase();
  return words.length > 0 && words.every(w => n.includes(w));
}

export function attachReceipts(rows, layout, receipts) {
  if (!receipts || !receipts.length) return rows;
  const used = new Set();
  for (const r of rows) if (r.fromReceipt) used.add(r.fromReceipt.id);
  const colOf = k => CATS[k] && CATS[k][layout === 'bank' ? 1 : 2];
  // Exact amounts first, over every line; then restaurant bills whose charge has a tip on top
  for (const withTip of [false, true]) for (const r of rows) {
    if (r.fromReceipt || r.receipt) continue;
    if (!r.lineId || !r.cells[0] || r.source === 'stripe' || r.cat === 'hstSalesSplit' || ['amexPay', 'craTax', 'andreaLoan', 'shareholder'].includes(r.cat)) continue;
    const mag = layout === 'bank' ? -r.cells[2] : r.cells[2];
    // A return slip (receipts.total below zero) goes only on money coming back; on the bank side it must name the
    // same place, so a refund never lands on a customer's payment of the same amount.
    if (!mag || (mag < 0 && r.cat === 'hstSalesSplit')) continue;
    // A supplier's bill is scanned when it comes and paid by e-transfer days or weeks later (Prema): for an
    // e-transfer sent to the vendor named on the receipt, the receipt may be up to 45 days older than the payment.
    const billLater = x => /^email/.test(x.source || '') || paidLaterTo(r.cells[1], x.vendor);
    const cand = receipts.filter(x => !used.has(x.id) && (withTip ? billPlusTip(x, r.cells[1], mag, r.date) : Math.abs(x.total - mag) < 0.011) && (mag > 0 || layout === 'amex' || (firstWord(x.vendor) && String(r.cells[1] || '').toLowerCase().includes(firstWord(x.vendor)))) && (!x.rcpt_date || (dayDiff(x.rcpt_date, r.date) >= (billLater(x) ? -5 : -2) && dayDiff(x.rcpt_date, r.date) <= (billLater(x) ? 45 : 7))))
      .sort((a, b) => Math.abs(dayDiff(a.rcpt_date || r.date, r.date)) - Math.abs(dayDiff(b.rcpt_date || r.date, r.date)))[0];
    if (!cand) continue;
    used.add(cand.id);
    r.receipt = cand;
    r.cells[3] = cand.drive_url ? `=HYPERLINK("${String(cand.drive_url).replace(/"/g, '')}","Receipt")` : 'Receipt';
    const notes = [(cand.total < 0 ? 'Return slip' : 'Receipt') + (cand.vendor ? ' from ' + cand.vendor : '') + (cand.rcpt_date ? ' (' + cand.rcpt_date + ')' : '') + '.'];
    if (withTip) notes.push(`Bill $${cand.total.toFixed(2)} + $${(mag - cand.total).toFixed(2)} tip (no HST on the tip).`);
    // The receipt's category settles a line the app couldn't place
    let cat = r.cat;
    const rk = receiptCatKey(cand.category);
    if (r.pick && rk && colOf(rk) != null) {
      if (cat && colOf(cat) != null) r.cells[colOf(cat)] = '';
      cat = rk; r.cat = rk; r.pick = false; r.note = ''; notes.push('Category from the receipt: ' + CATS[rk][0] + '.');
    }
    // The receipt's HST replaces the 13/113 estimate. Not on a line split across columns (its parts and HST were
    // set by hand and add up to the line), and not over an HST typed by hand.
    if (!r.parts && !r.hstByHand && cat && colOf(cat) != null && cand.hst != null && cand.hst * mag >= 0 && Math.abs(cand.hst) < Math.abs(mag)) {
      const h = colOf('hstPaid');
      r.cells[h] = cand.hst || '';
      r.cells[colOf(cat)] = Math.round((mag - cand.hst) * 100) / 100;
      notes.push('HST from the receipt.');
    }
    r.note = notes.join(' ') + (r.note ? ' ' + r.note : '');
  }
  return rows;
}


/**
 * BMO statement lines, plus the money that reached BMO after the last uploaded statement:
 * Stripe payouts (from Stripe) and finished e-transfers (from the Interac emails). Andrea enters
 * these from the BMO app as they come in, so the quarter's running totals match hers; the real
 * lines take over when the statement is uploaded (nothing pending is dated on or before its end).
 */
const addDaysYmd = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
export function withPendingBmo(sl, data, today) {
  const bmo = withTypedDeposits(sl.filter(l => l.account === 'BMO'), data);
  let rc = [...receiptLines(data, 'BMO', sl), ...receiptLines(data, 'CASH', sl)];
  const ends = (data.statements || []).filter(s => s.account === 'BMO').map(s => s.period_end).sort();
  const end = ends.length ? ends[ends.length - 1] : null;
  if (!end) return [...bmo, ...rc];
  const t = today || new Date().toISOString().slice(0, 10);
  const seen = {}, out = [];
  const add = (date, desc, amount, tag) => {
    const k = `PENDING|${tag}|${date}|${amount.toFixed(2)}`; seen[k] = (seen[k] || 0) + 1;
    out.push({ id: k + '|' + seen[k], statement_id: null, account: 'BMO', line_date: date, description: desc, amount, balance: null, card: null, seq: 9000 + out.length, pending: true });
  };
  for (const p of data.payouts || []) {
    if (p.arrival_date > end && p.arrival_date <= t && /paid|in_transit|pending/.test(p.status || 'paid') && p.amount > 0) add(p.arrival_date, 'Direct Deposit, STRIPE MSP/DIV', Math.round(p.amount) / 100, 'STRIPE');
  }
  // An e-transfer whose email is dated just after the statement can already be on it (John Kerr's $500:
  // on the Nov 30 statement, email dated Dec 1). Each statement e-transfer near the end covers one email.
  const near = bmo.filter(l => /E-?TRANSFER/i.test(l.description) && !/FEE/i.test(l.description) && l.line_date >= addDaysYmd(end, -3));
  const usedNear = new Set();
  for (const e of data.etransfers || []) {
    if (!e.done || !(e.et_date > end) || e.et_date > t || !(e.amount > 0)) continue;
    const signed = e.direction === 'out' ? -e.amount : +e.amount;
    const dup = near.find(l => !usedNear.has(l) && Math.abs(l.amount - signed) < 0.005 && e.et_date <= addDaysYmd(end, 3));
    if (dup) { usedNear.add(dup); continue; }
    add(e.et_date, e.direction === 'out' ? 'INTERAC e-Transfer Sent' : 'INTERAC e-Transfer Received', e.direction === 'out' ? -e.amount : +e.amount, 'ET');
  }
  // A scanned bill whose e-transfer has since gone out is that e-transfer's line, not a second one
  rc = [...receiptLines(data, 'BMO', [...sl, ...out], data.etransfers), ...receiptLines(data, 'CASH', sl)];
  return [...bmo, ...[...out, ...rc].sort((a, b) => a.line_date.localeCompare(b.line_date))];
}

/**
 * Picks made on a line before its statement came (a scanned receipt's own line, an e-transfer or Stripe payout
 * known from its email) belong to the statement line that replaces it. Pure: returns [{ from, to }] (line ids).
 * rows: the new statement's lines [{ id, date, posted?, amount }]. picks: line_choices rows whose id starts
 * PENDING|. receipts: [{ id, rcpt_date, total, account }]. Same amount to the cent; each new line used once.
 */
export function carryPicks(account, rows, picks, receipts) {
  const rc = new Map((receipts || []).map(x => [String(x.id), x]));
  const used = new Set(), out = [];
  for (const p of picks || []) {
    let amount, date, lo, hi;
    const m = /^PENDING\|RCPT\|(\d+)$/.exec(p.line_id || '');
    if (m) {
      const x = rc.get(m[1]);
      if (!x || !x.rcpt_date || accountOf(x.account) !== account) continue;
      amount = account === 'AMEX' ? x.total : -x.total; date = x.rcpt_date; lo = -2; hi = 7;
    } else {
      const t = /^PENDING\|(ET|STRIPE)\|(\d{4}-\d{2}-\d{2})\|(-?\d+\.\d{2})\|\d+$/.exec(p.line_id || '');
      if (!t || account !== 'BMO') continue;
      amount = +t[3]; date = t[2]; lo = -3; hi = 5;
    }
    const gap = l => [l.date, l.posted].filter(Boolean).map(d => dayDiff(date, d)).filter(n => n >= lo && n <= hi).map(Math.abs).sort((a, b) => a - b)[0];
    const best = (rows || []).filter(l => !used.has(l.id) && Math.abs(l.amount - amount) < 0.005 && gap(l) != null).sort((a, b) => gap(a) - gap(b))[0];
    if (!best) continue;
    used.add(best.id); out.push({ from: p.line_id, to: best.id });
  }
  return out;
}

/** Amex statement lines, plus card receipts scanned after the last Amex statement. */
export function withPendingAmex(sl, data) {
  return [...sl.filter(l => l.account === 'AMEX'), ...receiptLines(data, 'AMEX', sl)];
}

// ── Receipts that count before the statement comes (Caleb, Dec 16) ──────────
// A receipt scanned with the card or bank it was paid from, dated after that account's last statement,
// is a line now; when the statement is uploaded the real line takes over and the receipt goes on it.
// A receipt paid in cash never reaches a statement: it is a line on the Bank tab with $0 through the
// bank, the expense and its HST in their columns, and the money owed back to whoever paid (Andrea Loan).
const lastEnd = (data, acct) => (data.statements || []).filter(s => s.account === acct).map(s => s.period_end).sort().slice(-1)[0] || null;
const accountOf = a => /cash/i.test(a || '') ? 'CASH' : /amex|american express/i.test(a || '') ? 'AMEX' : /bmo|debit|bank|chequ/i.test(a || '') ? 'BMO' : null;
function receiptLines(data, account, sl, etransfers) {
  const recs = (data.receipts || []).filter(x => x.total && x.rcpt_date && accountOf(x.account) === account);
  if (!recs.length) return [];
  const end = account === 'CASH' ? null : lastEnd(data, account);
  const out = [];
  for (const x of recs) {
    if (account !== 'CASH') {
      if (end && x.rcpt_date <= addDaysYmd(end, -3)) continue;          // its statement is in: the receipt goes on its line there
      if (sl.some(l => Math.abs((account === 'AMEX' ? l.amount : -l.amount) - x.total) < 0.011 && (x.total > 0 || account === 'AMEX' || String(l.description || '').toLowerCase().includes(firstWord(x.vendor))) && dayDiff(x.rcpt_date, l.line_date) >= -2 && dayDiff(x.rcpt_date, l.line_date) <= 7)) continue;
      if (sl.some(l => billPlusTip(x, l.description, account === 'AMEX' ? l.amount : -l.amount, l.line_date))) continue;   // charged with a tip on top
      // paid later by e-transfer to the vendor on the receipt (same amount, up to 45 days after the bill)
      const w = firstWord(x.vendor);
      if (w && (etransfers || []).some(e => e.done && e.direction === 'out' && Math.abs(e.amount - x.total) < 0.011 && String(e.name || '').toLowerCase().includes(w)
        && dayDiff(x.rcpt_date, e.et_date) >= -5 && dayDiff(x.rcpt_date, e.et_date) <= 45)) continue;
    }
    out.push({ id: (account === 'CASH' ? 'CASH|RCPT|' : 'PENDING|RCPT|') + x.id, statement_id: null, account: account === 'AMEX' ? 'AMEX' : 'BMO',
      line_date: x.rcpt_date, description: x.vendor || 'Receipt', amount: account === 'AMEX' ? x.total : account === 'CASH' ? 0 : -x.total,
      balance: null, card: null, seq: 9500 + x.id, pending: account !== 'CASH', rcpt: x, cash: account === 'CASH' });
  }
  return out;
}

/** The row for a receipt line: the receipt's category (or the vendor's usual one), its own HST, its link. */
function receiptRow(layout, l, ctx) {
  const x = l.rcpt, choice = ctx.choices.get(l.id);
  const colOf = k => CATS[k] && CATS[k][layout === 'bank' ? 1 : 2];
  const rule = matchRule(x.vendor);
  let cat = (choice && choice.category) || receiptCatKey(x.category) || (rule && !rule.pick ? rule.cat : null) || (rule && rule.cat) || null;
  if (cat && colOf(cat) == null) cat = null;
  let hst;
  if (choice && choice.hst_mode === 'none') hst = 0;
  else if (choice && choice.hst_mode && choice.hst_mode !== 'auto' && !isNaN(+choice.hst_mode)) hst = +choice.hst_mode;
  else if (x.hst != null && x.hst * x.total >= 0 && Math.abs(x.hst) < Math.abs(x.total)) hst = x.hst;
  const name = ((choice && choice.name) || x.vendor || 'Receipt') + (x.total < 0 ? ' refund' : '') + (l.cash ? (x.total < 0 ? ' (cash back)' : ' (paid in cash)') : '');
  const amt = l.cash ? -x.total : l.amount;               // cash is built as money out, then moved off the bank below
  let parts = null;
  try { parts = choice && choice.parts ? JSON.parse(choice.parts) : null; } catch (e) { parts = null; }
  if (!(Array.isArray(parts) && parts.length > 1 && x.total > 0)) parts = null;
  const r = parts ? rowFor(layout, l.line_date, name, amt, parts[0].category, { hst, parts })
    : rowFor(layout, l.line_date, name, amt, cat, { hst, pick: !cat, note: cat ? '' : 'Pick a category for this receipt.' });
  if (parts) r.note = 'Split: ' + partsLabel(parts) + (choice.note ? '. ' + choice.note : '') + '.';
  r.cells[3] = x.drive_url ? `=HYPERLINK("${String(x.drive_url).replace(/"/g, '')}","Receipt")` : 'Receipt';
  r.fromReceipt = x; r.receipt = x;
  if (choice) r.chosen = true;
  if (l.cash) {
    r.cells[2] = 0;
    r.cells[CATS.andreaLoan[1]] = r2(-x.total);          // owed back to whoever paid it (same column as money lent to the company)
    r.cash = true; r.cashTotal = r2(x.total);
    if (x.total < 0) r.note = `Refunded in cash ($${(-x.total).toFixed(2)}): not through BMO, so it is $0 here. It comes off the expense and its HST, and off what the company owes whoever kept the cash (Andrea Loan).` + (r.note ? ' ' + r.note : '');
    else r.note = `Paid in cash ($${x.total.toFixed(2)}): not through BMO, so it is $0 here. The expense and its HST count; the company owes it back to whoever paid (Andrea Loan).` + (r.note ? ' ' + r.note : '');
  } else r.note = (x.total < 0 ? 'Scanned return slip: comes off the expense and its HST.' : 'Scanned receipt.') + (r.note ? ' ' + r.note : '');
  return r;
}

// ── Deposits typed from the BMO app, and one deposit split across sales (Andrea, Dec 15) ──

/**
 * BMO lines + deposits Andrea typed in from the BMO app (bank_deposits). A typed deposit that is on an uploaded
 * statement (money in, same amount, within 4 days) IS that line: the line gets `typedDep`, so its split follows
 * it. One that isn't yet is a PENDING line until the statement comes.
 */
export function withTypedDeposits(bmo, data) {
  const typed = data.bankDeposits || [];
  if (!typed.length) return bmo;
  const used = new Set(), extra = [];
  for (const d of typed) {
    const hit = bmo.filter(l => !used.has(l.id) && !l.pending && l.amount > 0 && Math.abs(l.amount - d.amount) < 0.005
      && Math.abs(daysApart(d.dep_date, l.line_date)) <= 4 && !/STRIPE|E-?TRANSFER|POSTMA/i.test(l.description))
      .sort((a, b) => Math.abs(daysApart(d.dep_date, a.line_date)) - Math.abs(daysApart(d.dep_date, b.line_date)))[0];
    if (hit) { used.add(hit.id); hit.typedDep = d.id; continue; }
    extra.push({ id: 'PENDING|DEP|' + d.id, statement_id: null, account: 'BMO', line_date: d.dep_date,
      description: 'DEPOSIT (typed in from the BMO app' + (d.how ? ', ' + d.how : '') + ')', amount: +d.amount, balance: null, card: null, seq: 8000 + d.id, pending: true, typedDep: d.id });
  }
  return extra.length ? [...bmo, ...extra] : bmo;
}

/** lineId → the parts it was split into (by its own line id, or by the typed deposit it is). */
export function depositPartsByLine(lines, data) {
  const out = new Map();
  if (!(data.depositParts || []).length) return out;
  const by = new Map();
  for (const p of data.depositParts) { if (!by.has(p.deposit)) by.set(p.deposit, []); by.get(p.deposit).push(p); }
  for (const l of lines) {
    const ps = by.get('line:' + l.id) || (l.typedDep != null ? by.get('dep:' + l.typedDep) : null);
    if (ps && ps.length) out.set(l.id, ps);
  }
  return out;
}

/** One Bank-tab row for a deposit split across sales: each sale's HST at its own rate, the rest in its column. */
function splitDepositRow(l, dep) {
  const amtC = Math.round(l.amount * 100);
  let hstC = 0, consC = 0, keepC = 0, loanC = 0;
  const names = [], notes = [];
  for (const p of dep.split) {
    const c = Math.round(p.amount * 100);
    if (p.kind === 'sale') {
      const j = p.job, rate = j && j.subtotal ? j.hst / j.subtotal : 0.13;
      const k = Math.round((p.keep || 0) * 100), net = c - k;
      const h = Math.round(net - net / (1 + rate));
      hstC += h; keepC += k;
      if (j && j.invoice && j.invoice.kind === 'consulting') consC += net - h;
      names.push(j ? (j.invoiceNo ? '#' + j.invoiceNo : j.pct || j.name) + (j.name && j.invoiceNo ? ' ' + j.name : '') : p.missing + ' (not found)');
      notes.push(`$${p.amount.toFixed(2)} ${j ? (j.invoiceNo ? '#' + j.invoiceNo : j.pct || '') + (p.recorded ? ' (the cash/cheque recorded on it)' : '') : p.missing + ': no sale with that number'}${k ? `, $${(k / 100).toFixed(2)} over = Keep the Change` : ''}`);
    } else if (p.kind === 'keep') { keepC += c; notes.push(`$${p.amount.toFixed(2)} Keep the Change`); }
    else { loanC += c; notes.push(`$${p.amount.toFixed(2)} ${p.note || 'tip'}: not the shop's money, owed back (Andrea Loan)`); }
  }
  const tireC = amtC - hstC - consC - keepC - loanC;
  const cells = new Array(38).fill('');
  cells[0] = l.line_date; cells[2] = l.amount;
  cells[1] = `Deposit: ${names.join(', ')}${loanC ? ' + tip' : ''}`;
  const put = (col, c) => { if (c) cells[col] = c / 100; };
  put(CATS.hstSales[1], hstC); put(CATS.consulting[1], consC); put(CATS.tireSales[1], tireC); put(CATS.keepChange[1], keepC); put(CATS.andreaLoan[1], -loanC);
  return { cells, note: 'Split by hand: ' + notes.join('; ') + '.', pick: false, cat: 'hstSalesSplit', revCat: 'tireSales', split: dep.split, job: (dep.split.find(p => p.job) || {}).job || null };
}
