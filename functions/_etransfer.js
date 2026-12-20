// ════════════════════════════════════════════════════════════════════
// INTERAC e-TRANSFERS (Phase 4a)
//
// BMO doesn't email statements, but every Interac e-Transfer on the
// postmacontracting BMO account sends a notice to that inbox:
//   notify@payments.interac.ca  "Interac e-Transfer: You've received $2,337.10 from JOSEPH M VANNELLI and it has been automatically deposited."
//   catch@payments.interac.ca   "Interac e-Transfer: Prema South-Central Ontario Inc. has accepted your transfer of $160.73"
//   notify@payments.interac.ca  "Interac e-Transfer: DESHAWN BAILEY sent you $180.00. Claim your deposit!"  (lands once claimed)
//   catch@payments.interac.ca   "Interac e-Transfer: Your $1,395.87 transfer to ANDREA POSTMA has been successfully deposited."
// Body has Date, Reference Number and the sender's Message (for Prema we put
// their invoice number there, e.g. AC044055).
//
// Only completed transfers count as money. Other notices (sent, waiting,
// cancelled, expired, requests) are stored with done = 0 for the record.
// ════════════════════════════════════════════════════════════════════

export const ETRANSFER_SENDER = /payments\.interac\.ca/i;

export function isEtransferEmail(subject, from) {
  return /Interac e-Transfer\s*:/i.test(subject || '') || ETRANSFER_SENDER.test(from || '');
}

const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const money = s => parseFloat(String(s).replace(/[$,\s]/g, ''));
const clean = s => String(s || '').replace(/\s+/g, ' ').trim();

/**
 * { ok, direction: 'in'|'out', done, name, amount, date, ref, memo, reply, error }
 * `fallbackDate` (YYYY-MM-DD) is used when the body has no Date line.
 */
export function parseEtransferEmail({ subject = '', text = '', fallbackDate = '' }) {
  const s = clean(subject).replace(/^(fwd?|fw):\s*/i, '');
  const t = String(text).replace(/\r/g, '');
  const flat = clean(t);
  let m, direction = null, done = false, claim = false, name = '', amount = NaN;

  if ((m = /You'?ve received \$([\d,]+\.\d{2}) from (.+?) and it has been (?:automatically )?deposited/i.exec(s))) {
    direction = 'in'; done = true; amount = money(m[1]); name = m[2];
  } else if ((m = /^Interac e-Transfer:\s*(.+?) has accepted your (?:transfer|e-Transfer) of \$([\d,]+\.\d{2})/i.exec(s))) {
    direction = 'out'; done = true; name = m[1]; amount = money(m[2]);
  } else if ((m = /Your \$([\d,]+\.\d{2}) (?:transfer|e-Transfer) to (.+?) has been (?:successfully )?deposited/i.exec(s))) {
    direction = 'out'; done = true; amount = money(m[1]); name = m[2];
  } else if ((m = /^Interac e-Transfer:\s*(.+?) sent you \$([\d,]+\.\d{2})/i.exec(s)) || (m = /^Interac e-Transfer:\s*(.+?) sent you money/i.exec(s))) {
    // "Claim your deposit!": not auto-deposited; it lands once claimed. Counted, flagged for a check.
    direction = 'in'; done = true; claim = true; name = m[1]; amount = m[2] ? money(m[2]) : NaN;
  } else if ((m = /transfer of \$([\d,]+\.\d{2}) to (.+?) (?:was|has been) (cancelled|declined|expired|sent)/i.exec(s))) {
    direction = 'out'; done = false; amount = money(m[1]); name = m[2];
  } else {
    return { ok: false, error: 'Not a deposit or accepted-transfer notice' };
  }
  if (!(amount > 0)) {
    const a = /Amount:\s*\$([\d,]+\.\d{2})/i.exec(flat) || /amount of \$([\d,]+\.\d{2})/i.exec(flat);
    if (a) amount = money(a[1]);
  }
  if (!(amount > 0)) return { ok: false, error: 'No amount' };

  // Body fields, after "Transfer Details" where present
  const details = /Transfer Details([\s\S]*)/i.exec(t);
  const part = details ? details[1] : t;
  const field = (label, src) => {
    const r = new RegExp(label + ':\\s*\\n*\\s*([^\\n]+)', 'i').exec(src);
    return r ? clean(r[1]) : '';
  };
  let date = fallbackDate;
  const dm = /Date:\s*\n*\s*([A-Za-z]{3})[a-z]*\.? (\d{1,2}),? (\d{4})/i.exec(part);
  if (dm && MONTHS[dm[1].toLowerCase()]) date = `${dm[3]}-${String(MONTHS[dm[1].toLowerCase()]).padStart(2, '0')}-${dm[2].padStart(2, '0')}`;
  const ref = field('Reference Number', part) || field('Reference Number', t);
  // Our memo is the "Message:" inside Transfer Details; the recipient's reply ("Thanks much, Kathy") sits above it.
  const memo = field('Message', part);
  const reply = details ? field('Message', t.slice(0, details.index)) : '';
  if (!date) return { ok: false, error: 'No date' };
  return { ok: true, direction, done, claim, name: clean(name), amount, date, ref: ref || null, memo, reply };
}

/** Stable key: Interac reference number, else date|direction|amount|name. */
export function etransferKey(e) {
  return e.ref ? 'ref:' + e.ref : `x:${e.date}|${e.direction}|${e.amount.toFixed(2)}|${e.name.toUpperCase()}`;
}

export async function saveEtransfer(env, e, source = 'email') {
  try {
    await env.DB.prepare(
      `INSERT INTO etransfers (id, et_date, direction, done, needs_claim, name, amount, ref, memo, reply, source) VALUES (?,?,?,?,?,?,?,?,?,?,?)
       ON CONFLICT(id) DO UPDATE SET done = MAX(etransfers.done, excluded.done), memo = COALESCE(NULLIF(excluded.memo,''), etransfers.memo)`
    ).bind(etransferKey(e), e.date, e.direction, e.done ? 1 : 0, e.claim ? 1 : 0, e.name, e.amount, e.ref, e.memo || '', e.reply || '', source).run();
    return true;
  } catch (err) { console.warn('saveEtransfer failed', e.ref, err.message); return false; }
}

// ── Matching ─────────────────────────────────────────────────────────

// Names are compared thousands of times per build (every e-transfer against every sale): split each one once.
// The Pages plan allows very little CPU per request, so this matters (Dec 15: every books page went to
// "Worker exceeded resource limits" when names were scored before the cheap amount / date filter).
const _names = new Map();
const normName = s => {
  let v = _names.get(s);
  if (v === undefined) {
    v = clean(s).toUpperCase().replace(/[^A-Z ]/g, ' ').split(' ').filter(w => w.length > 1);
    if (_names.size > 4000) _names.clear();
    _names.set(s, v);
  }
  return v;
};
const daysBetween = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);
const cents = n => Math.round(Number(n || 0) * 100);

/** Name score 0–3: last name match is worth 2, first name 1 (Matt ~ Matthew, Jeff ~ Jeffery). A one-word name counts as both. */
export function nameScore(a, b) {
  const x = normName(a), y = normName(b);
  if (!x.length || !y.length) return 0;
  let sc = 0;
  if (x[x.length - 1] === y[y.length - 1] || x.includes(y[y.length - 1]) || y.includes(x[x.length - 1])) sc += 2;
  const f1 = x[0], f2 = y[0];
  if (f1 === f2 || (Math.min(f1.length, f2.length) >= 3 && (f1.startsWith(f2) || f2.startsWith(f1)))) sc += 1;
  return sc;
}

/**
 * Classify e-transfers and attach incoming customer payments to jobs.
 * Mutates jobs (adds payments with source 'etransfer'), returns { rows, touched }.
 * Rules, in order, for a completed incoming transfer (order date −3 to +60 days):
 *   1. Memo carries a PCT number or #5xxx invoice number → that job.
 *   2. Pays a job's whole open balance (exact, or rounded up by ≤ $5) and the
 *      last name matches.
 *   3. After every transfer has had a go at rule 2: first and last name match
 *      exactly one job with a larger open balance → part payment.
 * A website payment marked e-transfer with the same amount within 5 days is
 * the same money: it's linked, not added twice.
 * Outgoing: name contains PREMA → supplier payment (memo = Prema invoice),
 * ANDREA POSTMA → owner/pay, anything else → for Andrea to label.
 */
export function matchEtransfers(jobs, etransfers, byHand) {
  const links = (byHand && byHand.links) || new Map();
  const findJob = (byHand && byHand.findJob) || (() => null);
  const handDep = new Map();   // sale → cents of bank deposits tied to it by hand (source 'line:ACCT|date|amount|n')
  for (const [src, lk] of links) {
    if (!lk || !lk.job_key || !String(src).startsWith('line:')) continue;
    const j = findJob(lk.job_key), amt = Math.round(parseFloat(String(src).split('|')[2]) * 100);
    if (j && amt > 0) handDep.set(j, (handDep.get(j) || 0) + amt);
  }
  // "Not this one": someone looked at a match the books made and said the e-transfer is not for that sale
  // (receipt_asks, status 'no'). It is never put on that sale again; another sale, or none, may still take it.
  const nots = new Map();
  for (const n of (byHand && byHand.nots) || []) {
    const j = findJob(n.job_key);
    if (j) { if (!nots.has(n.et_id)) nots.set(n.et_id, new Set()); nots.get(n.et_id).add(j); }
  }
  const notThis = (j, e) => { const s = nots.get(e.id); return !!s && s.has(j); };
  const rows = [];
  const byPct = new Map(jobs.map(j => [String(j.pct || '').toUpperCase(), j]));
  const bySeq = new Map();
  for (const j of jobs) if (j.invoiceNo) bySeq.set(String(j.invoiceNo), j);
  const touched = new Set();
  // Job money is in cents (see _jobs.js); e-transfer amounts are dollars.
  const open = () => jobs.filter(j => !j.test && j.total > 0 && j.balance > 0);

  const sorted = [...etransfers].sort((a, b) => String(a.et_date).localeCompare(String(b.et_date)));
  const inWindow = (j, e) => { const d = daysBetween(j.date, e.et_date); return d >= -3 && d <= 60; };
  // Pays the balance: equal, or rounded up by up to $5 (customers round: $1,200.00 for $1,199.94)
  const pays = (j, e) => cents(e.amount) >= j.balance && cents(e.amount) - j.balance <= 500;
  const attach = (row, job, e, how) => {
    job.payments.push({ date: e.et_date, bankDate: e.et_date, method: 'E-transfer', amount: cents(e.amount), fee: 0, source: 'etransfer', etRef: e.ref, note: e.memo || '', from: e.name || '', how });
    job.balance -= cents(e.amount);
    touched.add(job);
    row.kind = 'sale'; row.job = job; row.note = `${job.pct || job.key} ${job.name || ''} (${how})`.trim();
    if (e.needs_claim) row.note += '. Had to be claimed: check it reached the bank';
  };

  // An e-transfer payment already typed onto a sale (the website's "paid another way", or recorded in the app)
  // and not yet tied to its Interac email
  const recorded = p => (p.source === 'website' || p.source === 'manual') && /e-?transfer/i.test(p.method || '') && !p.etRef && p.amount > 0;
  // A deposit typed as cash that really came by e-transfer (Emmanuel, Nov 23: "$50 cash deposit" on the order,
  // $50 e-transfer from Emmanuel the same day)
  const typedCash = p => (p.source === 'website' || p.source === 'manual') && /cash/i.test(p.method || '') && !p.etRef && !p.depositLine && p.amount > 0;
  const covers = (p, e) => p.amount <= cents(e.amount) && cents(e.amount) - p.amount <= 500;   // same money, or rounded up by ≤ $5
  // Tie the email to that payment: counted once. The payment takes the day the money really came.
  const linkPay = (row, job, p, e, how) => {
    p.etRef = e.ref || e.id || 'linked'; p.bankDate = e.et_date;
    if (e.et_date < p.date) { p.recordedOn = p.date; p.date = e.et_date; }
    row.kind = 'sale'; row.job = job; row.keepCents = cents(e.amount) - p.amount;
    row.note = `${job.pct || job.key} ${job.name || ''} (${how})`.trim();
    touched.add(job);
  };

  // The same money already typed on a sale: same amount, within 5 days. Best name first.
  // The payments typed by hand on sales (e-transfer or cash), listed once: every e-transfer is checked against
  // this short list, not against every sale. Amount and date first, names only for the few that are left.
  const typed = [];
  for (const j of jobs) for (const p of j.payments) if ((p.source === 'website' || p.source === 'manual') && p.amount > 0 && /e-?transfer|cash/i.test(p.method || '')) typed.push({ j, p });
  const sameMoney = e => typed.filter(x => recorded(x.p)
    && x.p.amount === cents(e.amount) && Math.abs(daysBetween(x.p.date, e.et_date)) <= 5)
    .map(x => ({ ...x, sc: nameScore(x.j.name, e.name) })).sort((a, b) => b.sc - a.sc || Math.abs(daysBetween(a.p.date, e.et_date)) - Math.abs(daysBetween(b.p.date, e.et_date)));
  const linkSite = (row, site, e) => {
    site.p.etRef = e.ref || 'linked'; site.p.bankDate = e.et_date;
    row.kind = 'sale'; row.job = site.j; row.note = `${site.j.pct || site.j.key} ${site.j.name || ''} (recorded on the website)`.trim();
  };

  // Pass 1: classify; link website-recorded e-transfers; memo and full-balance matches
  const later = [];
  for (const e of sorted) {
    const row = { e, kind: '', job: null, note: '' };
    rows.push(row);
    if (!e.done) { row.kind = 'notice'; row.note = 'Not completed (notice only)'; continue; }
    if (e.direction === 'out') {
      if (/PREMA/i.test(e.name)) { row.kind = 'prema'; row.note = e.memo ? (/invoice/i.test(e.memo) ? e.memo : 'Prema invoice ' + e.memo) : 'Prema payment, no invoice number in the message'; }
      else if (/ANDREA\s+POSTMA|CALEB\s+POSTMA/i.test(e.name)) { row.kind = 'owner'; row.note = 'To ' + e.name; }
      else {
        // A refund to a customer: same name as a sale paid in the last 60 days, no more than they paid
        const says = /return|refund|cancel|overpa/i.test(e.memo || '');
        const cand = jobs.filter(j => !j.test && j.paid > 0 && cents(e.amount) <= j.paid && inWindow(j, e) && nameScore(j.name, e.name) >= (says ? 2 : 3)
          && (says || cents(e.amount) === j.paid))
          .sort((a, b) => nameScore(b.name, e.name) - nameScore(a.name, e.name) || Math.abs(daysBetween(a.date, e.et_date)) - Math.abs(daysBetween(b.date, e.et_date)))[0];
        if (cand) {
          cand.payments.push({ date: e.et_date, bankDate: e.et_date, method: 'E-transfer refund', amount: -cents(e.amount), fee: 0, source: 'etransfer', etRef: e.ref, note: e.memo || '' });
          // Everything (or most) handed back: the order was cancelled; the sale becomes what was kept
          if (!cand.adjust) cand.adjust = { action: 'cancel', kept: null, note: 'refunded by e-transfer ' + e.et_date + (e.memo ? ': ' + e.memo : '') };
          touched.add(cand);
          row.kind = 'refund'; row.job = cand; row.note = `Refund to ${cand.pct || cand.key} ${cand.name || ''}`.trim();
        } else { row.kind = 'other-out'; row.note = 'Label this one'; }
      }
      continue;
    }
    // 0a. Tied by hand to a sale ("make the invoice" / "it's this invoice" in the app)
    const lk = links.get('et:' + e.id);
    if (lk && !lk.job_key) row.noInvoice = lk.reason || 'no invoice';
    // Marked by hand as a tip to whoever did the work (Ethan Grimmer's $20 "thank you for trying!", Dec 18):
    // money in, but not the shop's and not a sale, so it is never matched to one.
    if (lk && !lk.job_key && /^tip\b/i.test(lk.reason || '')) { row.kind = 'tip'; row.note = 'A tip for whoever did the work: not a sale, no HST'; continue; }
    const tied = lk && lk.job_key ? findJob(lk.job_key) : null;
    if (tied && !notThis(tied, e)) {
      const p = tied.payments.find(p => recorded(p) && covers(p, e)) || tied.payments.find(p => typedCash(p) && covers(p, e));
      if (p) { if (typedCash(p)) { p.note = ((p.note || '') + ' (typed as cash; came by e-transfer)').trim(); p.method = 'E-transfer'; } linkPay(row, tied, p, e, 'tied by hand'); }
      else attach(row, tied, e, 'tied by hand');
      continue;
    }
    // 0. The website (or the app) already recorded this e-transfer against a sale: link it, don't add it twice.
    //    Here only when the name fits (every order has a $50 deposit: Emmanuel's $50 on Nov 23 used to take the
    //    $50 typed on Max Broadbent's order the next day). A payer with another name gets its turn after pass 1.
    const site = sameMoney(e).filter(x => x.sc >= 2)[0];
    if (site) { linkSite(row, site, e); continue; }
    // 0b. The website recorded the e-transfer at the invoice total and a little less came (Sara Carrington, Dec 17:
    //     $491.10 on the order, $491.00 sent, so the $491 sat in "money with no invoice" while the order showed paid
    //     by money that never came). Same name, within 5 days, up to $1 short: it is that payment, at what really came.
    const shortPay = typed.filter(x => recorded(x.p) && x.p.amount > cents(e.amount) && x.p.amount - cents(e.amount) <= 100
      && Math.abs(daysBetween(x.p.date, e.et_date)) <= 5)
      .map(x => ({ ...x, sc: nameScore(x.j.name, e.name) })).filter(x => x.sc >= 2)
      .sort((a, b) => b.sc - a.sc || Math.abs(daysBetween(a.p.date, e.et_date)) - Math.abs(daysBetween(b.p.date, e.et_date)))[0];
    if (shortPay) {
      const by = shortPay.p.amount - cents(e.amount);
      shortPay.p.shortBy = by; shortPay.p.amount = cents(e.amount);
      shortPay.p.note = ((shortPay.p.note || '') + ` ($${(by / 100).toFixed(2)} less came than was recorded)`).trim();
      linkSite(row, shortPay, e); touched.add(shortPay.j);
      continue;
    }
    // 0c. Same name, same amount, within 5 days, but typed on the sale as cash: it is this e-transfer
    const asCash = typed.filter(x => typedCash(x.p) && x.p.amount === cents(e.amount) && Math.abs(daysBetween(x.p.date, e.et_date)) <= 5)
      .map(x => ({ ...x, sc: nameScore(x.j.name, e.name) })).filter(x => x.sc >= 2).sort((a, b) => b.sc - a.sc)[0];
    if (asCash) {
      asCash.p.note = ((asCash.p.note || '') + ' (typed as cash; came by e-transfer)').trim(); asCash.p.method = 'E-transfer';
      linkPay(row, asCash.j, asCash.p, e, 'typed as cash on the sale');
      continue;
    }
    // 1. Memo names the sale
    const pm = /PCT-[A-Z0-9]{4,}/i.exec(e.memo || '');
    const im = /#?\b(5\d{3})\b/.exec(e.memo || '');
    const byMemo = (pm && byPct.get(pm[0].toUpperCase())) || (im && bySeq.get(im[1]));
    if (byMemo && !notThis(byMemo, e)) { attach(row, byMemo, e, 'memo'); continue; }
    // 2. Pays a sale's whole balance, name matches (last name at least)
    const full = open().filter(j => inWindow(j, e) && pays(j, e) && !notThis(j, e)).map(j => ({ j, sc: nameScore(j.name, e.name) }))
      .filter(x => x.sc >= 2).sort((a, b) => b.sc - a.sc)[0];
    if (full) { attach(row, full.j, e, 'name + amount'); continue; }
    // 2b. The invoice was made, and the e-transfer typed onto it, well after the money came (Andrea, Dec 15:
    //     invoices #5069–#5071 for November e-transfers). Same name, same money (or rounded up ≤ $5), up to 75 days
    //     later, and no other e-transfer from them sits beside that payment's own date.
    const late = typed.filter(x => recorded(x.p) && covers(x.p, e)
      && daysBetween(e.et_date, x.p.date) > 5 && daysBetween(e.et_date, x.p.date) <= 75)
      .map(x => ({ ...x, sc: nameScore(x.j.name, e.name) }))
      .filter(x => x.sc >= 2 && !sorted.some(o => o !== e && o.done && o.direction === 'in' && covers(x.p, o) && Math.abs(daysBetween(o.et_date, x.p.date)) <= 5)).sort((a, b) => b.sc - a.sc || (cents(e.amount) - a.p.amount) - (cents(e.amount) - b.p.amount))[0];
    if (late) { linkPay(row, late.j, late.p, e, 'invoice made later'); continue; }
    later.push(row);
  }
  // Pass 2: what is left. First the same money typed on a sale under another name (a spouse or a company paid),
  // then part payments: first and last name must match, one sale only, no more than the balance.
  for (const row of later) {
    const e = row.e;
    const site = sameMoney(e)[0];
    if (site) { linkSite(row, site, e); continue; }
    // Bank deposits tied to a sale by hand are applied after e-transfers (matchDeposits), so take them off the
    // balance here: Louis Magee's $60 was guessed onto #5073 as a part payment while its two cash deposits
    // ($785 + $160, tied by hand) were still to come, and the sale showed overpaid (Dec 17).
    const cands = open().filter(j => inWindow(j, e) && !notThis(j, e) && nameScore(j.name, e.name) >= 3 && cents(e.amount) < j.balance - (handDep.get(j) || 0));
    if (cands.length === 1) { attach(row, cands[0], e, 'name, part payment'); continue; }
    row.kind = 'unmatched-in';
    row.note = (cands.length > 1 ? 'Could be ' + cands.map(j => j.pct || j.key).join(' or ') : 'Not matched to a sale')
      + (e.needs_claim ? '. Had to be claimed: check it reached the bank' : '');
  }
  return { rows, touched };
}

export const ETRANSFER_HEADER = ['Date', 'Name', 'Money in', 'Money out', 'What it is', 'Sale / invoice', 'Reference', 'Message', 'Notes'];

export function etransferTabValues(q, rows, syncedAt) {
  const inQ = d => d >= q.start && d <= q.end;
  const label = { sale: 'Customer payment', 'unmatched-in': 'Money in, no sale found', prema: 'Prema (supplier)', owner: 'Owner / pay', 'other-out': 'Money out, label it', refund: 'Refund to a customer', notice: 'Notice only', tip: 'Tip (not a sale)' };
  const qRows = rows.filter(r => inQ(r.e.et_date));
  const claims = qRows.some(r => r.e.needs_claim);
  const out = [
    ['Interac e-Transfers', q.label, '', '', '', '', '', '', ''],
    ['BMO account', '', 'IN', 'OUT', '', '', '', '', ''],
    ETRANSFER_HEADER,
    ['', `Built by AI Bookkeeper from the BMO e-Transfer emails. Updated ${syncedAt}.` +
      (claims ? ' Before Autodeposit was turned on (Nov 11), e-transfers had to be claimed by hand; those are dated by the notice. A ✋ in Notes marks them.' : ''), '', '', '', '', '', '', ''],
  ];
  let tin = 0, tout = 0;
  for (const r of qRows) {
    const e = r.e, done = r.kind !== 'notice';
    if (done && e.direction === 'in') tin += e.amount;
    if (done && e.direction === 'out') tout += e.amount;
    const note = r.note.replace(/\. Had to be claimed: check it reached the bank/, '');
    out.push([e.et_date, e.name, e.direction === 'in' && done ? e.amount : '', e.direction === 'out' && done ? e.amount : '',
      label[r.kind] || r.kind, r.job ? (r.job.pct || r.job.key) : (r.kind === 'prema' ? e.memo || '' : ''), e.ref || '', e.memo || '',
      (e.needs_claim ? '✋ ' : '') + note]);
  }
  out.push(['', 'Totals', Math.round(tin * 100) / 100, Math.round(tout * 100) / 100, '', '', '', '', '']);
  return out;
}

export const ETRANSFER_TAB_OPTS = { cols: 9, money: [[2, 4]], widths: [[1, 240], [4, 180], [5, 130], [7, 160], [8, 300]] };
