// Which purchase does this receipt file belong to?  (Andrea's folder of receipts, Jan 2027)
// Pure functions: the page uses them on every file she drops, and the tests run them in node.
//
// A receipt is read into a "doc":   { strong: [amounts that are its total], weak: [every other amount on it],
//                                     dates: ['2026-10-12', …], text: 'lower-case words on it', readBy }
// A purchase is a statement line:   { lineId, account, date, amount (always positive), name, description }
// matchDoc() answers { line, why } when it is sure, { choices, why } when a person should pick, or null.

const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  january: 1, february: 2, march: 3, april: 4, june: 6, july: 7, august: 8, september: 9, october: 10, november: 11, december: 12 };
const pad = n => String(n).padStart(2, '0');
const ymd = (y, m, d) => {
  y = +y; m = +m; d = +d;
  if (y < 100) y += 2000;
  if (!(y >= 2015 && y <= 2099 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
  const t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCMonth() === m - 1 ? `${y}-${pad(m)}-${pad(d)}` : null;
};
const dayNo = s => Math.round(Date.parse(s + 'T12:00:00Z') / 864e5);
export const dayGap = (from, to) => dayNo(to) - dayNo(from);

/** Every dollars-and-cents amount in a piece of text: "1,234.56", "$45.67", "45.67 CAD". Not "13.000%", not "3.5". */
export function moneyIn(s) {
  const out = [];
  const re = /(?<![\d.,])(\d{1,3}(?:,\d{3})+|\d{1,7})\.(\d{2})(?![\d%])/g;
  let m;
  while ((m = re.exec(String(s || '')))) { const v = parseFloat(m[1].replace(/,/g, '') + '.' + m[2]); if (v > 0) out.push(v); }
  return out;
}

/** Every date in a piece of text, as YYYY-MM-DD. A bare 03/04/2026 could be either way round: both are kept. */
export function datesIn(s, maxDay) {
  const t = String(s || ''), out = new Set();
  const add = d => { if (d && (!maxDay || d <= maxDay)) out.add(d); };
  let m;
  const iso = /(?<!\d)(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)/g;
  while ((m = iso.exec(t))) add(ymd(m[1], m[2], m[3]));
  const mdy = /\b([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d{2})\b/g;
  while ((m = mdy.exec(t))) { const mo = MONTHS[m[1].toLowerCase()]; if (mo) add(ymd(m[3], mo, m[2])); }
  const dmy = /(?<!\d)(\d{1,2})(?:st|nd|rd|th)?[\s-]+([A-Za-z]{3,9})\.?,?[\s-]+(20\d{2}|\d{2})(?!\d)/g;
  while ((m = dmy.exec(t))) { const mo = MONTHS[m[2].toLowerCase()]; if (mo) add(ymd(m[3], mo, m[1])); }
  const num = /(?<![\d/.-])(\d{1,2})[/-](\d{1,2})[/-](20\d{2}|\d{2})(?![\d/-])/g;
  while ((m = num.exec(t))) { add(ymd(m[3], m[1], m[2])); add(ymd(m[3], m[2], m[1])); }
  return [...out].sort();
}

const TOTAL = /grand total|total amount|amount due|balance due|total due|amount paid|total paid|total charged|payment amount|amount charged|order total|invoice total|total payment|amount payable|total \(?cad\)?|\btotal\s*:|^\s*total\b|\btotal\s+\$|charged to|paid by/i;
const NOT_TOTAL = /sub\s*-?\s*total|total\s+tax|tax\s+total|total\s+sav|total\s+items|total\s+qty|total\s+quantity|total\s+before|total\s+units|total\s+discount|total\s+hours/i;
const TAX = /\bH\.?S\.?T\b|\bG\.?S\.?T\b|\btax(es)?\b/i;

/**
 * Read the words of a receipt (PDF text lines) and its file name into a doc.
 * strong = amounts beside a "total / amount due / amount paid" label, and any amount in the file name.
 */
export function readText(lines, fileName, today) {
  const L = (lines || []).slice(0, 1500).map(x => String(x));
  const strong = new Set(), all = new Set();
  L.forEach((l, i) => {
    const here = moneyIn(l);
    here.forEach(a => all.add(a));
    if (!TOTAL.test(l) || NOT_TOTAL.test(l)) return;
    if (here.length) { strong.add(here[here.length - 1]); return; }      // "Total   $45.67": the last amount on the line
    for (const j of [i + 1, i - 1, i + 2]) {                              // label on one line, amount on the next
      const a = moneyIn(L[j] || '');
      if (a.length && !TAX.test(L[j]) && !NOT_TOTAL.test(L[j])) { strong.add(a[a.length - 1]); break; }
    }
  });
  const base = String(fileName || '').replace(/\.[A-Za-z0-9]{2,5}$/, '');
  moneyIn(base.replace(/[_]/g, ' ')).forEach(a => { strong.add(a); all.add(a); });
  const text = (L.join('\n') + '\n' + base).toLowerCase();
  const maxDay = today ? new Date(Date.parse(today + 'T12:00:00Z') + 3 * 864e5).toISOString().slice(0, 10) : null;
  const dates = datesIn(L.join('\n') + '\n' + base.replace(/_/g, ' '), maxDay);
  return { strong: [...strong], weak: [...all].filter(a => !strong.has(a)), dates, text,
    refund: /credit memo|credit note|\brefund(ed)?\b|\breturn(ed)? (authori|merch)/i.test(text), readBy: L.some(x => x.trim()) ? 'text' : (strong.size ? 'name' : null) };
}

/** A doc from what the AI read off a photo or a scanned page. */
export function docFromAi(r, fileName, today) {
  const total = Math.abs(parseFloat(r && r.total));
  const base = readText([], fileName, today);
  const date = /^\d{4}-\d{2}-\d{2}$/.test((r && r.date) || '') ? r.date : null;
  return { strong: [...new Set([...(total > 0 ? [Math.round(total * 100) / 100] : []), ...base.strong])], weak: base.weak,
    dates: [...new Set([...(date ? [date] : []), ...base.dates])].sort(),
    text: [r && r.vendor, r && r.notes, base.text].filter(Boolean).join('\n').toLowerCase(),
    vendor: (r && r.vendor) || '', refund: !!(r && r.refund), readBy: total > 0 ? 'ai' : base.readBy };
}

const GENERIC = new Set(['payment', 'purchase', 'debit', 'card', 'interac', 'transfer', 'etransfer', 'canada', 'ontario', 'chatham', 'london', 'windsor', 'toronto',
  'store', 'stores', 'limited', 'from', 'with', 'sent', 'online', 'services', 'service', 'pre-authorized', 'authorized', 'bill', 'inc', 'ltd', 'corp', 'company', 'the', 'and', 'for']);
const words = s => (String(s || '').toLowerCase().match(/[a-z][a-z0-9&'-]{2,}/g) || []).filter(w => !GENERIC.has(w));
/** Does the receipt name the same place as the statement line? (one real word in common) */
export function sameName(doc, l) {
  const t = doc.text || '';
  const lw = [...new Set(words(l.name + ' ' + l.description))].filter(w => w.length >= 4);
  if (lw.some(w => t.includes(w))) return true;
  const ln = (l.name + ' ' + l.description).toLowerCase();
  return words(doc.vendor).filter(w => w.length >= 4).some(w => ln.includes(w));
}

// A purchase is charged from 5 days before the date on the receipt (a deposit, a pre-order) to 45 days after
// (a bill paid later). "Tight" is the window for a receipt whose total could not be told from its other amounts.
const gapOf = (doc, l) => {
  if (!doc.dates.length) return null;
  let best = null;
  for (const d of doc.dates) { const g = dayGap(d, l.date); const score = g >= 0 ? g : -g * 3; if (best == null || score < best.score) best = { g, score }; }
  return best;
};
const inWindow = g => g && g.g >= -5 && g.g <= 45;
const tight = g => g && g.g >= -3 && g.g <= 10;
const same = (a, b) => Math.abs(a - b) < 0.006;

export function matchDoc(doc, purchases) {
  if (!doc) return null;
  // A long list of amounts (a supplier's statement, a bank statement that was not recognised) is not one receipt:
  // any of its figures could equal some purchase by chance, so nothing is tied unless the name agrees as well.
  const big = doc.strong.length + doc.weak.length > 60;
  const S = [], W = [];
  for (const l of purchases || []) {
    if (doc.strong.some(a => same(a, l.amount))) S.push(l);
    else if (!big && l.amount >= 5 && doc.weak.some(a => same(a, l.amount))) W.push(l);
  }
  const rank = list => list.map(l => ({ l, g: gapOf(doc, l), n: sameName(doc, l) }))
    .sort((a, b) => (b.n - a.n) || ((a.g ? a.g.score : 1e6) - (b.g ? b.g.score : 1e6)) || a.l.date.localeCompare(b.l.date));
  if (S.length) {
    const r = rank(S);
    if (!doc.dates.length) {                         // no date on it: the amount alone has to settle it
      const named = r.filter(x => x.n);
      if (named.length === 1) return { line: named[0].l, why: 'same amount, same name' };
      if (r.length === 1 && !big && r[0].l.amount >= 5) return { line: r[0].l, why: 'the only purchase of that amount' };
      return { choices: r.slice(0, 6).map(x => x.l), why: 'the amount fits, and there is no date on the receipt to be sure' };
    }
    const ok = r.filter(x => inWindow(x.g));
    if (ok.length) {
      const a = ok[0], b = ok[1];
      // two purchases of the same amount, equally likely: let a person look
      if (b && a.n === b.n && Math.abs(a.g.score - b.g.score) < 0.5 && a.l.date !== b.l.date) return { choices: ok.slice(0, 6).map(x => x.l), why: 'two purchases of that amount, equally close to the date' };
      if (a.n) return { line: a.l, why: 'same amount, same name, date fits' };
      // The name on the statement line is not on the receipt (AMZN MKTP vs Amazon.ca): the amount has to be a real
      // total, and the charge has to be within days of the receipt, not weeks.
      if (!big && a.l.amount >= 5 && tight(a.g)) return { line: a.l, why: 'same amount, charged within days of the receipt' };
      return { choices: ok.slice(0, 6).map(x => x.l), why: 'the amount fits, the name does not' };
    }
    return { choices: r.slice(0, 6).map(x => x.l), why: 'the amount matches, the date does not' };
  }
  if (W.length) {
    const r = rank(W).filter(x => tight(x.g));
    const named = r.filter(x => x.n);
    if (named.length === 1) return { line: named[0].l, why: 'an amount on it, the name and the date all fit' };
    if (named.length > 1) return { choices: named.slice(0, 6).map(x => x.l), why: 'more than one purchase fits' };
    if (r.length && r.length <= 3) return { choices: r.map(x => x.l), why: 'an amount on it and the date fit, the name does not' };
  }
  return null;
}

/** Is the whole receipt from before the books start? (then it is kept, and nobody is asked about it) */
export function olderThan(doc, firstDay) {
  return !!(doc && firstDay && doc.dates.length && doc.dates.every(d => d < firstDay));
}

/** Files worth looking at: PDFs and pictures. Everything else on the drive is left alone. */
export function fileKind(name, type) {
  const n = String(name || '').toLowerCase(), t = String(type || '').toLowerCase();
  if (/^(\.|~\$)|^thumbs\.db$|^desktop\.ini$/.test(n.split('/').pop())) return '';
  if (/\.pdf$/.test(n) || t === 'application/pdf') return 'pdf';
  if (/\.(jpe?g|png|webp|gif|heic|heif|tiff?|bmp)$/.test(n) || /^image\//.test(t)) return 'image';
  return '';
}
