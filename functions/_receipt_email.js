// ════════════════════════════════════════════════════════════════════
// Receipts and bills that arrive by email (Caleb, 2026-12-11: "make sure moving
// forward everything is easy"). Anything forwarded to the intake address that is
// not an order, a TDG document or an e-transfer notice is treated as a receipt:
// the Worker files the PDF (or the email itself) in Google Drive and logs it in
// `receipts`, and attachReceipts() (_bank.js) links it to the statement line with
// the same amount. This file only reads the email; it is pure and testable.
// ════════════════════════════════════════════════════════════════════

const money = s => { const n = parseFloat(String(s).replace(/,/g, '')); return isFinite(n) ? Math.round(n * 100) / 100 : null; };
const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };

export function htmlText(html) {
  return String(html || '').replace(/<(style|script)[\s\S]*?<\/\1>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|tr|td|th|li|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&amp;/g, '&').replace(/&#36;|&dollar;/g, '$').replace(/[ \t]+/g, ' ');
}

function ymd(s) {
  if (!s) return null;
  let m = /(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = /([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})/.exec(s) || null;
  if (m && MONTHS[m[1].toLowerCase()]) return `${m[3]}-${String(MONTHS[m[1].toLowerCase()]).padStart(2, '0')}-${String(m[2]).padStart(2, '0')}`;
  m = /(\d{1,2})\s+([A-Za-z]{3})[a-z]*\.?,?\s+(\d{4})/.exec(s);
  if (m && MONTHS[m[2].toLowerCase()]) return `${m[3]}-${String(MONTHS[m[2].toLowerCase()]).padStart(2, '0')}-${String(m[1]).padStart(2, '0')}`;
  return null;
}

const nice = s => String(s || '').replace(/["<>*_]/g, '').replace(/\s+/g, ' ').trim();
function vendorFrom(name, address) {
  const n = nice(name);
  if (n && !/^(no-?reply|noreply|do-?not-?reply|billing|invoice|receipts?|orders?|auto-?confirm|notifications?|info|support|sales|accounts?)$/i.test(n)) return n.slice(0, 60);
  const host = String(address || '').split('@')[1] || '';
  const parts = host.split('.').filter(p => !/^(mail|email|e|notification|notifications|info|www|ca|com|net|org|co|io)$/i.test(p));
  const core = parts[parts.length - 1] || host.split('.')[0] || 'Receipt';
  return core.charAt(0).toUpperCase() + core.slice(1);
}

const TOTAL_LABELS = [
  /(?:grand|order|invoice)\s+total/i, /total\s+(?:charged|paid|due|amount|payment)/i, /amount\s+(?:paid|charged|due)/i, /payment\s+(?:amount|total)/i,
  /you\s+paid/i, /\bcharged\b/i, /\btotal\b/i, /\bamount\b/i,
  /account\s+balance/i, /balance\s+(?:due|owing)/i,   // bill notices with no PDF (Bell "Your e-bill is ready": "Account balance: $204.54")
];
const AMOUNT = '(?:CA|CAD|C)?\\s*\\$?\\s*(-?[\\d,]+\\.\\d{1,2})(?:\\s*(?:CAD|CA))?';

/** { vendor, date, total, hst, forwarded } from one email. total is null when no amount could be read. */
export function parseReceiptEmail({ subject = '', text = '', html = '', fromName = '', fromAddress = '', date = '' }) {
  const body = (text && text.trim().length > 40 ? text : htmlText(html)) || '';
  let vName = fromName, vAddr = fromAddress, when = ymd(date) || null, forwarded = false;
  // A person forwarded it: the real sender and date are in the forwarded header block
  const f = /-{3,}\s*Forwarded message\s*-{3,}[\s\S]{0,400}?From:\s*(.*?)(?:<([^>\s]+@[^>\s]+)>)?\s*[\r\n]+\s*Date:\s*([^\r\n]+)/i.exec(body)
    || /(?:^|\n)\s*From:\s*(.*?)<([^>\s]+@[^>\s]+)>\s*[\r\n]+\s*(?:Sent|Date):\s*([^\r\n]+)/i.exec(body);
  let from = 0;                                   // where the receipt itself starts (after the forwarder's own note)
  if (f) { forwarded = true; vName = f[1] || ''; vAddr = f[2] || vAddr; when = ymd(f[3]) || when; from = f.index; }
  else if (/^\s*(fwd?|tr)\s*:/i.test(subject)) {
    // Forwarded with no header block we can read: the subject often names the sender, and the body carries a date
    forwarded = true;
    const s = /\bfrom\s+(.{3,60}?)\s*$/i.exec(subject.replace(/^\s*((fwd?|tr|re)\s*:\s*)+/i, ''));
    if (s) { vName = s[1]; vAddr = ''; }
    const d = /(?:invoice date|date of issue|order date|receipt date|paid on|date)[^\n]{0,20}?((?:\d{4}-\d{2}-\d{2})|(?:[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4})|(?:\d{1,2}\s+[A-Za-z]{3,9}\.?,?\s+\d{4}))/i.exec(body);
    if (d) when = ymd(d[1]) || when;
  }
  // Read amounts only from the forwarded email: a note above it ("HST was charged: $53.11 …") is not the receipt
  const flat = body.slice(from).replace(/\r/g, '');
  let total = null;
  for (const label of TOTAL_LABELS) {
    const re = new RegExp(label.source + '[^\\d$-]{0,40}?\\s*' + AMOUNT, 'gi');   // the gap may wrap onto the next line (Gmail wraps forwards at ~78 chars)
    const hits = [...flat.matchAll(re)].map(m => money(m[1])).filter(n => n != null && n !== 0);
    if (hits.length) { total = hits[hits.length - 1]; break; }       // the last "total" on a receipt is the one that was charged
  }
  if (total == null) { const s = new RegExp(AMOUNT, 'i').exec(subject); if (s && /\$|CAD/.test(s[0])) total = money(s[1]); }
  if (total == null) {
    // A card-terminal receipt (Clover, Square) shows the one amount charged and no label beside it: "$95.53" alone
    // (The Links of Kent, Dec 18). Taken only when the receipt holds a single dollar amount, so nothing is guessed.
    const lone = [...new Set([...flat.matchAll(/\$\s?(\d{1,3}(?:,\d{3})+\.\d{2}|\d+\.\d{2})(?!\d)/g)].map(m => money(m[1])).filter(n => n != null && n > 0))];
    if (lone.length === 1) total = lone[0];
  }
  let hst = null;
  const h = new RegExp('(?:G\\.?S\\.?T\\.?\\s*/\\s*H\\.?S\\.?T\\.?|H\\.?S\\.?T\\.?|estimated\\s+tax|sales\\s+tax|\\btax(?:es)?\\b)(?:[^\\d$\\n]{0,30}\\(?\\d{1,2}(?:\\.\\d+)?\\s*%\\)?)?[^\\d$]{0,40}?\\s*' + AMOUNT, 'gi');
  const hh = [...flat.matchAll(h)].map(m => money(m[1])).filter(n => n != null && n > 0 && (total == null || n < Math.abs(total)));
  if (hh.length) hst = hh[hh.length - 1];
  return { vendor: vendorFrom(vName, vAddr), date: when, total, hst, forwarded };
}

/**
 * Total and HST read from a PDF bill or receipt (text lines from pdfTextLines). A PDF's lines are not always in
 * reading order (Bell prints "$23.54" before "Total HST included in this bill"), so an amount counts for a label
 * when it is within 2 lines of it. total: the amount found most often beside a "total / amount due / charged"
 * label (ties: the larger), or `knownTotal` when the PDF shows that amount. hst: the amount beside an HST / tax
 * label that is closest to 13/113 of the total, and not above it by more than 6 cents (tax is per line, so the
 * bill's own figure can differ from 13/113 by a cent or two: Bell Nov 20, $204.54, HST $23.54 not $23.53).
 */
export function receiptFromPdfLines(lines, knownTotal = null) {
  const L = (lines || []).slice(0, 600).map(x => String(x).trim());
  const amtAt = i => { const m = /^\(?-?(?:CA|CAD|C)?\s*\$?\s*([\d,]+\.\d{2})\)?\s*(?:CAD)?\*?$/i.exec(L[i] || ''); return m ? parseFloat(m[1].replace(/,/g, '')) : null; };
  const TAX = /\bH\.?S\.?T\b|G\.?S\.?T\b|\btax(es)?\b/i;
  const beside = (re, not = null) => {
    const out = [];
    L.forEach((l, i) => { if (!re.test(l) || (not && not.test(l)) || amtAt(i) != null) return; for (const j of [i + 1, i - 1, i + 2, i - 2]) { const a = amtAt(j); if (a != null && a > 0) { out.push(a); break; } } });
    return out;
  };
  const all = new Set(L.map((_, i) => amtAt(i)).filter(a => a != null));
  let total = null;
  if (knownTotal != null && all.has(Math.round(Math.abs(knownTotal) * 100) / 100)) total = Math.abs(knownTotal);
  else {
    const n = {};
    for (const a of beside(/total amount|amount due|to be charged|grand total|total due|balance due|amount paid|total charged|^total\b/i, TAX)) n[a] = (n[a] || 0) + 1;
    const best = Object.entries(n).sort((x, y) => y[1] - x[1] || +y[0] - +x[0])[0];
    if (best) total = +best[0];
  }
  if (total == null) return { total: null, hst: null };
  const est = total * 13 / 113;
  const cands = beside(/\bH\.?S\.?T\b|G\.?S\.?T\b|\btax(es)?\b/i).filter(a => a < total && a <= est + 0.06);
  cands.sort((x, y) => Math.abs(x - est) - Math.abs(y - est));
  return { total, hst: cands.length ? cands[0] : null };
}

/** A file name that sorts by date and says what it is: "2026-12-08 Prema 565.00 invoice.pdf" */
export function receiptFilename(r, original, ext) {
  const safe = s => String(s || '').replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim();
  const e = (ext || (/\.([A-Za-z0-9]{2,5})$/.exec(original || '') || [])[1] || 'pdf').toLowerCase();
  const base = safe(String(original || '').replace(/\.[A-Za-z0-9]{2,5}$/, '')).slice(0, 50);
  return [r.date || 'undated', safe(r.vendor).slice(0, 40), r.total != null ? Math.abs(r.total).toFixed(2) : '', base].filter(Boolean).join(' ') + '.' + e;
}

/** Attachments worth filing: PDFs and real pictures (not logos or tracking pixels). */
export function receiptFiles(attachments) {
  return (attachments || []).filter(a => {
    const type = String(a.mimeType || ''), name = String(a.filename || '');
    const size = a.content ? (a.content.byteLength != null ? a.content.byteLength : a.content.length) : 0;
    if (/pdf/i.test(type) || /\.pdf$/i.test(name)) return size > 500;
    if (/^image\/(jpe?g|png|heic|webp)/i.test(type)) return size > 20000 && a.disposition !== 'inline';
    return false;
  }).slice(0, 4);
}
