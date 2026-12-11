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
];
const AMOUNT = '(?:CA|CAD|C)?\\s*\\$?\\s*(-?[\\d,]+\\.\\d{1,2})(?:\\s*(?:CAD|CA))?';

/** { vendor, date, total, hst, forwarded } from one email. total is null when no amount could be read. */
export function parseReceiptEmail({ subject = '', text = '', html = '', fromName = '', fromAddress = '', date = '' }) {
  const body = (text && text.trim().length > 40 ? text : htmlText(html)) || '';
  let vName = fromName, vAddr = fromAddress, when = ymd(date) || null, forwarded = false;
  // A person forwarded it: the real sender and date are in the forwarded header block
  const f = /-{3,}\s*Forwarded message\s*-{3,}[\s\S]{0,400}?From:\s*(.*?)(?:<([^>\s]+@[^>\s]+)>)?\s*[\r\n]+\s*Date:\s*([^\r\n]+)/i.exec(body)
    || /(?:^|\n)\s*From:\s*(.*?)<([^>\s]+@[^>\s]+)>\s*[\r\n]+\s*(?:Sent|Date):\s*([^\r\n]+)/i.exec(body);
  if (f) { forwarded = true; vName = f[1] || ''; vAddr = f[2] || vAddr; when = ymd(f[3]) || when; }
  else if (/^\s*(fwd?|tr)\s*:/i.test(subject)) {
    // Forwarded with no header block we can read: the subject often names the sender, and the body carries a date
    forwarded = true;
    const s = /\bfrom\s+(.{3,60}?)\s*$/i.exec(subject.replace(/^\s*((fwd?|tr|re)\s*:\s*)+/i, ''));
    if (s) { vName = s[1]; vAddr = ''; }
    const d = /(?:invoice date|date of issue|order date|receipt date|paid on|date)[^\n]{0,20}?((?:\d{4}-\d{2}-\d{2})|(?:[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4})|(?:\d{1,2}\s+[A-Za-z]{3,9}\.?,?\s+\d{4}))/i.exec(body);
    if (d) when = ymd(d[1]) || when;
  }
  const flat = body.replace(/\r/g, '');
  let total = null;
  for (const label of TOTAL_LABELS) {
    const re = new RegExp(label.source + '[^\\d$\\n-]{0,40}\\n?\\s*' + AMOUNT, 'gi');
    const hits = [...flat.matchAll(re)].map(m => money(m[1])).filter(n => n != null && n !== 0);
    if (hits.length) { total = hits[hits.length - 1]; break; }       // the last "total" on a receipt is the one that was charged
  }
  if (total == null) { const s = new RegExp(AMOUNT, 'i').exec(subject); if (s && /\$|CAD/.test(s[0])) total = money(s[1]); }
  let hst = null;
  const h = new RegExp('(?:G\\.?S\\.?T\\.?\\s*/\\s*H\\.?S\\.?T\\.?|H\\.?S\\.?T\\.?|estimated\\s+tax|sales\\s+tax|\\btax(?:es)?\\b)(?:[^\\d$\\n]{0,30}\\(?\\d{1,2}(?:\\.\\d+)?\\s*%\\)?)?[^\\d$\\n]{0,40}\\n?\\s*' + AMOUNT, 'gi');
  const hh = [...flat.matchAll(h)].map(m => money(m[1])).filter(n => n != null && n > 0 && (total == null || n < Math.abs(total)));
  if (hh.length) hst = hh[hh.length - 1];
  return { vendor: vendorFrom(vName, vAddr), date: when, total, hst, forwarded };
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
