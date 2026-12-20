// ════════════════════════════════════════════════════════════════════
// Email Worker: *@aibookkeeper.ca → book the order
//
// Flow per message:
//   1. Who is it for?  orders-<token>@aibookkeeper.ca → profiles.intake_token
//   2. What is it?
//        • Gmail's forwarding-confirmation email → store the code so the
//          user can read it in Settings and confirm the filter
//        • a pctires.ca "New Order" email (direct, or forwarded by Gmail —
//          Gmail keeps the original From and adds X-Forwarded-For)
//        • anything else → logged as ignored
//   3. Parse → book (invoice + ledger rows) → log the outcome.
//
// Nothing is ever bounced or replied to. The raw email is not stored.
// ════════════════════════════════════════════════════════════════════

import PostalMime from 'postal-mime';
import { parseOrderEmail } from '../../../functions/_pctires_order.js';
import { bookOrder, logIntake, userForIntakeAddress, saveWebOrder } from '../../../functions/_order_intake.js';
import { runHealthCheck, healthEmail, booksUserId } from '../../../functions/_health.js';
import { syncStripe, localDate } from '../../../functions/_stripe.js';
import { isTdgDocEmail, parseTdgEmail, saveTdgDoc, TDG_BOOKS_FROM } from '../../../functions/_tdg.js';
import { isTdgStatementEmail, parseTdgStatementPdf, saveTdgStatement, pdfTextLines } from '../../../functions/_tdg_statement.js';
import { isEtransferEmail, parseEtransferEmail, saveEtransfer } from '../../../functions/_etransfer.js';
import { writeBooksTabs } from '../../../functions/_books_tabs.js';
import { EmailMessage } from 'cloudflare:email';
import { findMissedOrders, missedOrdersEmail } from '../../../functions/_missed_orders.js';
import { writeHouseholdSheet } from '../../../functions/_household_sheet.js';
import { weeklyReport, weeklyEmail } from '../../../functions/_weekly.js';
import { getGoogleAccessToken } from '../../../functions/_google.js';
import { uploadToDrive } from '../../../functions/_drive.js';
import { parseReceiptEmail, receiptFilename, receiptFiles, receiptFromPdfLines } from '../../../functions/_receipt_email.js';
import { isBooksReply, replyText, isYes, isNo, REPLY_TAG, REPLY_SENDERS, proposalText } from '../../../functions/_email_reply.js';
import { emailHtml, emailPlain } from '../../../functions/_email_format.js';
import { readTdgPdf, fillTdgPdfFields } from '../../../functions/_tdg_pdf.js';
import { receiptAsksToTell, markReceiptAsksTold, receiptAskEmail } from '../../../functions/_receipt_asks.js';

const ORDER_SENDERS = /@pctires\.ca$/i;
const STRIPE_CRON = '15 */4 * * *';   // must match wrangler.toml
const WEEKLY_CRON = '0 12 * * MON';   // Monday 7am Toronto (8am in summer): the what's-unfinished email; must match wrangler.toml
const MISSED_CRON = '*/15 * * * *';   // paid-but-not-placed order alarm; must match wrangler.toml

const bytesOf = a => a.content instanceof Uint8Array ? a.content : new Uint8Array(a.content);

/** File one attachment (or the email itself) in the books' Google Drive. Returns { ok, url } or { ok:false, error }. */
async function fileToDrive(env, userId, folderPath, filename, mimeType, bytes) {
  const tok = await getGoogleAccessToken(env, userId);
  if (!tok.ok) return { ok: false, error: tok.error || 'No Google access' };
  return uploadToDrive(tok.accessToken, { folderPath, filename, mimeType, bytes });
}

/**
 * Anything else that reaches the intake address is a receipt or a bill (Caleb, Dec 11): file the PDF, or the
 * email itself when there is no attachment, under "AI Bookkeeper Receipts/<year>/From email" and log it in
 * `receipts`. The statement line with the same amount picks it up on the next sync (attachReceipts).
 */
async function fileReceiptEmail(env, userId, parsedMail, { subject, headerFrom, to, fwdFor }) {
  const msgId = String(parsedMail.messageId || '').slice(0, 200) || null;
  if (msgId) {
    const seen = await env.DB.prepare('SELECT id FROM receipts WHERE ref = ?1 LIMIT 1').bind(msgId).first().catch(() => null);
    if (seen) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'receipt', status: 'duplicate', detail: 'This email was already filed' }); return; }
  }
  const files = receiptFiles(parsedMail.attachments);
  // Notices about a payment are not receipts ("Payment was declined", "service suspended", "card expiring")
  const notice = /declined|suspended|failed|unsuccessful|expir|reminder|past due|overdue|will be updated|action required|verify|shipped|out for delivery|delivered|cancel/i.test(subject);
  const looksLikeOne = !notice && /receipt|invoice|order|payment|bill|statement|confirmation|re[cç]u|facture/i.test(subject);
  if ((!files.length && !looksLikeOne) || (notice && !files.some(a => /pdf/i.test(a.mimeType || '') || /\.pdf$/i.test(a.filename || '')))) {
    await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'ignored', status: 'info', detail: 'Not an order, and nothing that looks like a receipt' + (fwdFor ? ` (forwarded by ${fwdFor})` : '') });
    return;
  }
  const sent = parsedMail.date ? new Date(parsedMail.date) : new Date();
  const r = parseReceiptEmail({ subject, text: parsedMail.text || '', html: parsedMail.html || '', fromName: parsedMail.from?.name || '', fromAddress: headerFrom, date: localDate(sent.toISOString()) });
  // A PDF bill says its own total and HST: read them (Dec 16: Bell's HST is per line, $23.54 on a $204.54 bill,
  // not the 13/113 estimate of $23.53). The PDF wins over a forwarder's note; for a direct email it must show the
  // same total as the email. Only the first pages are read (CPU).
  try {
    const pdf = files.find(a => /pdf/i.test(a.mimeType || '') || /\.pdf$/i.test(a.filename || ''));
    const bytes = pdf ? bytesOf(pdf) : null;
    if (bytes && bytes.length < 3e6) {
      const p = receiptFromPdfLines(await pdfTextLines(bytes, { maxStreams: 3 }), r.forwarded ? null : r.total);
      if (p.total != null && (r.total == null || r.forwarded || Math.abs(Math.abs(r.total) - p.total) < 0.005)) {
        r.total = p.total; r.fromPdf = true;
        if (p.hst != null) r.hst = p.hst;
      }
    }
  } catch (e) { r.pdfError = e.message; }
  const year = (r.date || localDate(sent.toISOString())).slice(0, 4);
  const folder = ['AI Bookkeeper Receipts', year, 'From email'];
  const urls = [], names = [];
  let err = '';
  if (files.length) {
    for (const a of files) {
      const name = receiptFilename(r, a.filename || 'receipt', /pdf/i.test(a.mimeType || '') ? 'pdf' : null);
      const up = await fileToDrive(env, userId, folder, name, a.mimeType || 'application/pdf', bytesOf(a));
      if (up.ok) { urls.push(up.url); names.push(name); } else err = up.error;
    }
  } else {
    const html = parsedMail.html || `<pre>${String(parsedMail.text || '').replace(/[<&]/g, c => (c === '<' ? '&lt;' : '&amp;'))}</pre>`;
    const page = `<!doctype html><meta charset="utf-8"><title>${subject.replace(/[<&]/g, '')}</title><p style="font:13px sans-serif;color:#555">From ${headerFrom} · ${sent.toISOString()} · ${subject.replace(/[<&]/g, '')}</p><hr>${html}`;
    const name = receiptFilename(r, subject.slice(0, 50) || 'email', 'html');
    const up = await fileToDrive(env, userId, folder, name, 'text/html', new TextEncoder().encode(page));
    if (up.ok) { urls.push(up.url); names.push(name); } else err = up.error;
  }
  if (!urls.length) {
    await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'receipt', status: 'error', detail: 'Could not file it in Drive: ' + err });
    return;
  }
  await env.DB.prepare('INSERT INTO receipts (rcpt_date, vendor, total, hst, category, account, drive_url, source, ref, filename) VALUES (?1,?2,?3,?4,NULL,NULL,?5,?6,?7,?8)')
    .bind(r.date, r.vendor, r.total != null ? Math.abs(r.total) : 0, r.hst, urls[0], r.forwarded ? 'email-forward' : 'email', msgId, names[0]).run();
  await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'receipt', status: r.total != null ? 'booked' : 'needs_review',
    detail: `${r.vendor}${r.total != null ? ' $' + Math.abs(r.total).toFixed(2) : ' (no amount read: it is filed, but will not link to a line by itself)'}${r.date ? ' ' + r.date : ''} → ${names.join(', ')}`,
    payload: { ...r, urls } });
}

/** The books' own intake address: replies to our emails come back to the Worker through it. */
async function replyAddress(env, userId) {
  try {
    const uid = userId || await booksUserId(env);
    const rows = (await env.DB.prepare('SELECT user_id, intake_token FROM profiles WHERE intake_token IS NOT NULL').all()).results || [];
    const row = rows.find(r => r.user_id === uid) || null;
    return row ? `orders-${row.intake_token}@${env.INTAKE_DOMAIN || 'aibookkeeper.ca'}` : null;
  } catch (e) { return null; }
}

/**
 * Old emails sent to the books in one go: in Gmail, tick the emails → ⋮ → "Forward as attachment". Each attached
 * email is read as the original (its own sender, subject and date). Used for the TDG invoice PDF backfill
 * (Caleb, Dec 11: "save it all to Drive"); anything that is not a TDG invoice / credit memo is counted and left.
 * One Google token and one folder lookup per year for the whole batch (Workers Free: 50 subrequests).
 */
async function fileAttachedEmails(env, userId, emls, { subject, headerFrom, to }) {
  const tok = await getGoogleAccessToken(env, userId);
  const folders = {};
  let filed = 0, known = 0, added = 0, skipped = 0, failed = 0; const notes = [];
  for (const a of emls.slice(0, 20)) {
    let inner;
    try { inner = await PostalMime.parse(bytesOf(a)); } catch (e) { failed++; continue; }
    const s = inner.subject || '', f = inner.from?.address || '';
    if (!/tirediscountergroup\.ca$/i.test(f) || !isTdgDocEmail(s, f)) { skipped++; continue; }
    const doc = parseTdgEmail({ subject: s, text: inner.text || String(inner.html || '').replace(/<[^>]+>/g, ' ') });
    if (!doc.ok || !inner.date) { failed++; notes.push((s.match(/#(\w+)/) || [])[1] || 'unread'); continue; }
    const docDate = localDate(new Date(inner.date).toISOString());
    const had = await env.DB.prepare('SELECT drive_url FROM tdg_docs WHERE number = ?1').bind(doc.number).first().catch(() => null);
    if (!had) { if (!(await saveTdgDoc(env, doc, docDate, docDate < TDG_BOOKS_FROM ? 'archive' : 'forward'))) { failed++; continue; } added++; } else known++;
    if (had && had.drive_url) continue;
    const pdf = (inner.attachments || []).find(x => /pdf/i.test(x.mimeType || '') || /\.pdf$/i.test(x.filename || ''));
    if (!pdf || !tok.ok) { if (!pdf) notes.push(doc.number + ' no PDF'); continue; }
    const year = docDate.slice(0, 4);
    const up = await uploadToDrive(tok.accessToken, { folderPath: ['AI Bookkeeper Receipts', year, 'TDG'], folderId: folders[year], filename: `${doc.number}${doc.so ? ' ' + doc.so : ''}.pdf`, mimeType: 'application/pdf', bytes: bytesOf(pdf) });
    if (up.ok) { folders[year] = up.folderId; filed++; await env.DB.prepare('UPDATE tdg_docs SET drive_url = ?2 WHERE number = ?1').bind(doc.number, up.url).run(); }
    else { failed++; notes.push(doc.number + ' ' + up.error); }
  }
  await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg', status: failed ? 'needs_review' : 'booked',
    detail: `Attached emails: ${emls.length}. TDG PDFs filed ${filed}, already known ${known}, new ${added}, not TDG ${skipped}, failed ${failed}${emls.length > 20 ? ' (only the first 20 were read)' : ''}${notes.length ? ' · ' + notes.slice(0, 8).join('; ') : ''}`.slice(0, 480) });
}

const ASK_EMAIL_URL = 'https://aibookkeeper.ca/api/ask-email';
async function ticketCall(env, userId, kind, fields) {
  const id = crypto.randomUUID();
  await env.DB.prepare('INSERT INTO email_asks (id, user_id, kind, question, proposal_id, sender) VALUES (?1,?2,?3,?4,?5,?6)')
    .bind(id, userId, kind, fields.question || null, fields.proposalId || null, fields.sender || null).run();
  const res = await fetch(ASK_EMAIL_URL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ticket: id }) });
  const body = await res.json().catch(() => ({}));
  return { ok: res.ok, body };
}

/**
 * Andrea or Caleb replied to one of our emails (or wrote to the books with "Books" / "Ask" in the subject).
 * Their words go to the Ask box; anything it wants to change comes back as a list with "Reply YES to save".
 * A YES / NO reply to that settles it. Answers always go to the books inbox (ALERT_TO), whoever wrote.
 */
async function handleBooksReply(env, userId, parsedMail, { subject, headerFrom, to }) {
  const auth = ((parsedMail.headers || []).filter(h => /^authentication-results$/i.test(h.key)).map(h => h.value).join(' ')) || '';
  if (auth && !/(dkim|spf)=pass/i.test(auth)) {
    await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'reply', status: 'needs_review', detail: 'Reply not accepted: the sender could not be verified' });
    return;
  }
  const replyTo = await replyAddress(env, userId);
  const text = replyText(parsedMail.text || '', parsedMail.html || '');
  const tag = (REPLY_TAG.exec(subject) || [])[1] || '';
  const send = (subj, body) => sendAlert(env, { subject: subj, text: body + '\n\n(Reply to this email to answer or to ask something else.)', replyTo });
  if (!text) { await send('AI Bookkeeper: I did not see a message', 'Your reply came through empty. Write what you want above the quoted email and send it again.'); return; }

  // YES / NO to a list of changes we sent
  if (tag && (isYes(text) || isNo(text))) {
    const p = await env.DB.prepare("SELECT id FROM ask_proposals WHERE user_id = ?1 AND substr(id, 1, 8) = ?2 AND applied_at IS NULL AND cancelled_at IS NULL AND created_at >= datetime('now','-1 day')").bind(userId, tag.toLowerCase()).first();
    if (!p) { await send('AI Bookkeeper: that one has expired', 'Those changes are more than a day old, or were already saved or cancelled. Tell me again what you want changed.'); return; }
    const r = await ticketCall(env, userId, isYes(text) ? 'apply' : 'cancel', { proposalId: p.id, sender: headerFrom });
    const b = r.body || {};
    const msg = !r.ok ? 'That did not save: ' + (b.error || 'unknown error') + '. Nothing was changed.'
      : b.cancelled ? 'Cancelled. Nothing was changed.'
      : b.invoice ? `Saved as invoice #${b.invoice.invNum} for $${Number(b.invoice.total).toFixed(2)}. Open it in the app (Invoices) to download the PDF.`
      : `Saved${b.business || b.household ? ': ' + [b.business ? b.business + ' business line(s)' : '', b.household ? b.household + ' household line(s)' : ''].filter(Boolean).join(', ') : ''}. The sheet updates in a minute or two.`;
    await send('AI Bookkeeper: ' + (!r.ok ? 'not saved' : b.cancelled ? 'cancelled' : 'saved'), msg);
    await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'reply', status: r.ok ? 'booked' : 'error', detail: msg.slice(0, 200) });
    return;
  }

  // Anything else is a question or an instruction for the Ask box
  const r = await ticketCall(env, userId, 'ask', { question: text, sender: headerFrom });
  const b = r.body || {};
  if (!r.ok || !b.answer) {
    await send('AI Bookkeeper: I could not answer that', 'Something went wrong on my side (' + (b.error || 'no answer') + '). Nothing was changed. Try again, or ask in the app.');
    await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'reply', status: 'error', detail: String(b.error || 'no answer').slice(0, 200) });
    return;
  }
  // The Ask box words its answers for the app's Confirm button; in an email the answer is a YES reply
  b.answer = String(b.answer).replace(/\s*Nothing is saved until you tap Confirm\./i, '').replace(/when you tap Confirm/i, 'when you reply YES').replace(/tap Confirm/gi, 'reply YES').trim();
  const quoted = '> ' + text.split('\n').slice(0, 12).join('\n> ');
  if (b.proposal) {
    const pid = String(b.proposal.id).slice(0, 8);
    await send(`AI Bookkeeper: reply YES to save [confirm ${pid}]`, `${b.answer}\n\n${proposalText(b.proposal)}\n\nReply YES to save this, or NO to cancel. Nothing is changed until you do. (Good for 24 hours.)\n\n${quoted}`);
  } else {
    await send('AI Bookkeeper: answer', `${b.answer}\n\n${quoted}`);
  }
  await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'reply', status: 'booked', detail: (b.proposal ? 'Proposal sent for YES/NO: ' : 'Answered: ') + text.slice(0, 160) });
}

export default {
  async email(message, env, ctx) {
    const to = message.to || '';
    const envelopeFrom = message.from || '';
    let parsedMail;
    let rawText = '';
    try {
      rawText = await new Response(message.raw).text();
      parsedMail = await PostalMime.parse(rawText, { forceRfc822Attachments: true });
    } catch (e) {
      await logIntake(env, { to, from: envelopeFrom, subject: '', kind: 'error', status: 'error', detail: 'MIME parse failed: ' + e.message });
      return;
    }
    const subject = parsedMail.subject || '';
    const headerFrom = parsedMail.from?.address || envelopeFrom;
    // Gmail forwarding: original sender stays in From; the forwarding mailbox is in X-Forwarded-For
    const fwdFor = (parsedMail.headers || []).find(h => /^x-forwarded-for$/i.test(h.key))?.value || '';
    const userId = await userForIntakeAddress(env, to);

    // ── Gmail forwarding confirmation ──
    if (/forwarding confirmation/i.test(subject) || /forwarding-noreply@google\.com/i.test(headerFrom)) {
      // Gmail puts the code in the subject: "(#123456789) Gmail Forwarding Confirmation - Receive Mail from …"
      // and the body is often HTML-only, so look in subject, text, then de-tagged HTML.
      const text = parsedMail.text || '';
      const htmlText = String(parsedMail.html || '').replace(/<[^>]+>/g, ' ');
      const rawSubject = message.headers?.get?.('subject') || '';
      // Quoted-printable soft line breaks can split the body; digits survive, so fall back to the raw message.
      const rawFlat = rawText.replace(/=\r?\n/g, '');
      const hay = [subject, rawSubject, text, htmlText, rawFlat].join(' \n ');
      const code = (/\(#?(\d{6,12})\)/.exec(subject + ' ' + rawSubject) || /confirmation code:?\s*(\d{6,12})/i.exec(hay) || /\b(\d{9})\b/.exec(hay) || [])[1] || '';
      // Google now sends a confirmation LINK (mail.google.com/mail/vf-…) instead of a code; keep matching the old host too.
      const link = (/https:\/\/mail(?:-settings)?\.google\.com\/mail\/(?:vf-|u\/\d+\/)?[^\s)>"']+/i.exec(hay) || [])[0] || '';
      const detail = code ? code : link ? 'Confirmation link received — click it in Settings' : '(no code or link found)';
      await logIntake(env, { userId, to, from: headerFrom, subject: subject || rawSubject, kind: 'gmail_verify', status: 'info', detail,
        payload: { code, link, debug: (code || link) ? undefined : { rawSubject, textLen: text.length, htmlLen: htmlText.length, text: text.slice(0, 4000) } } });
      return;
    }

    if (!userId) {
      await logIntake(env, { to, from: headerFrom, subject, kind: 'ignored', status: 'needs_review', detail: 'No account matches this intake address' });
      return;
    }

    // ── Several old emails forwarded as attachments by one of us (backfill) ──
    const emls = (parsedMail.attachments || []).filter(a => /message\/rfc822/i.test(a.mimeType || '') || /\.eml$/i.test(a.filename || ''));
    const authRes = ((parsedMail.headers || []).filter(h => /^authentication-results$/i.test(h.key)).map(h => h.value).join(' ')) || '';
    if (emls.length && REPLY_SENDERS.test(String(headerFrom).trim()) && (!authRes || /(dkim|spf)=pass/i.test(authRes))) {
      try { await fileAttachedEmails(env, userId, emls, { subject, headerFrom, to }); }
      catch (e) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg', status: 'error', detail: 'Attached emails not handled: ' + e.message }); }
      return;
    }

    // ── A reply to one of our emails, or a note to the books from Andrea / Caleb ──
    if (isBooksReply(subject, headerFrom)) {
      try { await handleBooksReply(env, userId, parsedMail, { subject, headerFrom, to }); }
      catch (e) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'reply', status: 'error', detail: 'Reply not handled: ' + e.message }); }
      return;
    }

    // ── TDG monthly Statement of Account (PDF attached) ──
    if (isTdgStatementEmail(subject, headerFrom)) {
      const pdf = (parsedMail.attachments || []).find(a => /pdf/i.test(a.mimeType || '') || /\.pdf$/i.test(a.filename || ''));
      if (!pdf) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg_statement', status: 'needs_review', detail: 'No PDF attached' }); return; }
      const bytes = pdf.content instanceof Uint8Array ? pdf.content : new Uint8Array(pdf.content);
      const st = await parseTdgStatementPdf(bytes);
      if (!st.ok) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg_statement', status: 'needs_review', detail: st.error }); return; }
      await saveTdgStatement(env, st, pdf.filename);
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg_statement', status: 'booked',
        detail: `Statement ${st.date}: balance $${st.balance.toFixed(2)}, ${st.docs.length} open item(s)`, payload: st });
      return;
    }

    // ── TDG invoice or credit memo? (phase 3) ──
    if (isTdgDocEmail(subject, headerFrom)) {
      const doc = parseTdgEmail({ subject, text: parsedMail.text || String(parsedMail.html || '').replace(/<[^>]+>/g, ' ') });
      if (!doc.ok) {
        await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg', status: 'needs_review', detail: 'TDG email not read: ' + doc.error });
        return;
      }
      const sent = parsedMail.date ? new Date(parsedMail.date) : new Date();
      // A forwarded copy (backfill of old invoices): the document date is the ORIGINAL email's, from the forwarded
      // header block. Without it a doc we don't already know is not saved (today's date would put it in this month).
      const isFwd = /^\s*(fwd?|tr)\s*:/i.test(subject);
      let docDate = localDate(sent.toISOString()), known = true;
      if (isFwd) {
        const r = parseReceiptEmail({ subject, text: parsedMail.text || '', html: parsedMail.html || '', fromName: '', fromAddress: headerFrom, date: '' });
        if (r.forwarded && r.date && /^\d{4}-\d\d-\d\d$/.test(r.date)) docDate = r.date;
        else known = !!(await env.DB.prepare('SELECT number FROM tdg_docs WHERE number = ?1').bind(doc.number).first().catch(() => null));
      }
      if (!known) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg', status: 'needs_review', detail: `Forwarded ${doc.number}: could not read the original date, not saved` }); return; }
      const saved = await saveTdgDoc(env, doc, docDate, isFwd ? 'forward' : 'email');
      // File TDG's own PDF with the books (audit copy), and link it from the Amex line
      let filed = '';
      try {
        const pdf = (parsedMail.attachments || []).find(a => /pdf/i.test(a.mimeType || '') || /\.pdf$/i.test(a.filename || ''));
        if (saved && pdf) {
          const up = await fileToDrive(env, userId, ['AI Bookkeeper Receipts', docDate.slice(0, 4), 'TDG'], `${doc.number}${doc.so ? ' ' + doc.so : ''}.pdf`, 'application/pdf', bytesOf(pdf));
          if (up.ok) { await env.DB.prepare('UPDATE tdg_docs SET drive_url = ?2 WHERE number = ?1').bind(doc.number, up.url).run(); filed = ' · PDF filed'; }
          else filed = ' · PDF not filed: ' + up.error;
        }
        // The PO and the tires are only in the PDF: read them now, so the cost reaches the sale without a person
        if (saved && pdf) { const m = await readTdgPdf(env, doc, bytesOf(pdf)); filed += m === 'ok' ? ' · PO and tires read' : ' · PDF ' + m; }
      } catch (e) { filed = ' · PDF not filed: ' + e.message; }
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'tdg', orderNo: doc.so, status: saved ? 'booked' : 'error',
        detail: `${doc.kind === 'credit' ? 'Credit memo' : 'Invoice'} ${doc.number} $${doc.amount.toFixed(2)}${filed}`, payload: doc });
      return;
    }

    // ── Interac e-Transfer notice from BMO? (phase 4a) ──
    if (isEtransferEmail(subject, headerFrom)) {
      const sent = parsedMail.date ? new Date(parsedMail.date) : new Date();
      const body = parsedMail.text || htmlToText(parsedMail.html || '');
      const et = parseEtransferEmail({ subject, text: body, fallbackDate: localDate(sent.toISOString()) });
      if (!et.ok) {
        await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'etransfer', status: 'info', detail: 'e-Transfer notice not booked: ' + et.error });
        return;
      }
      const saved = await saveEtransfer(env, et, /^fwd?:/i.test(subject) ? 'forward' : 'email');
      // Money that just moved: rebuild at the next 15-minute check (not the 4-hourly one), so the sale shows paid,
      // the reader agrees, and the "is this the e-transfer? send the receipt" question reaches the phone app soon.
      if (saved && et.done) await env.DB.prepare("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('sync_again', '1')").run().catch(() => null);
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'etransfer', status: saved ? 'booked' : 'error',
        detail: `${et.direction === 'in' ? 'In' : 'Out'} $${et.amount.toFixed(2)} ${et.direction === 'in' ? 'from' : 'to'} ${et.name}${et.done ? '' : ' (notice only)'}`, payload: et });
      return;
    }

    // ── Website receipt copies ("Receipt — Invoice #5048 — PCT-… · PC Tires"): the payment is read from the website's own database ──
    if (/^(fwd?:\s*)?receipt\b.*invoice\s*#\s*\d+/i.test(subject)) {
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'ignored', status: 'info', detail: 'Website receipt copy: the payment is read from the website' });
      return;
    }

    // ── Order email? ──
    const looksLikeOrder = /new order/i.test(subject) || /PCT-[A-Z0-9]{4,}/.test(subject) || ORDER_SENDERS.test(headerFrom);
    if (!looksLikeOrder) {
      try { await fileReceiptEmail(env, userId, parsedMail, { subject, headerFrom, to, fwdFor }); }
      catch (e) { await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'receipt', status: 'error', detail: 'Receipt not filed: ' + e.message }); }
      return;
    }
    // Customer-facing "Order Confirmed" copies carry no cost data — skip them
    if (/order confirmed/i.test(subject) && !/new order/i.test(subject)) {
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'ignored', status: 'info', detail: 'Customer confirmation copy — the New Order email is the one we book' });
      return;
    }

    const parsed = parseOrderEmail({ html: parsedMail.html || '', text: parsedMail.text || '', subject });
    if (!parsed.ok) {
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'order', status: 'needs_review', detail: 'Could not parse: ' + parsed.error });
      return;
    }
    await saveWebOrder(env, parsed, /^fwd?:/i.test(subject) ? 'forward' : 'email');
    if (!(parsed.charged?.total > 0) || !parsed.customer?.name) {
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'order', orderNo: parsed.orderNo, status: 'needs_review', detail: 'Parsed but incomplete (missing total or customer) — paste it into the app to book manually', payload: parsed.charged });
      return;
    }

    // One booking per order number, even when the same email arrives twice a second apart
    // (both copies would pass bookOrder's sheet check before either is written).
    let claimed = true;
    try {
      const c = await env.DB.prepare('INSERT OR IGNORE INTO order_claims (order_no, user_id) VALUES (?, ?)').bind(parsed.orderNo, userId).run();
      claimed = !c.meta || c.meta.changes !== 0;
    } catch (e) { console.warn('order_claims unavailable', e.message); }
    if (!claimed) {
      await logIntake(env, { userId, to, from: headerFrom, subject, kind: 'order', orderNo: parsed.orderNo, status: 'duplicate', detail: 'Already booked (second copy of the same order email)' });
      return;
    }
    const result = await bookOrder(env, userId, parsed);
    if (!result.ok) await env.DB.prepare('DELETE FROM order_claims WHERE order_no = ?').bind(parsed.orderNo).run().catch(() => {});
    await logIntake(env, {
      userId, to, from: headerFrom, subject, kind: 'order', orderNo: parsed.orderNo,
      status: !result.ok ? 'error' : result.duplicate ? 'duplicate' : 'booked',
      detail: result.ok
        ? (result.duplicate ? `Already in Invoices (row ${result.invoice.sheetRow})` : `Invoices row ${result.invoice.sheetRow} · ${result.ledger.map(l => l.kind).join(', ') || 'no ledger rows'}`)
        : result.error,
      payload: { orderNo: parsed.orderNo, client: parsed.customer.name, total: parsed.charged.total, status: parsed.status, tdg: parsed.tdg.totalCost, stripe: parsed.charged.depositPaid || (parsed.charged.paidInFull ? parsed.charged.total : 0) },
    });
  },

  // GET /health runs the pipeline check on demand (pass/fail only; details
  // stay in D1). Throttled to one live run per 2 minutes; never emails.
  async fetch(request, env) {
    const url = new URL(request.url);
    // Stripe's own receipt for a card payment in the books: /stripe-receipt?line=txn_… → Stripe's receipt page
    if (url.pathname === '/stripe-receipt') {
      const line = url.searchParams.get('line') || '';
      const row = /^txn_[A-Za-z0-9]+$/.test(line) ? await env.DB.prepare('SELECT source_id FROM stripe_lines WHERE id = ?1').bind(line).first() : null;
      if (!row || !/^ch_|^py_/.test(row.source_id || '')) return new Response('Not a card payment in the books', { status: 404 });
      const r = await fetch('https://api.stripe.com/v1/charges/' + row.source_id, { headers: { Authorization: 'Bearer ' + env.STRIPE_READ_KEY } });
      const ch = await r.json().catch(() => ({}));
      if (!r.ok || !ch.receipt_url) return new Response('Stripe has no receipt for this payment', { status: 404 });
      return Response.redirect(ch.receipt_url, 302);
    }
    // Household books sheet (separate from the company sheet); pinged by the household routes after a change
    if (url.pathname === '/household-sync') {
      let r;
      try { const userId = await booksUserId(env); r = userId ? await writeHouseholdSheet(env, userId) : { ok: false, error: 'no books account' }; }
      catch (e) { r = { ok: false, error: e.message }; }
      return new Response(JSON.stringify({ ok: r.ok, error: r.error, skipped: r.skipped, lines: r.lines, picks: r.picks, home: r.home }), { headers: { 'Content-Type': 'application/json' } });
    }
    // Read a few more TDG PDFs for their PO / tires now (counts only)
    if (url.pathname === '/tdg-pdf-fill') {
      try { const uid = await booksUserId(env); return Response.json(uid ? await fillTdgPdfFields(env, uid, 3) : { error: 'no books account' }); }
      catch (e) { return Response.json({ error: String(e && e.message || e).slice(0, 200) }, { status: 500 }); }
    }
    // Paid-but-not-placed order check, on demand (counts only; alerts as the cron would)
    if (url.pathname === '/missed-orders') {
      const r = await findMissedOrders(env);
      if (r.fresh && r.fresh.length) await sendAlert(env, missedOrdersEmail(r.fresh));
      return new Response(JSON.stringify({ ok: r.ok, reason: r.reason, stats: r.stats, checked: r.checked, missed: (r.missed || []).length, alerted: (r.fresh || []).length }), { headers: { 'Content-Type': 'application/json' } });
    }
    // Weekly what's-unfinished report on demand: counts only; add ?send=1 to email it now (once a minute)
    if (url.pathname === '/weekly-report') {
      try {
        const r = await weeklyReport(env);
        let sent = false;
        if (url.searchParams.get('send') === '1') { await sendAlert(env, { ...weeklyEmail(r), replyTo: await replyAddress(env) }); sent = true; }
        return Response.json({ ok: true, sent, counts: r.counts });
      } catch (e) { return Response.json({ ok: false, error: String(e && e.message || e).slice(0, 300) }, { status: 500 }); }
    }
    if (url.pathname === '/stripe-sync') {
      // Counts only, no amounts. Throttled to one run a minute.
      const recent = await env.DB.prepare("SELECT 1 FROM stripe_sync_runs WHERE ran_at >= datetime('now','-1 minutes') LIMIT 1").first().catch(() => null);
      if (recent) {
        // A change was made right after the last rebuild: remember it, the 15-minute check picks it up
        await env.DB.prepare("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('sync_again', '1')").run().catch(() => null);
        return Response.json({ ok: true, skipped: 'ran in the last minute; queued' });
      }
      const also = /^\d{4}-\d{2}-\d{2}$/.test(url.searchParams.get('quarter') || '') ? url.searchParams.get('quarter') : null;
      try { return Response.json(await stripeJob(env, also)); }
      catch (e) { return Response.json({ ok: false, error: String(e && e.message || e).slice(0, 300) }, { status: 500 }); }
    }
    if (url.pathname !== '/health') {
      return new Response('aibookkeeper order intake — email only', { status: 200 });
    }
    const brief = (at, checks) => Response.json({
      ok: checks.every(c => c.ok), at,
      checks: checks.map(c => ({ name: c.name, ok: c.ok })),
    });
    try {
      const last = await env.DB.prepare(
        "SELECT checked_at, detail FROM health_checks WHERE checked_at >= datetime('now','-2 minutes') ORDER BY id DESC LIMIT 1"
      ).first();
      if (last) return brief(last.checked_at + ' UTC (cached)', JSON.parse(last.detail || '[]'));
    } catch (e) { /* fall through to a live run */ }
    const result = await runHealthCheck(env);
    return brief(result.at, result.checks);
  },

  // Twice-daily pipeline check (cron in wrangler.toml). Emails the shop inbox
  // when something is broken, and once more when it recovers.
  async scheduled(event, env, ctx) {
    // Separate cron times keep each run inside the Workers Free limits
    if (event.cron === MISSED_CRON) {
      // A rebuild asked for while another ran (or within the same minute) runs here, at most 15 minutes later
      try {
        const again = await env.DB.prepare("SELECT value FROM app_settings WHERE key = 'sync_again'").first();
        if (again && again.value === '1') { console.log('stripe (queued)', JSON.stringify(await stripeJob(env))); return; }
      } catch (e) { console.error('queued rebuild failed', e.message); }
      try {
        const r = await findMissedOrders(env);
        console.log('missed-orders', JSON.stringify({ ok: r.ok, checked: r.checked, missed: (r.missed || []).length, reason: r.reason }));
        if (r.fresh && r.fresh.length) await sendAlert(env, missedOrdersEmail(r.fresh));
      } catch (e) { console.error('missed-order check failed', e.message); }
      // TDG PDFs filed in Drive and never read for their PO / tires: two per run until none are left
      try { const uid = await booksUserId(env); if (uid) { const f = await fillTdgPdfFields(env, uid, 2); if (f.tried || f.error) console.log('tdg-pdf', JSON.stringify(f)); } }
      catch (e) { console.error('tdg pdf read failed', e.message); }
      return;
    }
    if (event.cron === WEEKLY_CRON || /^0 12 \* \* /.test(event.cron || '')) {
      try { const r = await weeklyReport(env); await sendAlert(env, { ...weeklyEmail(r), replyTo: await replyAddress(env) }); console.log('weekly', JSON.stringify(r.counts)); }
      catch (e) { console.error('weekly report failed', e.message); }
      return;
    }
    if (event.cron === STRIPE_CRON) {
      try { console.log('stripe', JSON.stringify(await stripeJob(env))); }
      catch (e) { console.error('stripe sync failed', e.message); }
      return;
    }
    const result = await runHealthCheck(env);
    console.log('health', JSON.stringify({ ok: result.ok, checks: result.checks.map(c => [c.name, c.ok]) }));
    if (result.shouldEmail) {
      try { await sendAlert(env, healthEmail(result)); }
      catch (e) { console.error('health alert email failed', e.message); }
    }
  },
};

// Pull new Stripe payouts, then rewrite this quarter's Stripe tab (and last
// quarter's for the first two weeks of a new one, so late payouts land).
async function stripeJob(env, alsoDate) {
  // One rebuild at a time: on Dec 16 eight started in the same second (picks + cron), went over Google's
  // writes-per-minute limit and left the Q3 tabs half written for four hours. The claim is atomic in D1;
  // a claim older than 3 minutes is stale (a run that died).
  const now = Date.now();
  try {
    await env.DB.prepare("INSERT OR IGNORE INTO app_settings (key, value) VALUES ('sync_lock', '0')").run();
    const got = await env.DB.prepare("UPDATE app_settings SET value = ?1 WHERE key = 'sync_lock' AND CAST(value AS INTEGER) < ?2").bind(String(now), now - 180000).run();
    if (!got.meta || !got.meta.changes) {
      await env.DB.prepare("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('sync_again', '1')").run().catch(() => null);
      return { ok: true, skipped: 'another rebuild is running; it will run again after' };
    }
  } catch (e) { /* no lock table: run anyway */ }
  try { return await stripeJobLocked(env, alsoDate); }
  finally {
    await env.DB.prepare("UPDATE app_settings SET value = '0' WHERE key = 'sync_lock' AND value = ?1").bind(String(now)).run().catch(() => null);
  }
}

async function stripeJobLocked(env, alsoDate) {
  await env.DB.prepare("DELETE FROM app_settings WHERE key = 'sync_again'").run().catch(() => null);
  const sync = await syncStripe(env);
  const out = { sync };
  if (sync.ok) {
    const userId = await booksUserId(env);
    if (!userId) out.tabs = 'no books account';
    else {
      // This quarter, plus last quarter for two weeks after it ends (late payouts)
      const dates = [undefined, new Date(Date.now() - 14 * 864e5).toISOString().slice(0, 10)];
      if (alsoDate) dates.push(alsoDate);
      out.tabs = await writeBooksTabs(env, userId, dates);
      // E-transfers the books just matched to an order: one email to the books inbox asking "is this the one?"
      // (the yes / no is tapped in the app; nothing goes to a customer from here)
      try {
        const tell = await receiptAsksToTell(env);
        if (tell.length) { await sendAlert(env, receiptAskEmail(tell)); await markReceiptAsksTold(env, tell); out.receiptAsks = tell.length; }
      } catch (e) { console.error('receipt ask email failed', e.message); }
    }
  }
  try { await env.DB.prepare('INSERT INTO stripe_sync_runs (result) VALUES (?)').bind(JSON.stringify(out)).run(); } catch (e) { /* table missing */ }
  return out;
}

// Email through Cloudflare Email Routing: an HTML part that reads well on a phone (tables, bold) and a
// plain-text fallback. The ALERT binding is locked to one verified destination address (wrangler.toml).
const b64Lines = str => { const u = new TextEncoder().encode(str); let bin = ''; for (let i = 0; i < u.length; i += 8192) bin += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(bin).replace(/.{76}/g, '$&\r\n'); };
const headerWord = s => /^[\x20-\x7e]*$/.test(s) ? s : '=?UTF-8?B?' + btoa(String.fromCharCode(...new TextEncoder().encode(s))) + '?=';
async function sendAlert(env, { subject, text, replyTo }) {
  if (!env.ALERT) { console.warn('No ALERT send_email binding; skipping alert'); return; }
  const from = env.ALERT_FROM || 'alerts@aibookkeeper.ca';
  const to = env.ALERT_TO || 'postmacontracting@gmail.com';
  const boundary = 'bk' + crypto.randomUUID().replace(/-/g, '');
  let html = '';
  try { html = emailHtml(text); } catch (e) { html = ''; }
  const head = [
    `From: AI Bookkeeper <${from}>`,
    `To: ${to}`,
    `Subject: ${headerWord(String(subject || '').replace(/[\r\n]+/g, ' ').slice(0, 180))}`,
    ...(replyTo ? [`Reply-To: AI Bookkeeper <${replyTo}>`] : []),
    `Date: ${new Date().toUTCString()}`,
    `Message-ID: <${crypto.randomUUID()}@aibookkeeper.ca>`,
    'MIME-Version: 1.0',
  ];
  const part = (type, body) => [`--${boundary}`, `Content-Type: ${type}; charset=UTF-8`, 'Content-Transfer-Encoding: base64', '', b64Lines(body)];
  const raw = (html
    ? [...head, `Content-Type: multipart/alternative; boundary="${boundary}"`, '', ...part('text/plain', emailPlain(text)), ...part('text/html', html), `--${boundary}--`, '']
    : [...head, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64Lines(text)]).join('\r\n');
  await env.ALERT.send(new EmailMessage(from, to, raw));
}

/** Interac's notices are HTML-only; keep line breaks so "Label:\nvalue" fields survive. */
function htmlToText(html) {
  return String(html)
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>|<\/(p|div|tr|td|h\d|li|table)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&zwnj;|&#8204;|\u200c/g, '').replace(/&amp;/g, '&').replace(/&#39;|&apos;/g, "'").replace(/&quot;/g, '"').replace(/&#36;/g, '$')
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n');
}
