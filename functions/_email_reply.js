// Replies to the weekly email (Caleb, Dec 10: "Reply to the email would be amazing").
// Pure helpers for the Worker: is this a reply from one of us, what did they write, and how a proposal reads in plain text.

export const REPLY_SENDERS = /^(postmacontracting|calebpostma|andreamariepostma)@gmail\.com$/i;
export const REPLY_TAG = /\[(?:confirm|ref)\s+([0-9a-f]{8})\]/i;

/** A reply (or a new email) addressed to the books by one of the family, not a forwarded receipt. */
export function isBooksReply(subject, from, hasFiles) {
  if (!REPLY_SENDERS.test(String(from || '').trim())) return false;
  const s = String(subject || '');
  if (/^\s*(fwd?|tr)\s*:/i.test(s)) return false;                 // a forward is a receipt
  if (REPLY_TAG.test(s) || /books this week|ai bookkeeper|^\s*(re:\s*)*(books|ask)\b/i.test(s)) return true;
  return false;
}

/** The words they typed: everything above the quoted original. */
export function replyText(text, html) {
  let t = String(text || '');
  if (t.trim().length < 2 && html) t = String(html).replace(/<blockquote[\s\S]*$/i, '').replace(/<div class="gmail_quote[\s\S]*$/i, '').replace(/<br\s*\/?>|<\/(p|div)>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&quot;/g, '"');
  const lines = t.replace(/\r/g, '').split('\n');
  const out = [];
  for (const l of lines) {
    if (/^\s*>/.test(l)) break;
    if (/^\s*On .{5,200}(wrote|écrit)\s*:\s*$/i.test(l) || /^\s*On .{5,80}$/.test(l) && /wrote:/i.test(lines[lines.indexOf(l) + 1] || '')) break;
    if (/^-{2,}\s*(Original Message|Forwarded message)/i.test(l) || /^\s*From:\s.+@/i.test(l) || /^_{5,}$/.test(l)) break;
    if (/^\s*Sent from my /i.test(l) || /^\s*Get Outlook for /i.test(l)) break;
    out.push(l);
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim().slice(0, 4000);
}

export const isYes = t => /^\s*(yes|y|yep|yeah|ok|okay|confirm|confirmed|do it|go ahead|save( it| them)?|approved?)\b[\s.!]*$/i.test(String(t || '').split('\n')[0] || '');
export const isNo = t => /^\s*(no|n|nope|cancel|don'?t|stop)\b[\s.!]*$/i.test(String(t || '').split('\n')[0] || '');

const money = n => '$' + (Math.round(Math.abs(n) * 100) / 100).toLocaleString('en-CA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/** A parked proposal as markdown for the email (the Worker renders tables). */
export function proposalText(p) {
  if (!p) return '';
  const cell = v => String(v == null ? '' : v).replace(/\|/g, '/').trim();
  const L = [];
  if (p.type === 'invoice' && p.invoice) {
    const v = p.invoice;
    L.push(`**${v.mode === 'add' || v.mode === 'change' ? 'Invoice #' + String(v.invNum).replace(/^#/, '') : 'New invoice'} to ${cell(v.client || '')}** (${cell(v.company || '')})`, '', '| Item | Qty | Each | Amount |', '|---|---:|---:|---:|');
    for (const l of v.lines || []) L.push(`| ${cell(String(l.desc).slice(0, 70))} | ${l.qty} | ${money(l.rate)} | ${money(l.qty * l.rate)} |`);
    L.push('', `Subtotal ${money(v.sub)}${v.hst ? ', HST ' + money(v.hstAmt) : ', no HST'}, **total ${money(v.total)}**${(v.mode === 'add' || v.mode === 'change') && v.before != null ? ' (was ' + money(v.before) + ')' : ''}`);
  } else if (p.type === 'sale') {
    for (const i of p.items || []) L.push(i.kind === 'payment'
      ? `- **Payment on ${cell(i.label)}**: ${money(i.amount)} by ${cell(String(i.method).toLowerCase())} on ${i.date}. Owing goes from ${money(i.owingBefore)} to ${money(i.owingAfter)}.`
      : `- **Note on ${cell(i.label)}**: ${cell(i.note)}`);
  } else {
    L.push('| Date | Account | What | Amount | Becomes |', '|---|---|---|---:|---|');
    for (const c of p.changes || []) L.push(`| ${c.date} | ${c.book === 'household' ? 'Household' : c.account === 'AMEX' ? 'Amex' : 'BMO'} | ${cell(String(c.name || c.desc || '').slice(0, 40))} | ${money(c.amount)} | ${cell(c.to)}${c.hst === 'none' ? ' (no HST)' : c.hst && c.hst !== 'auto' ? ' (HST ' + money(+c.hst) + ')' : ''} |`);
  }
  return L.join('\n');
}
