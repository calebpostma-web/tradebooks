// ════════════════════════════════════════════════════════════════════
// POST /api/ask   { question, history?: [{ q, a }] }
// Andrea's questions about the books, answered by Claude from the same job
// records the tabs are built from (functions/_ask.js). It can also PROPOSE line-sorting
// changes (propose_changes tool); they are saved only by POST /api/ask-apply after she confirms.
// The books data goes in a cached system block, so follow-up questions within
// a few minutes cost a fraction of the first one.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../_shared.js';
import { householdContext } from '../_household.js';
import { loadBooksData, buildJobs } from '../_jobs.js';
import { checkPayment, checkNote, PAY_METHODS } from '../_sale_changes.js';
import { localDate } from '../_stripe.js';
import { ASK_GUIDE, booksContext } from '../_ask.js';
import { CATS, checkParts, partsLabel } from '../_bank.js';
import { HH_CATS } from '../_household.js';
import { findInvoice } from '../_invoices.js';
import { draftFromOrder } from '../_invoice_draft.js';
import { nextInvoiceNumber } from '../_invnum.js';
import { loadOwnerInputs, ownerYearStart } from '../_owner.js';
import { tiresByMonth } from '../_tdg.js';

// The one thing the Ask box may do: put up line-sorting changes for the person to confirm.
const TOOLS = [{
  name: 'propose_changes',
  description: 'Put up category changes for statement lines so the person can confirm them. Nothing is saved until they tap Confirm in the app. Use only line ids and category keys that appear in the books data.',
  input_schema: {
    type: 'object',
    properties: {
      summary: { type: 'string', description: 'One short sentence saying what these changes do.' },
      changes: {
        type: 'array', minItems: 1, maxItems: 40,
        items: {
          type: 'object',
          properties: {
            book: { type: 'string', enum: ['business', 'household'] },
            line_id: { type: 'string', description: 'Exact "line id" from STATEMENT LINES (business) or HOUSEHOLD LINES.' },
            category: { type: 'string', description: 'A key from BUSINESS CATEGORY KEYS or HOUSEHOLD CATEGORY KEYS.' },
            hst: { type: 'string', description: 'Business only. "auto" (13/113), "none", or the HST in dollars from a receipt, e.g. "47.32". Leave out for auto.' },
            parts: { type: 'array', description: 'Business purchases only: split ONE line across several categories (e.g. Costco: tire shop supplies + uniforms). Each part = its amount BEFORE HST; parts + hst must equal the line total exactly. category is then the first part. A personal share goes in as andreaLoan (BMO) or shareholder (Amex), with no HST on it.',
              items: { type: 'object', properties: { category: { type: 'string' }, amount: { type: 'number' } }, required: ['category', 'amount'] } },
            name: { type: 'string', description: 'Business only, optional: a clearer name for the line as it shows on the tab.' },
            person: { type: 'string', description: 'Household only, optional: whose tax return (Caleb, Andrea, Joint, or a child).' },
            note: { type: 'string', description: 'Optional short note: what she said it was.' },
          },
          required: ['book', 'line_id', 'category'],
        },
      },
    },
    required: ['changes'],
  },
}, {
  name: 'propose_invoice',
  description: 'Put up a new invoice, extra lines on an existing invoice, or new prices on an existing invoice, for the person to confirm. Nothing is saved until they tap Confirm. For a new invoice leave add_to_invoice out: it gets the next number in the shared series when saved. To change what an existing invoice charges (family at cost, a discount, fewer tires than ordered), give add_to_invoice AND replace_lines: true with the full new list of lines: it keeps its number. Prices are before HST. Work out cost-plus-markup prices yourself and round to cents.',
  input_schema: {
    type: 'object',
    properties: {
      add_to_invoice: { type: 'string', description: 'Existing invoice number to add lines to (or, with replace_lines, to re-price), e.g. "5058". Leave out for a new invoice.' },
      replace_lines: { type: 'boolean', description: 'With add_to_invoice: the lines given REPLACE all of that invoice\'s lines (a price change). Same invoice number, never a new invoice for a correction.' },
      client: { type: 'string', description: 'Who the invoice is to (new invoice only).' },
      email: { type: 'string', description: 'Optional: the email the invoice goes to, only if she gave it or it is on an earlier sale to the same customer.' },
      date: { type: 'string', description: 'Invoice date yyyy-mm-dd. Leave out for today.' },
      company: { type: 'string', enum: ['PC Tires', 'Postma Contracting Inc.'], description: 'Whose invoice: PC Tires for tires, parts and shop work; Postma Contracting Inc. for consulting and contracting.' },
      category: { type: 'string', enum: ['Tire sales', 'Consulting Revenue', 'Contracting Revenue', 'Other Revenue'] },
      hst: { type: 'boolean', description: 'Charge 13% HST. Leave out for yes.' },
      notes: { type: 'string' },
      lines: { type: 'array', minItems: 1, maxItems: 30, items: { type: 'object', properties: {
        desc: { type: 'string' }, qty: { type: 'number' }, rate: { type: 'number', description: 'Price each, before HST.' } }, required: ['desc', 'qty', 'rate'] } },
    },
    required: ['lines'],
  },
}, {
  name: 'propose_sale_updates',
  description: 'Put up payments to record on a sale, and / or notes to keep on a sale, for the person to confirm. Nothing is saved until they tap Confirm. A payment is for money the sales journal does not show on that sale yet (cash, a cheque, an e-transfer, debit, a direct deposit). A note is anything worth remembering about a sale. Never add a payment that is already in the sale\'s payments column.',
  input_schema: {
    type: 'object',
    properties: {
      updates: {
        type: 'array', minItems: 1, maxItems: 20,
        items: {
          type: 'object',
          properties: {
            kind: { type: 'string', enum: ['payment', 'note'] },
            sale: { type: 'string', description: 'The invoice or order number exactly as in the SALES JOURNAL: "#5070", "PCT-ABC123", "#342282 (2026-11-23)".' },
            amount: { type: 'number', description: 'Payment only: dollars paid, HST included.' },
            date: { type: 'string', description: 'Payment only: yyyy-mm-dd the money came. Leave out for today.' },
            method: { type: 'string', enum: PAY_METHODS, description: 'Payment only: how they paid.' },
            note: { type: 'string', description: 'kind note: the note itself, in plain words. kind payment: optional short remark.' },
          },
          required: ['kind', 'sale'],
        },
      },
    },
    required: ['updates'],
  },
}];

const r2 = n => Math.round(n * 100) / 100;
const plus30 = s => { const d = new Date(s + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + 30); return d.toISOString().slice(0, 10); };

/** Turn a propose_invoice call into the full invoice that Confirm will save. Returns { inv } or { error }. */
async function buildInvoiceProposal(env, userId, input, today) {
  const add = (Array.isArray(input.lines) ? input.lines : []).slice(0, 30)
    .map(l => ({ desc: String(l.desc || '').slice(0, 200), qty: r2(+l.qty || 0), rate: r2(+l.rate || 0) })).filter(l => l.desc && l.qty > 0 && l.rate >= 0);
  if (!add.length) return { error: 'I need at least one line with a description, a quantity and a price.' };
  let base = null;
  const n = String(input.add_to_invoice || '').replace(/\D/g, '');
  if (n) {
    for (const key of [n, '#' + n]) {
      const f = await findInvoice(env, userId, { invNum: key });
      if (f.ok && f.invoice && !/^void/i.test(f.invoice.status || '')) {
        const i = f.invoice;
        base = { mode: 'add', invNum: i.invNum, sheetRow: i.sheetRow, client: i.client, email: '', date: i.date, due: i.due, category: i.category, notes: i.notes || '', hst: i.hstFlag !== 'No',
          lines: (i.lines && i.lines.length ? i.lines : [{ desc: i.desc || 'As invoiced', qty: 1, rate: r2(i.sub) }]).map(l => ({ desc: l.desc, qty: +l.qty || 0, rate: +l.rate || 0 })) };
        break;
      }
    }
    if (!base) {
      const d = await draftFromOrder(env, n, '');
      if (!d.ok) return { error: `I can't find invoice #${n}.` };
      const i = d.invoice;
      base = { mode: 'add', invNum: String(i.invNum), sheetRow: null, client: i.client, email: i.email || '', date: i.date, due: i.due, category: i.category, notes: i.notes || '', hst: true, lines: i.lines };
    }
    base.before = r2(base.lines.reduce((s, l) => s + l.qty * l.rate, 0) * (base.hst ? 1.13 : 1));
    if (input.replace_lines === true) { base.mode = 'change'; base.oldLines = base.lines; base.lines = add; }
    else base.lines = base.lines.concat(add);
  } else {
    const client = String(input.client || '').trim().slice(0, 120);
    if (!client) return { error: 'Who is the invoice to?' };
    const date = /^\d{4}-\d{2}-\d{2}$/.test(input.date || '') ? input.date : today;
    const category = input.category || (input.company === 'Postma Contracting Inc.' ? 'Consulting Revenue' : 'Tire sales');
    base = { mode: 'new', invNum: '', preview: await nextInvoiceNumber(env), sheetRow: null, client, email: /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(input.email || '') ? input.email : '',
      date, due: plus30(date), category, notes: String(input.notes || '').slice(0, 500), hst: input.hst !== false, lines: add };
  }
  base.company = input.company || (/consult|contract/i.test(base.category || '') ? 'Postma Contracting Inc.' : 'PC Tires');
  base.added = add;
  base.sub = r2(base.lines.reduce((s, l) => s + l.qty * l.rate, 0));
  base.hstAmt = base.hst ? r2(base.sub * 0.13) : 0;
  base.total = r2(base.sub + base.hstAmt);
  return { inv: base };
}

/** Check each proposed change against the books; returns { ok: [...display rows], bad: [reasons] }. */
async function checkChanges(env, changes) {
  const ok = [], bad = [];
  for (const c of (Array.isArray(changes) ? changes : []).slice(0, 40)) {
    const id = String(c.line_id || '');
    if (c.book === 'household') {
      if (!HH_CATS[c.category]) { bad.push(`${id}: no household category "${c.category}"`); continue; }
      const l = await env.DB.prepare('SELECT id, line_date, description, amount FROM hh_lines WHERE id = ?1').bind(id).first();
      if (!l) { bad.push(`${id}: no such household line`); continue; }
      ok.push({ book: 'household', lineId: l.id, date: l.line_date, desc: String(l.description).slice(0, 60), amount: l.amount, category: c.category, to: HH_CATS[c.category][0],
        person: c.person ? String(c.person).slice(0, 40) : null, note: c.note ? String(c.note).slice(0, 200) : null });
    } else {
      if (Array.isArray(c.parts) && c.parts.length && c.parts[0] && !CATS[c.category]) c.category = c.parts[0].category;
      const cat = CATS[c.category];
      if (!cat || ['hstSales', 'hstPaid'].includes(c.category)) { bad.push(`${id}: no business category "${c.category}"`); continue; }
      const l = await env.DB.prepare('SELECT id, account, line_date, description, amount FROM statement_lines WHERE id = ?1').bind(id).first();
      if (!l) { bad.push(`${id}: no such statement line`); continue; }
      if ((l.account === 'AMEX' ? cat[2] : cat[1]) == null) { bad.push(`${id}: "${cat[0]}" has no column on the ${l.account === 'AMEX' ? 'Amex' : 'Bank'} tab`); continue; }
      let h = c.hst == null || c.hst === '' || c.hst === 'auto' ? 'auto' : c.hst === 'none' ? 'none' : (isFinite(+c.hst) && +c.hst >= 0 && +c.hst <= Math.abs(l.amount) ? String(+c.hst) : 'auto');
      if (Array.isArray(c.parts) && c.parts.length) {
        const pc = checkParts(l, c.parts, h);
        if (!pc.ok) { bad.push(`${id}: ${pc.error}`); continue; }
        ok.push({ book: 'business', lineId: l.id, account: l.account, date: l.line_date, desc: String(l.description).slice(0, 60), amount: l.amount, category: pc.parts[0].category,
          to: 'Split: ' + partsLabel(pc.parts), hst: String(pc.hst), parts: pc.parts, name: c.name ? String(c.name).slice(0, 120) : null, note: c.note ? String(c.note).slice(0, 200) : null });
        continue;
      }
      ok.push({ book: 'business', lineId: l.id, account: l.account, date: l.line_date, desc: String(l.description).slice(0, 60), amount: l.amount, category: c.category, to: cat[0], hst: h,
        name: c.name ? String(c.name).slice(0, 120) : null, note: c.note ? String(c.note).slice(0, 200) : null });
    }
  }
  return { ok, bad };
}

const MODELS = ['claude-opus-5-5', 'claude-sonnet-5-5'];
export const onRequestOptions = () => options();

/** Start of the fiscal year (Apr 1) that was current 120 days ago, so year-end questions still see last year. */
function fromDate(today) {
  const d = new Date(today + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() - 120);
  const y = d.getUTCMonth() >= 3 ? d.getUTCFullYear() : d.getUTCFullYear() - 1;
  return `${y}-04-01`;
}

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  if (!env.ANTHROPIC_API_KEY) return json({ error: 'AI key not set on the server' }, 500);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const question = String(b.question || '').trim().slice(0, 4000);
  if (!question) return json({ error: 'Ask a question' }, 400);
  const r = await runAsk(env, auth.userId, question, b.history);
  return json(r.body, r.status);
}

/** The Ask box itself: used by the app (above) and by replies to the weekly email (api/ask-email.js). Returns { status, body }. */
export async function runAsk(env, userId, question, historyIn) {
  const history = (Array.isArray(historyIn) ? historyIn : []).slice(-8)
    .filter(h => h && h.q && h.a).map(h => [{ role: 'user', content: String(h.q).slice(0, 4000) }, { role: 'assistant', content: String(h.a).slice(0, 8000) }]).flat();
  const today = localDate(new Date().toISOString());
  const from = fromDate(today);
  let ctx, booksData = null;
  try {
    const data = await loadBooksData(env, from, today);
    data.today = today;
    let sheetId = null;
    try { sheetId = (await env.DB.prepare('SELECT sheet_id FROM profiles WHERE user_id = ?').bind(userId).first())?.sheet_id || null; } catch (e) {}
    const where = `WHERE THINGS ARE (give these links when she asks where something is):
- Books Google Sheet: ${sheetId ? 'https://docs.google.com/spreadsheets/d/' + sheetId : '(not connected)'}. One tab per quarter for each of: 🧾 Sales (sales journal), 💳 Stripe, 🛞 TDG, 🔁 E-transfers, 🏦 Bank, 🟦 Amex, 📕 Payables (AP journal + totals by heading), 🧮 HST, 🏠 Home Office; plus 📌 AR & AP and 💬 Questions. Tab names end with the quarter, e.g. "🧾 Sales Q3 Oct to Dec 2026". The tab list is along the bottom of the sheet.
- The app (https://aibookkeeper.ca/app): 💸 Expenses (every purchase for a quarter, month or the fiscal year under the accountant's headings; click a heading for its lines; search by name or amount; receipt on each line; CSV / PDF). When she asks where the expenses are, or to see what was spent on something, send her there, not to the Google Sheet. 📈 Reports (sales log with CSV / PDF, HST report, home office, AR & AP), 🏦 Statements (drop the BMO / Amex PDFs, pick the ❓ lines) 👤 Customers (one card per customer: what they bought, tire sizes, what they owe, when they were last in, installs booked; also a button in the phone app), Receipt Scanner. 💼 Payroll (tabs across its top: Employees; Work Log = hours only; Pay Runs = where every pay is made, by hours or as "Salary (a set amount)", with a Preview of the deductions; Remittance = what is owed to CRA and when; T4s).

- RECEIPTS (the photos and PDFs themselves): they are in the Google Drive of postmacontracting@gmail.com (the account the app signs in with; not her personal Gmail and not Caleb's). My Drive > "AI Bookkeeper Receipts" > a folder per year (2026, 2027). Scanned photos sit right in the year folder with names like "Receipt_1798...jpg" (hard to browse by name); "From email" holds bills and invoices that arrived by email, named date + vendor + amount; "TDG" holds every TDG invoice and credit memo, named by invoice number. To open that folder: https://drive.google.com/drive/search?q=AI%20Bookkeeper%20Receipts (signed in as postmacontracting@). The quickest way to ONE receipt is not Drive: in the app, 🏦 Statements or 💸 Expenses, find the line and tap "Open the receipt". When she asks where the receipts are or how to see one, give both. Receipts she already has as files (PDFs or photos on her computer or a jump drive) do not need scanning one by one: on 🏦 Statements, the box "Receipts you already have as files" takes a whole folder at once, keeps each file in Drive ("AI Bookkeeper Receipts" > year > "From your files") and puts it on its purchase; the ones it cannot place are listed there with "It goes with…". It changes no amounts.
- STATEMENT PDFs (the bank's own statement file, not the lines read from it): a statement PDF dropped on 🏦 Statements from Jan 1 2027 on is also kept in that Drive: "AI Bookkeeper Year-End" > FY folder > "Statements", named like AMEX_2026-12.pdf, and the statements named at the top of the Statements page become links that open it. Statements loaded BEFORE that (March to November 2026, and the Amex statement to Dec 28 unless she drops it in again) were read for their lines only and the PDF was not kept: for those, her own saved PDF is the only copy, and dropping it on Statements again files it without changing anything. A CSV download from the bank is never kept as a file. If she asks to "look at the statements you have saved", say which of these she can open and which she can't; the lines of every statement are always on 🏦 Statements and the 🏦 Bank / 🟦 Amex tabs.${(data.statements || []).filter(x => x.drive_url).length ? ' Statement PDFs on file: ' + (data.statements || []).filter(x => x.drive_url).map(x => `${x.account} to ${x.period_end} ${x.drive_url}`).join('; ') + '.' : ''}
`;
    try { data.owner = await loadOwnerInputs(env, ownerYearStart(today)); } catch (e) { /* extra */ }
    let tires = '';
    try {
      const y = today.slice(0, 4), t = tiresByMonth((await env.DB.prepare('SELECT kind, doc_date, items FROM tdg_docs WHERE doc_date >= ?1').bind(y + '-01-01').all()).results || []);
      tires = `\n\nTIRES BOUGHT FROM TDG IN ${y} (counted from every TDG invoice on file since late February; wheels, nut kits and rings left out): ${t.bought} bought, ${t.returned} returned, ${t.bought - t.returned} net. By month: ${t.months.map(m => `${m[0]} ${m[1]}${m[2] ? ' (-' + m[2] + ' returned)' : ''}`).join(', ')}. This is the best answer to "how many tires have we sold this year": the shop orders per job and keeps little stock, so tires sold is about this number less what is still in the shop and the company's own vehicles. The sales journal's own tires column is too low (sales from before late September and invoices made in the app carry no count), so never add that column up as the total.`;
    } catch (e) { /* extra */ }
    booksData = data;
    ctx = where + booksContext(data, from, today) + tires + (data.websiteOk === false ? '\n\nNOTE: the website invoice database could not be read just now, so walk-in invoices and website-recorded payments are missing.' : '');
  } catch (e) {
    return { status: 500, body: { error: 'Could not load the books: ' + e.message } };
  }

  let hh = '';
  try { hh = await householdContext(env, today); } catch (e) { hh = ''; }

  const system = [
    { type: 'text', text: ASK_GUIDE },
    { type: 'text', text: `Today is ${today}. BOOKS DATA (${from} to ${today}):\n\n${ctx}${hh ? '\n\n' + hh : ''}`, cache_control: { type: 'ephemeral' } },
  ];
  let out = null, model = null, err = null;
  for (const m of MODELS) {
    const r = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-api-key': env.ANTHROPIC_API_KEY, 'anthropic-version': '2023-06-01' },
      body: JSON.stringify({ model: m, max_tokens: 10000, system, tools: TOOLS, messages: [...history, { role: 'user', content: question }] }),
    });
    const d = await r.json().catch(() => ({}));
    if (r.ok) { out = d; model = m; break; }
    err = (d.error && d.error.message) || `AI error ${r.status}`;
    if (r.status !== 404 && r.status !== 400 && r.status !== 529 && r.status < 500) break;
  }
  let answer = out ? (out.content || []).filter(c => c.type === 'text').map(c => c.text).join('\n').trim() : null;
  // A change she asked for: check it, park it, and hand it back for her to confirm
  let proposal = null;
  const call = out ? (out.content || []).find(c => c.type === 'tool_use' && c.name === 'propose_changes') : null;
  if (call) {
    try {
      const { ok, bad } = await checkChanges(env, call.input && call.input.changes);
      if (ok.length) {
        const pid = crypto.randomUUID();
        await env.DB.prepare('INSERT INTO ask_proposals (id, user_id, question, changes) VALUES (?1,?2,?3,?4)').bind(pid, userId, question.slice(0, 1000), JSON.stringify(ok)).run();
        proposal = { id: pid, summary: String((call.input && call.input.summary) || '').slice(0, 300), changes: ok };
      }
      const said = proposal ? (answer ? answer + '\n\n' : '') + `Here's what I'd change (${ok.length} line${ok.length === 1 ? '' : 's'}). Nothing is saved until you tap Confirm.` : (answer || '');
      answer = (said + (bad.length ? `\n\nI couldn't set up ${bad.length} of them: ${bad.join('; ')}.` : '')).trim() || "I couldn't match that to a line in the books. Tell me the date and amount.";
    } catch (e) {
      answer = (answer ? answer + '\n\n' : '') + 'I tried to set up that change but it failed: ' + String(e.message || e).slice(0, 200);
    }
  }
  const icall = out ? (out.content || []).find(c => c.type === 'tool_use' && c.name === 'propose_invoice') : null;
  if (icall && !proposal) {
    try {
      const r = await buildInvoiceProposal(env, userId, icall.input || {}, today);
      if (r.inv) {
        const pid = crypto.randomUUID();
        await env.DB.prepare('INSERT INTO ask_proposals (id, user_id, question, changes) VALUES (?1,?2,?3,?4)').bind(pid, userId, question.slice(0, 1000), JSON.stringify({ type: 'invoice', invoice: r.inv })).run();
        proposal = { id: pid, type: 'invoice', invoice: r.inv };
        answer = ((answer ? answer + '\n\n' : '') + (r.inv.mode === 'change'
          ? `Here's invoice #${String(r.inv.invNum).replace(/^#/, '')} with its new prices: same number, $${r.inv.total.toFixed(2)} instead of $${(r.inv.before || 0).toFixed(2)}. Nothing is saved until you tap Confirm.`
          : r.inv.mode === 'add'
          ? `Here's invoice #${String(r.inv.invNum).replace(/^#/, '')} with the new line${r.inv.added.length === 1 ? '' : 's'}. Nothing is saved until you tap Confirm.`
          : `Here's the invoice. It gets its number${r.inv.preview ? ' (#' + r.inv.preview + ' if nothing else is sold first)' : ''} when you tap Confirm.`)).trim();
      } else answer = ((answer ? answer + '\n\n' : '') + r.error).trim();
    } catch (e) {
      answer = (answer ? answer + '\n\n' : '') + 'I tried to set up that invoice but it failed: ' + String(e.message || e).slice(0, 200);
    }
  }
  // A payment or a note on a sale: checked against the books as they stand, parked, handed back to confirm
  const scall = out ? (out.content || []).find(c => c.type === 'tool_use' && c.name === 'propose_sale_updates') : null;
  if (scall && !proposal) {
    try {
      const { jobs } = buildJobs(booksData);
      const ok = [], bad = [];
      for (const up of (Array.isArray(scall.input && scall.input.updates) ? scall.input.updates : []).slice(0, 20)) {
        const c = up.kind === 'payment' ? checkPayment(jobs, up, today) : checkNote(jobs, up);
        if (c.ok) ok.push(c.ok); else bad.push(c.error);
      }
      if (ok.length) {
        const pid = crypto.randomUUID();
        await env.DB.prepare('INSERT INTO ask_proposals (id, user_id, question, changes) VALUES (?1,?2,?3,?4)').bind(pid, userId, question.slice(0, 1000), JSON.stringify({ type: 'sale', items: ok })).run();
        proposal = { id: pid, type: 'sale', items: ok };
      }
      const said = proposal ? (answer ? answer + '\n\n' : '') + `Here's what I'd save. Nothing is saved until you tap Confirm.` : (answer || '');
      answer = (said + (bad.length ? '\n\n' + bad.join(' ') : '')).trim() || "I couldn't find that sale. Tell me the invoice number or the customer.";
    } catch (e) {
      answer = (answer ? answer + '\n\n' : '') + 'I tried to set that up but it failed: ' + String(e.message || e).slice(0, 200);
    }
  }
  const u = (out && out.usage) || {};
  try {
    await env.DB.prepare(`INSERT INTO ask_log (user_id, question, answer, model, input_tokens, cached_tokens, output_tokens, error) VALUES (?1,?2,?3,?4,?5,?6,?7,?8)`)
      .bind(userId, question, answer, model, (u.input_tokens || 0) + (u.cache_creation_input_tokens || 0), u.cache_read_input_tokens || 0, u.output_tokens || 0, answer ? null : err).run();
  } catch (e) { /* the log is a nice-to-have */ }
  if (!answer) return { status: 502, body: { error: err || 'That one ran out of room before it got to an answer. Ask it again, or ask for a smaller piece of it.' } };
  return { status: 200, body: { answer, proposal, from, to: today } };
}
