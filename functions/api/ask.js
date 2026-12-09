// ════════════════════════════════════════════════════════════════════
// POST /api/ask   { question, history?: [{ q, a }] }
// Andrea's questions about the books, answered by Claude from the same job
// records the tabs are built from (functions/_ask.js). Read-only.
// The books data goes in a cached system block, so follow-up questions within
// a few minutes cost a fraction of the first one.
// ════════════════════════════════════════════════════════════════════
import { authenticateRequest, json, options } from '../_shared.js';
import { householdContext } from '../_household.js';
import { loadBooksData } from '../_jobs.js';
import { localDate } from '../_stripe.js';
import { ASK_GUIDE, booksContext } from '../_ask.js';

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
  const history = (Array.isArray(b.history) ? b.history : []).slice(-8)
    .filter(h => h && h.q && h.a).map(h => [{ role: 'user', content: String(h.q).slice(0, 4000) }, { role: 'assistant', content: String(h.a).slice(0, 8000) }]).flat();

  const today = localDate(new Date().toISOString());
  const from = fromDate(today);
  let ctx;
  try {
    const data = await loadBooksData(env, from, today);
    data.today = today;
    let sheetId = null;
    try { sheetId = (await env.DB.prepare('SELECT sheet_id FROM profiles WHERE user_id = ?').bind(auth.userId).first())?.sheet_id || null; } catch (e) {}
    const where = `WHERE THINGS ARE (give these links when she asks where something is):
- Books Google Sheet: ${sheetId ? 'https://docs.google.com/spreadsheets/d/' + sheetId : '(not connected)'}. One tab per quarter for each of: 🧾 Sales (sales journal), 💳 Stripe, 🛞 TDG, 🔁 E-transfers, 🏦 Bank, 🟦 Amex, 📕 Payables (AP journal + totals by heading), 🧮 HST, 🏠 Home Office; plus 📌 AR & AP and 💬 Questions. Tab names end with the quarter, e.g. "🧾 Sales Q3 Oct to Dec 2026". The tab list is along the bottom of the sheet.
- The app (https://aibookkeeper.ca/app): 📈 Reports (sales log with CSV / PDF, HST report, home office, AR & AP), 🏦 Statements (drop the BMO / Amex PDFs, pick the ❓ lines), Receipt Scanner.

`;
    ctx = where + booksContext(data, from, today) + (data.websiteOk === false ? '\n\nNOTE: the website invoice database could not be read just now, so walk-in invoices and website-recorded payments are missing.' : '');
  } catch (e) {
    return json({ error: 'Could not load the books: ' + e.message }, 500);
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
      body: JSON.stringify({ model: m, max_tokens: 2000, system, messages: [...history, { role: 'user', content: question }] }),
    });
    const d = await r.json().catch(() => ({}));
    if (r.ok) { out = d; model = m; break; }
    err = (d.error && d.error.message) || `AI error ${r.status}`;
    if (r.status !== 404 && r.status !== 400 && r.status !== 529 && r.status < 500) break;
  }
  const answer = out ? (out.content || []).filter(c => c.type === 'text').map(c => c.text).join('\n').trim() : null;
  const u = (out && out.usage) || {};
  try {
    await env.DB.prepare(`INSERT INTO ask_log (user_id, question, answer, model, input_tokens, cached_tokens, output_tokens, error) VALUES (?1,?2,?3,?4,?5,?6,?7,?8)`)
      .bind(auth.userId, question, answer, model, (u.input_tokens || 0) + (u.cache_creation_input_tokens || 0), u.cache_read_input_tokens || 0, u.output_tokens || 0, answer ? null : err).run();
  } catch (e) { /* the log is a nice-to-have */ }
  if (!answer) return json({ error: err || 'No answer' }, 502);
  return json({ answer, from, to: today });
}
