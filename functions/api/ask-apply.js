// POST /api/ask-apply  { proposalId, cancel?: true }
// Saves the line-sorting changes the Ask box put up, after the signed-in person taps Confirm.
// Only proposals made for this user in the last 24 hours, and only once.
import { authenticateRequest, json, options } from '../_shared.js';
import { CATS } from '../_bank.js';
import { HH_CATS } from '../_household.js';
import { rebuildTabs } from '../_statements.js';
import { refreshHousehold } from '../_household_sheet.js';
import { saveInvoice } from '../_invoice_save.js';
import { loadBuilt, checkPayment, paymentStmt, noteStmt } from '../_sale_changes.js';
import { mirrorPayments } from '../_site_sync.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env, waitUntil }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ error: 'Sign in required' }, 401);
  let b;
  try { b = await request.json(); } catch { return json({ error: 'Invalid JSON' }, 400); }
  const r = await applyProposal(env, auth.userId, b.proposalId, !!b.cancel, waitUntil);
  return json(r.body, r.status);
}

/** Save (or cancel) one parked proposal. Used by the app and by a YES reply to the weekly email. Returns { status, body }. */
export async function applyProposal(env, userId, proposalId, cancel, waitUntil) {
  const p = await env.DB.prepare("SELECT * FROM ask_proposals WHERE id = ?1 AND user_id = ?2 AND created_at >= datetime('now','-1 day')").bind(String(proposalId || ''), userId).first();
  if (!p) return { status: 404, body: { error: 'That change has expired. Ask again.' } };
  if (p.applied_at) return { status: 200, body: { ok: true, already: true } };
  if (p.cancelled_at) return { status: 409, body: { error: 'That change was cancelled. Ask again.' } };
  if (cancel) {
    await env.DB.prepare("UPDATE ask_proposals SET cancelled_at = datetime('now') WHERE id = ?1").bind(p.id).run();
    return { status: 200, body: { ok: true, cancelled: true } };
  }
  let changes;
  try { changes = JSON.parse(p.changes); } catch { return { status: 500, body: { error: 'Could not read that change' } }; }
  // An invoice (new, or lines added to one): saved exactly as the Invoice Wizard saves it
  if (changes && changes.type === 'invoice') {
    const v = changes.invoice || {};
    const lines = (v.lines || []).map(l => ({ desc: l.desc, qty: +l.qty || 0, rate: +l.rate || 0, amt: Math.round((+l.qty || 0) * (+l.rate || 0) * 100) / 100 }));
    const claim = await env.DB.prepare("UPDATE ask_proposals SET applied_at = datetime('now') WHERE id = ?1 AND applied_at IS NULL").bind(p.id).run();
    if (!claim.meta || !claim.meta.changes) return { status: 200, body: { ok: true, already: true } };
    const r = await saveInvoice(env, userId, { company: v.company, invNum: String(v.invNum || '').replace(/^#/, ''), dateVal: v.date, dueVal: v.due, client: v.client, email: v.email,
      desc: lines.map(l => l.desc).filter(Boolean).join('; ').slice(0, 480) || 'Services', sub: v.sub, hstAmt: v.hstAmt, total: v.total, hst: v.hst ? 'Yes' : 'No',
      category: v.category, notes: v.notes || '', sheetRow: v.sheetRow || null, lines });
    if (!r.ok) {
      await env.DB.prepare('UPDATE ask_proposals SET applied_at = NULL WHERE id = ?1').bind(p.id).run();
      return { status: 500, body: { error: r.error || 'Could not save the invoice' } };
    }
    if (r.websiteSale) {
      await env.DB.prepare(`INSERT INTO job_adjustments (job_key, action, kept, note) VALUES (?1,'price',?2,'Invoice changed from the Ask box')
        ON CONFLICT(job_key) DO UPDATE SET action = 'price', kept = excluded.kept, note = excluded.note, created_at = datetime('now')`).bind('#' + r.invNum, v.total).run();
    }
    const ping = fetch('https://aibookkeeper-order-intake.postmacontracting-20c.workers.dev/stripe-sync').catch(() => null);
    if (waitUntil) waitUntil(ping);
    return { status: 200, body: { ok: true, invoice: { invNum: r.invNum, total: v.total, company: v.company } } };
  }
  // Payments and notes on a sale: checked once more against the books as they are now, then saved together
  if (changes && changes.type === 'sale') {
    const items = Array.isArray(changes.items) ? changes.items : [];
    if (!items.length) return { status: 400, body: { error: 'Nothing to save' } };
    const claim = await env.DB.prepare("UPDATE ask_proposals SET applied_at = datetime('now') WHERE id = ?1 AND applied_at IS NULL").bind(p.id).run();
    if (!claim.meta || !claim.meta.changes) return { status: 200, body: { ok: true, already: true } };
    const undo = () => env.DB.prepare('UPDATE ask_proposals SET applied_at = NULL WHERE id = ?1').bind(p.id).run();
    try {
      const pays = items.filter(i => i.kind === 'payment');
      if (pays.length) {
        const { built, today } = await loadBuilt(env);
        for (const i of pays) {
          const c = checkPayment(built.jobs, { sale: i.key, amount: i.amount, date: i.date, method: i.method }, today);
          if (c.error) { await undo(); return { status: 409, body: { error: c.error } }; }
        }
      }
      await env.DB.batch(items.map(i => i.kind === 'payment' ? paymentStmt(env, i, 'Ask box') : noteStmt(env, i, 'Ask box')));
      if (items.some(i => i.kind === 'payment')) { const m = mirrorPayments(env).catch(() => null); if (waitUntil) waitUntil(m); else await m; }
    } catch (e) { await undo(); return { status: 500, body: { error: 'Could not save: ' + String(e.message || e).slice(0, 200) } }; }
    rebuildTabs({ waitUntil });
    return { status: 200, body: { ok: true, sale: true, payments: items.filter(i => i.kind === 'payment').length, notes: items.filter(i => i.kind === 'note').length } };
  }
  const ops = [];
  let biz = 0, hh = 0;
  for (const c of changes) {
    const note = ('Ask box' + (c.note ? ': ' + c.note : '')).slice(0, 300);
    if (c.book === 'household' && HH_CATS[c.category]) {
      ops.push(env.DB.prepare(`INSERT INTO hh_choices (line_id, category, person, note) VALUES (?1,?2,?3,?4)
        ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, person = COALESCE(excluded.person, hh_choices.person), note = excluded.note, chosen_at = datetime('now')`)
        .bind(c.lineId, c.category, c.person || null, note));
      hh++;
    } else if (c.book === 'business' && CATS[c.category]) {
      ops.push(env.DB.prepare(`INSERT INTO line_choices (line_id, category, hst_mode, name, note, parts) VALUES (?1,?2,?3,?4,?5,?6)
        ON CONFLICT(line_id) DO UPDATE SET category = excluded.category, hst_mode = excluded.hst_mode, name = COALESCE(excluded.name, line_choices.name), note = excluded.note, parts = excluded.parts, chosen_at = datetime('now')`)
        .bind(c.lineId, c.category, c.hst || 'auto', c.name || null, note, Array.isArray(c.parts) && c.parts.length > 1 ? JSON.stringify(c.parts) : null));
      biz++;
    }
  }
  if (!ops.length) return { status: 400, body: { error: 'Nothing to change' } };
  ops.push(env.DB.prepare("UPDATE ask_proposals SET applied_at = datetime('now') WHERE id = ?1").bind(p.id));
  await env.DB.batch(ops);
  if (biz) {
    // Rebuild the quarter(s) these lines sit in, plus the current one
    const dates = [...new Set(changes.filter(c => c.book === 'business').map(c => String(c.date).slice(0, 7) + '-15'))].slice(0, 3);
    rebuildTabs({ waitUntil }, dates[0]);
  }
  if (hh) refreshHousehold(env, { waitUntil });
  return { status: 200, body: { ok: true, business: biz, household: hh } };
}
