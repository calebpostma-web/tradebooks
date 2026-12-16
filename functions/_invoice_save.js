// Saving an invoice (new or changed) to the 🧾 Invoices tab, with its number from the shared series
// (functions/_invnum.js). Used by POST /api/invoice/create (the Invoice Wizard) and by the Ask box
// (POST /api/ask-apply) so both do exactly the same thing.
import { findInvoice, writeInvoiceRow, appendInvoiceRow, deriveStatus } from './_invoices.js';
import { round2 } from './_payroll_sheet.js';
import { websiteInvoice, websiteNumbersForOrders, issueBooksInvoice, updateBooksInvoice, isBooksRef, booksKind } from './_invnum.js';

const PCT = /^PCT-[A-Z0-9]{4,}$/i;

// A website order is also in the Invoices tab under its PCT number (written when the order email came in).
// Once the same sale is saved as invoice #NNNN, that order row is marked Void so the sale is listed once.
// Its payments move to the invoice. Returns the payments carried over.
async function supersedeOrderRow(env, userId, orderNo, newNum, keepRow) {
  if (!PCT.test(String(orderNo || ''))) return [];
  const f = await findInvoice(env, userId, { invNum: orderNo });
  const old = f.ok ? f.invoice : null;
  if (!old || old.sheetRow === keepRow || /^void/i.test(old.status || '')) return [];
  const carried = (old.payments || []).slice();
  await writeInvoiceRow(env, userId, old.sheetRow, { ...old, sub: 0, hst: 0, total: 0, balanceDue: 0, depositAmount: 0, payments: [], status: 'Void', datePaid: '',
    notes: `Now invoice #${newNum}. ` + (old.notes || '') });
  return carried;
}

/** inv = the wizard's invoice payload. Returns { ok, created|updated, invNum, sheetRow, status, balanceDue, paid, websiteSale } or { ok:false, error, http? }. */
export async function saveInvoice(env, userId, inv) {
  inv = inv || {};
  let invNum = String(inv.invNum || '').trim();
  if (!invNum && !env.WEBSITE_DB) return { ok: false, error: 'Invoice number is required', http: 400 };
  const askedNum = invNum;

  const category = inv.category || 'Consulting Revenue';
  const sub = round2(parseFloat(inv.sub) || 0);
  const hstAmt = round2(parseFloat(inv.hstAmt) || 0);
  const total = round2(parseFloat(inv.total) || (sub + hstAmt));
  const lines = Array.isArray(inv.lines) ? inv.lines.filter(l => l && (l.desc || l.qty || l.rate)) : null;

  // Legacy deposit fields from the wizard's "deposit required" toggle.
  // Amount = what's required up front (gross). Date = received date, or ''.
  const depositRequired = round2(parseFloat(inv.depositAmount) || 0);
  const depositDate = String(inv.depositDate || '').trim();

  // The shared number series: what the website's invoice table says about this number
  let site = invNum ? await websiteInvoice(env, invNum) : null;
  const booksFields = { kind: booksKind(category), date: inv.dateVal, customer: inv.client, email: inv.email, description: inv.desc,
    preTax: sub, tax: hstAmt, total, note: inv.company || '' };

  // ── UPDATE path ──────────────────────────────────────────────────
  if (inv.sheetRow) {
    const found = await findInvoice(env, userId, { sheetRow: inv.sheetRow });
    if (!found.ok) return { ok: false, error: found.error };
    const existing = found.invoice;
    if (!existing) return { ok: false, error: `No invoice at row ${inv.sheetRow}`, http: 404 };
    // A saved invoice never changes its number
    if (existing.invNum && String(existing.invNum).replace(/^#/, '') !== invNum.replace(/^#/, '')) { invNum = String(existing.invNum); site = await websiteInvoice(env, invNum); }
    // A website order's row (written under its PCT number when the order email came) takes the order's own
    // invoice number from the website (#5061) when it is saved: one sale, one number, in the journal and here.
    if (PCT.test(invNum)) {
      const seq = (await websiteNumbersForOrders(env, [invNum]))[invNum.toUpperCase()];
      if (seq) { invNum = String(seq); site = await websiteInvoice(env, invNum); }
    }

    // Payments already recorded stay as they are. If the legacy deposit date
    // is being set for the first time and there's no payment yet, treat it as
    // a pending e-transfer deposit so status/balance line up with the old flow.
    let payments = existing.payments.slice();
    if (site && isBooksRef(site.ref)) await updateBooksInvoice(env, site.seq, booksFields);
    else if (site && site.order_number) { const carried = await supersedeOrderRow(env, userId, site.order_number, invNum, existing.sheetRow); if (!payments.length) payments = carried; }
    if (depositRequired > 0 && depositDate && payments.length === 0 && !existing.depositDate) {
      payments.push({ date: depositDate, method: 'e-transfer', amount: Math.min(depositRequired, total), kind: 'deposit', pending: true, recordedAt: new Date().toISOString() });
    }
    const { status, balanceDue, paid } = deriveStatus({ total, payments, depositRequired, current: existing.status });

    const updated = {
      ...existing,
      invNum, date: inv.dateVal || existing.date, client: inv.client || existing.client,
      desc: inv.desc || existing.desc, sub, hst: hstAmt, total,
      hstFlag: inv.hst || existing.hstFlag || 'Yes',
      due: inv.dueVal || existing.due,
      notes: inv.notes != null ? String(inv.notes) : existing.notes,
      category,
      depositAmount: depositRequired || existing.depositAmount || 0,
      depositDate: existing.depositDate || depositDate || '',
      payments, balanceDue, status,
      datePaid: status === 'Paid' ? (existing.datePaid || payments[payments.length - 1]?.date || '') : '',
      lines: lines || existing.lines,
    };
    const w = await writeInvoiceRow(env, userId, existing.sheetRow, updated);
    if (!w.ok) return { ok: false, error: 'Invoice update failed: ' + w.error };
    return { ok: true, updated: true, websiteSale: !!(site && !isBooksRef(site.ref)), invNum, sheetRow: existing.sheetRow, status, balanceDue, paid, truncated: !!w.truncated };
  }

  // ── CREATE path ──────────────────────────────────────────────────
  // A new invoice takes the next number in the shared series when it is saved. The number on the
  // form was only a preview. A website sale being edited (its number exists there) keeps its number.
  let payments = [];
  if (site && isBooksRef(site.ref)) {
    await updateBooksInvoice(env, site.seq, booksFields);
  } else if (site) {
    if (site.order_number) payments = await supersedeOrderRow(env, userId, site.order_number, invNum, null);
  } else if (env.WEBSITE_DB) {
    const issued = await issueBooksInvoice(env, booksFields);
    if (!issued) return { ok: false, error: 'Could not get the next invoice number. Nothing was saved: try again.' };
    invNum = issued;
  }
  if (depositRequired > 0 && depositDate) {
    payments.push({ date: depositDate, method: 'e-transfer', amount: Math.min(depositRequired, total), kind: 'deposit', pending: true, recordedAt: new Date().toISOString() });
  }
  // An invoice made for money that has already come in ("make the invoice" on the no-invoice list)
  if (inv.paidBy && +inv.paidBy.amount > 0) {
    payments.push({ date: inv.paidBy.date || inv.dateVal || '', method: inv.paidBy.method || 'e-transfer', amount: Math.min(round2(+inv.paidBy.amount), total), kind: 'payment', recordedAt: new Date().toISOString() });
  }
  const { status, balanceDue, paid } = deriveStatus({ total, payments, depositRequired });

  const row = {
    invNum, date: inv.dateVal || '', client: inv.client || '', desc: inv.desc || '',
    sub, hst: hstAmt, total, hstFlag: inv.hst || 'Yes', due: inv.dueVal || '',
    status, datePaid: status === 'Paid' && inv.paidBy ? (inv.paidBy.date || '') : '', notes: inv.notes ? String(inv.notes) : '', category,
    depositAmount: depositRequired, depositDate, balanceDue, lines, payments,
  };
  const a = await appendInvoiceRow(env, userId, row);
  if (!a.ok) return { ok: false, error: 'Invoice write failed: ' + a.error };

  return { ok: true, created: true, websiteSale: !!(site && !isBooksRef(site.ref)), invNum, numberChanged: invNum !== askedNum, sheetRow: a.sheetRow, status, balanceDue, paid, truncated: !!a.truncated };
}
