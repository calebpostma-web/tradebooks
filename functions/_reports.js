// ════════════════════════════════════════════════════════════════════
// SALES REPORTS + SALES LOG
//
// Built on the job records from _jobs.js (one record per sale: website
// order, website walk-in invoice, or a Stripe charge with no sale behind it),
// plus customer e-transfers (_etransfer.js). Money in the job records is in
// cents; everything returned here is in dollars.
//
// Job type:
//   Tire sale      website order (tires, usually with install)
//   Tire swap / Flat repair / Balance & rotation / Install / TPMS / Other service
//                  website walk-in invoice, from its description (walk-ins are
//                  on the website from Nov 10, 2026)
//   Unsorted       money with no sale record: card charges before Nov 10,
//                  pay links, and anything the website didn't number
// ════════════════════════════════════════════════════════════════════

import { jobKeyOf } from './_jobs.js';

const d = n => Math.round(Number(n || 0)) / 100;
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

export function jobType(j) {
  if (j.test) return 'Test charge';
  if (j.moved) return 'Moved to another order';
  if (j.voided) return 'Void invoice';
  if (j.cancelled) return 'Cancelled order (fee kept)';
  const desc = String((j.invoice && j.invoice.description) || j.label || '').toLowerCase();
  const kind = j.invoice && j.invoice.kind;
  if (kind === 'consulting') return 'Consulting';
  if (j.order || kind === 'order') return 'Tire sale';
  if (kind === 'walkin' || desc) {
    if (/purchase|new tires?|tires? sale|tires and i/.test(desc)) return 'Tire sale';
    if (/swap|change ?over|seasonal/.test(desc)) return 'Tire swap';
    if (/flat|repair|patch|plug|puncture/.test(desc)) return 'Flat repair';
    if (/balanc|rotat/.test(desc)) return 'Balance & rotation';
    if (/tpms|sensor/.test(desc)) return 'TPMS';
    if (/install|mount|tires? and i/.test(desc)) return 'Install';
    if (kind === 'walkin') return 'Other service';
  }
  if (kind === 'books') return 'Other invoice';      // made in the app's Invoice Wizard
  if ((j.tdgDocs || []).some(d => d.kind === 'invoice' && /\d{2,3}\/\d{2}Z?R\d{2}|\dx[\d.]+R\d{2}|ST\d{3}/i.test(d.items || ''))) return 'Tire sale';   // TDG tires tied to it by hand
  return 'Unsorted';
}

export function weekdayOf(ymd) {
  if (!ymd) return '';
  const [y, m, dd] = ymd.split('-').map(Number);
  return WEEKDAYS[new Date(Date.UTC(y, m - 1, dd)).getUTCDay()];
}

/** One sales-log row per sale in [from, to] (by sale date). */
export function salesLog(jobs, from, to) {
  return jobs
    .filter(j => !j.test && j.date && j.date >= from && j.date <= to && (j.total || j.paid || j.moved || j.cancelled || j.invoiceNo))
    .sort((a, b) => a.date.localeCompare(b.date) || String(a.invoiceNo || a.pct).localeCompare(String(b.invoiceNo || b.pct)))
    .map(j => {
      const lastPaid = j.payments.filter(p => p.amount > 0).map(p => p.date).sort().slice(-1)[0] || '';
      return {
        date: j.date,
        weekday: weekdayOf(j.date),
        invoice: j.invoiceNo ? '#' + j.invoiceNo : '',
        order: j.pct || '',
        customer: j.stripeOnly ? '' : (j.name || ''),   // card-reader walk-ins have a job label, not a name
        type: jobType(j),
        description: String((j.order && j.order.items) || (j.invoice && j.invoice.description) || j.label || (j.tdgDocs || []).filter(x => x.kind === 'invoice' && x.items).map(x => x.items).join('; ') || '').slice(0, 120),
        tires: j.order ? (j.order.tires || 0) : 0,
        tdgInvoices: j.tdgInvoiceNos || '',
        tdgSo: j.tdgSo || '',
        deposit: d(j.deposit || 0),
        // Each payment on its own: date, how, amount (refunds negative)
        payments: (j.payments || []).filter(p => p.amount).sort((a, b) => String(a.date).localeCompare(String(b.date)))
          .map(p => ({ date: p.date || '', method: p.method || (p.source === 'etransfer' ? 'E-transfer' : 'Stripe'), amount: d(p.amount),
            ...(p.source === 'manual' && p.mid ? { mid: p.mid } : {}) })),   // mid: typed in the app, can be fixed there
        subtotal: d(j.subtotal),
        hst: d(j.hst),
        total: d(j.total),
        hstBasis: j.taxBasis,                       // 'sale' = from the invoice / order; 'assumed' = 13/113 of what was paid
        paid: d(j.paid),
        balance: d(Math.max(0, j.balance)),
        methods: j.methods || '',
        paidDate: j.balance <= 0 ? lastPaid : '',
        tdgCost: j.tdgTotal != null ? d(j.tdgTotal - (j.tdgHst || 0)) : 0,   // tires, before HST
        stripeFee: d(j.stripeFee),
        profit: d(j.profit),
        status: j.status || '',
        // "Change the price…" in the sales list (Andrea, Jan 1: "How do we modify this to say he paid $175 cash?").
        // Not for a sale that was moved, cancelled or voided, and not for an invoice made in the app (that one is edited in the Invoice Wizard).
        canPrice: !!(jobKeyOf(j) && j.total > 0 && !j.moved && !j.cancelled && !j.voided && !(j.invoice && (j.invoice.kind === 'books' || j.invoice.kind === 'consulting'))),
        orderTotal: j.adjust && j.adjust.action === 'price' && j.orderTotal != null && j.orderTotal !== j.total ? d(j.orderTotal) : 0,
        // What a person wrote on this sale, and what was changed at the counter (the website's own note)
        key: jobKeyOf(j),
        notes: (j.userNotes || []).map(n => ({ id: n.id, date: n.date, note: n.note, by: n.author || '' })),
        info: j.invoice && /Changed at the counter/.test(j.invoice.note || '') ? String(j.invoice.note).split(' | ').filter(x => /Changed at the counter/.test(x)).join(' | ') : '',
      };
    });
}

/** Totals grouped by a key function: jobs, revenue (before HST), HST, profit, average ticket. */
export function groupRows(rows, keyFn, order) {
  const m = new Map();
  for (const r of rows) {
    const k = keyFn(r);
    if (!m.has(k)) m.set(k, { key: k, jobs: 0, revenue: 0, hst: 0, total: 0, profit: 0, owing: 0 });
    const g = m.get(k);
    g.jobs++; g.revenue += r.subtotal; g.hst += r.hst; g.total += r.total; g.profit += r.profit; g.owing += r.balance;
  }
  const out = [...m.values()].map(g => ({
    ...g,
    revenue: Math.round(g.revenue * 100) / 100, hst: Math.round(g.hst * 100) / 100, total: Math.round(g.total * 100) / 100,
    profit: Math.round(g.profit * 100) / 100, owing: Math.round(g.owing * 100) / 100,
    avg: g.jobs ? Math.round(g.revenue / g.jobs * 100) / 100 : 0,
    margin: g.revenue ? Math.round(g.profit / g.revenue * 1000) / 10 : 0,
  }));
  if (order) out.sort((a, b) => order.indexOf(a.key) - order.indexOf(b.key));
  else out.sort((a, b) => b.revenue - a.revenue);
  return out;
}

export const WEEKDAY_ORDER = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
