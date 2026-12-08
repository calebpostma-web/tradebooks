// ════════════════════════════════════════════════════════════════════
// HOME OFFICE — Andrea's "Home Office" sheet: household bills paid from the
// personal chequing account; the company claims the allocation rate (20%).
//   Allocated = rate × (total − HST)   → Due to Shareholder
//   HST share = rate × HST             → input tax credit (needs the invoices)
// ════════════════════════════════════════════════════════════════════

export const HOME_KINDS = ['Enbridge Gas', 'Hydro One', 'Property Tax', 'Entegrus', 'Home insurance', 'Interest on Mortgage', 'Car insurance', 'Internet', 'Other'];
const r2 = n => Math.round(n * 100) / 100;

export function homeSummary(bills, rate, from, to) {
  const rows = bills.filter(b => b.bill_date >= from && b.bill_date <= to).sort((a, b) => a.kind.localeCompare(b.kind) || a.bill_date.localeCompare(b.bill_date))
    .map(b => ({ ...b, net: r2(b.total - (b.hst || 0)), allocated: r2((b.total - (b.hst || 0)) * rate), hstShare: r2((b.hst || 0) * rate) }));
  const sum = f => r2(rows.reduce((t, r) => t + r[f], 0));
  const byKind = HOME_KINDS.map(k => ({ kind: k, total: r2(rows.filter(r => r.kind === k).reduce((t, r) => t + r.total, 0)) })).filter(k => k.total);
  return { rate, rows, total: sum('total'), hst: sum('hst'), net: sum('net'), allocated: sum('allocated'), hstShare: sum('hstShare'), byKind };
}

/** Sheet values in her layout: Date | Total | HST | Net | | Allocated | HST share | receipt | one column per bill. */
export function homeTabValues(q, s, syncedAt) {
  const kinds = HOME_KINDS;
  const v = [];
  v.push(['Home office expenses', q.label, '', '', '', 'Paid out of personal cheq account']);
  v.push(['Allocation rate', s.rate, '', '', '', `Entered in the app (Reports → Home office). Updated ${syncedAt}. (Need invoices to confirm HST)`]);
  v.push(['Date', 'Total Amount', 'Total HST', 'Net amount', '', `Allocated amount (${Math.round(s.rate * 100)}% of net)`, `HST (${Math.round(s.rate * 100)}% of HST)`, 'receipt', ...kinds]);
  for (const r of s.rows) {
    const row = [r.bill_date, r.total, r.hst || '', r.net, '', r.allocated, r.hstShare, r.note || ''];
    for (const k of kinds) row.push(r.kind === k ? r.total : '');
    v.push(row);
  }
  v.push([]);
  v.push(['Total', s.total, s.hst, s.net, '', s.allocated, s.hstShare, '', ...kinds.map(k => { const x = s.byKind.find(b => b.kind === k); return x ? x.total : ''; })]);
  v.push([]);
  v.push(['', '', '', '', '', 'Due to Shareholder', 'Income tax Recoverable']);
  v.push(['', '', '', '', '', s.allocated, s.hstShare]);
  return v;
}

export const HOME_TAB_OPTS = { cols: 8 + HOME_KINDS.length, money: [[1, 7], [8, 8 + HOME_KINDS.length]], widths: [[5, 170], [6, 150], [7, 160]] };
