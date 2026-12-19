// ════════════════════════════════════════════════════════════════════
// CUSTOMER FILE (Dec 18 2026)
//
// One card per customer, built from the sale records (a view, never
// stored, like the sales journal): what they bought, the tire sizes,
// what they still owe, when they were last in, and any install booked.
// Nothing here sends anything to a customer.
//
// Two sales belong to the same customer when they share an email, a
// phone number, or the same name. An email or phone used under three or
// more different names is the shop's own (phone orders typed in by
// Caleb), so it never joins people together.
// ════════════════════════════════════════════════════════════════════

import { jobKeyOf } from './_jobs.js';
import { jobType } from './_reports.js';

const d = c => Math.round(c) / 100;
const normName = s => String(s || '').toLowerCase().normalize('NFKD').replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
// plain addresses only: what a customer typed ends up in a link on the page
const normEmail = s => { const m = String(s || '').toLowerCase().trim().match(/^[a-z0-9._%+'-]+@[a-z0-9.-]+\.[a-z]{2,}$/); return m ? m[0] : ''; };
const normPhone = s => { const x = String(s || '').replace(/\D+/g, '').replace(/^1(?=\d{10}$)/, ''); return x.length === 10 ? x : ''; };
const showPhone = p => `${p.slice(0, 3)}-${p.slice(3, 6)}-${p.slice(6)}`;
const SHOP = /@(pctires\.ca|aibookkeeper\.ca)$|^(postmacontracting|calebpostma|andreamariepostma)@gmail\.com$/;

/** Tire sizes in a line of text: P255/70R16, LT245/75R16, 285/70R18, 35X12.50R20. */
export function tireSizes(text) {
  const out = new Set();
  for (const m of String(text || '').toUpperCase().matchAll(/\b(?:(P|LT)\s?)?(\d{3})\s?\/\s?(\d{2})\s?Z?R\s?(\d{2}(?:\.5)?)\b/g)) out.add(`${m[1] || ''}${m[2]}/${m[3]}R${m[4]}`);
  for (const m of String(text || '').toUpperCase().matchAll(/\b(\d{2})\s?X\s?(\d{1,2}\.\d{1,2})\s?R\s?(\d{2})\b/g)) out.add(`${m[1]}X${m[2]}R${m[3]}`);
  return [...out];
}

/** "December 22, 2026 at 10:00 AM — 4-Tire Mount & Balance" → { date: '2026-12-22', time: '10:00 AM', what } | null */
export function installBooking(text) {
  const s = String(text || '').trim();
  if (!s || /^not booked/i.test(s)) return null;
  const m = s.match(/^([A-Za-z]+ \d{1,2},? \d{4})(?:\s+at\s+(\d{1,2}:\d{2}\s?[AP]M))?\s*(?:[—–-]\s*(.*))?$/i);
  if (!m) return null;
  const t = Date.parse(m[1] + ' 12:00:00 UTC');
  if (isNaN(t)) return null;
  return { date: new Date(t).toISOString().slice(0, 10), time: (m[2] || '').toUpperCase().replace(/\s+/g, ' '), what: (m[3] || '').trim() };
}

/**
 * jobs: buildJobs() / buildStatementTabs() jobs. today: YYYY-MM-DD.
 * Returns { customers, booked, noName, totals }.
 */
export function customersFrom(jobs, today, veh) {   // veh: matchVehicles() map, optional
  const live = jobs.filter(j => !j.test && j.date && (j.total || j.paid || j.cancelled || j.moved || j.invoiceNo));
  const named = [], noName = { count: 0, total: 0 };
  for (const j of live) {
    const name = j.stripeOnly ? '' : String(j.name || '').trim();
    // "Walk-in — Flat repair" and "(order email not loaded)" are labels, not people
    if (!normName(name) || /^walk-?in\b/i.test(name) || /^\(.*\)$/.test(name)) { if (!j.moved && !j.voided) { noName.count++; noName.total += j.total || 0; } continue; }
    const email = normEmail((j.order && j.order.email) || (j.invoice && j.invoice.email));
    const phone = normPhone(j.order && j.order.phone);
    named.push({ j, name, nn: normName(name), email: SHOP.test(email) ? '' : email, phone });
  }

  // an email / phone under 3+ different names is not one person's
  const namesFor = (k) => { const m = new Map(); for (const x of named) if (x[k]) { if (!m.has(x[k])) m.set(x[k], new Set()); m.get(x[k]).add(x.nn); } return m; };
  const byEmail = namesFor('email'), byPhone = namesFor('phone');
  const okEmail = e => e && byEmail.get(e).size < 3, okPhone = p => p && byPhone.get(p).size < 3;

  // union-find over the keys
  const parent = new Map();
  const find = k => { let r = k; while (parent.get(r) !== r) r = parent.get(r); while (parent.get(k) !== r) { const n = parent.get(k); parent.set(k, r); k = n; } return r; };
  const add = k => { if (!parent.has(k)) parent.set(k, k); };
  const join = (a, b) => { add(a); add(b); const ra = find(a), rb = find(b); if (ra !== rb) parent.set(rb, ra); };
  for (const x of named) {
    const keys = ['n:' + x.nn, okEmail(x.email) ? 'e:' + x.email : '', okPhone(x.phone) ? 'p:' + x.phone : ''].filter(Boolean);
    keys.forEach(add);
    for (let i = 1; i < keys.length; i++) join(keys[0], keys[i]);
  }

  const groups = new Map();
  for (const x of named) { const r = find('n:' + x.nn); if (!groups.has(r)) groups.set(r, []); groups.get(r).push(x); }

  const customers = [], booked = [];
  for (const [root, xs] of groups) {
    xs.sort((a, b) => a.j.date.localeCompare(b.j.date));
    const count = new Map();
    for (const x of xs) count.set(x.name, (count.get(x.name) || 0) + 1);
    const name = [...count.entries()].sort((a, b) => b[1] - a[1] || b[0].length - a[0].length)[0][0];
    const emails = [...new Set(xs.map(x => x.email).filter(Boolean))];
    const phones = [...new Set(xs.map(x => x.phone).filter(Boolean))].map(showPhone);
    const sizes = new Set(), vehicles = new Set(), sales = [];
    let spent = 0, before = 0, owing = 0, n = 0;
    for (const { j } of xs) {
      const what = String((j.order && j.order.items) || (j.invoice && j.invoice.description) || j.label || (j.tdgDocs || []).filter(t => t.kind === 'invoice' && t.items).map(t => t.items).join('; ') || '').slice(0, 160);
      tireSizes(what).forEach(s => sizes.add(s));
      if (j.order && j.order.vehicle) vehicles.add(String(j.order.vehicle).trim());
      const counts = !j.moved && !j.voided;
      if (counts) { n++; spent += j.total || 0; before += j.subtotal || 0; owing += Math.max(0, j.balance || 0); }
      const bk = j.order && !j.cancelled && !j.moved ? installBooking(j.order.install) : null;
      if (bk && bk.date >= today) booked.push({ ...bk, customer: name, phone: phones[0] || '', what: what || bk.what, invoice: j.invoiceNo ? '#' + j.invoiceNo : '', order: j.pct || '', owing: d(Math.max(0, j.balance || 0)) });
      sales.push({ date: j.date, invoice: j.invoiceNo ? '#' + j.invoiceNo : '', order: j.pct || '', key: jobKeyOf(j), type: jobType(j), what,
        total: d(j.total || 0), paid: d(j.paid || 0), owing: d(Math.max(0, j.balance || 0)), status: j.status || '',
        install: bk ? `${bk.date}${bk.time ? ' ' + bk.time : ''}` : '',
        cars: ((veh && veh.get(jobKeyOf(j))) || {}).cars || [], maybe: ((veh && veh.get(jobKeyOf(j))) || {}).maybe || [],
        notes: (j.userNotes || []).map(u => ({ date: u.date, note: u.note })) });
    }
    // A vehicle we are sure is theirs settles the open question on their other visits
    const own = new Set(sales.flatMap(h => h.cars.filter(c => c.sure).map(c => c.vin)));
    for (const h of sales) {
      if (h.cars.length) { h.maybe = []; h.cars = h.cars.map(c => c.sure || !own.has(c.vin) ? c : { ...c, how: 'known', sure: true }); continue; }
      const known = h.maybe.filter(c => own.has(c.vin));
      if (known.length === 1) { h.cars = [{ ...known[0], how: 'known', sure: true }]; h.maybe = []; }
    }
    const cars = new Map();
    for (const h of sales) for (const c of h.cars) {
      const cur = cars.get(c.vin);
      if (!cur) cars.set(c.vin, { vin: c.vin, label: c.label, size: c.size, last: c.date, sure: c.sure });
      else { if (c.date > cur.last) cur.last = c.date; cur.sure = cur.sure || c.sure; }
    }
    for (const c of cars.values()) vehicles.add(c.label + (c.sure ? '' : '?'));
    sales.reverse();   // newest first
    customers.push({ id: root.slice(2), name, emails, phones, sizes: [...sizes], vehicles: [...vehicles], cars: [...cars.values()].sort((a, b) => b.last.localeCompare(a.last)),
      toAsk: sales.filter(h => h.maybe.length || h.cars.some(c => !c.sure)).length, sales: n, spent: d(spent), before: d(before), owing: d(owing),
      first: xs[0].j.date, last: xs[xs.length - 1].j.date, history: sales });
  }
  customers.sort((a, b) => b.last.localeCompare(a.last) || a.name.localeCompare(b.name));
  const clock = t => { const m = String(t).match(/^(\d{1,2}):(\d{2}) (AM|PM)$/); return m ? String((+m[1] % 12) + (m[3] === 'PM' ? 12 : 0)).padStart(2, '0') + m[2] : '9999'; };
  booked.sort((a, b) => (a.date + clock(a.time)).localeCompare(b.date + clock(b.time)));
  return {
    customers, booked,
    noName: { count: noName.count, total: d(noName.total) },
    totals: { customers: customers.length, repeat: customers.filter(c => c.sales > 1).length, owing: Math.round(customers.reduce((s, c) => s + c.owing, 0) * 100) / 100,
      withContact: customers.filter(c => c.emails.length || c.phones.length).length,
      withVehicle: customers.filter(c => c.cars.length).length, vehicleQuestions: customers.reduce((s, c) => s + c.toAsk, 0) },
  };
}
