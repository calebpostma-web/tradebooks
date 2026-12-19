// ════════════════════════════════════════════════════════════════════
// VEHICLES ON SALES (Dec 19 2026)
//
// Caleb takes a photo of the VIN of every car that comes into the bay
// (pctires.ca/tech). Each scan is saved by the website into its database
// (table vin_scans: day, VIN, year / make / model, the size the vehicle
// takes). This puts those scans on the sales, so a customer's card shows
// what they drive with nothing extra to tap in the bay and nothing for
// the customer to fill in.
//
// A scan belongs to a sale when a person said so: in the bay ("Whose car is
// this?" on the tech page, kept on the scan as invoice_seq / pick) or on
// the customer's card (vehicle_links). Failing that, when it is the only
// fit: scanned on the day the tires went on or were paid for, and the same
// size as the tires sold. On the real scans that guess was right for about
// one sale in four (the size a VIN decodes to is what the car came with,
// and people come on other days than they booked), which is why the tap in
// the bay exists. Anything less certain is offered as a question on the
// card, never stated as fact, and only when it is a short list.
// Nothing automatic is stored: it is worked out each time.
// ════════════════════════════════════════════════════════════════════

import { jobKeyOf } from './_jobs.js';
import { jobType } from './_reports.js';
import { tireSizes, installBooking } from './_customers.js';

const DAY = 864e5;
const addDays = (ymd, n) => new Date(Date.parse(ymd + 'T12:00:00Z') + n * DAY).toISOString().slice(0, 10);
/** P255/70R16, LT255/70R16 and 255/70R16 are the same size on a sidewall for matching. */
export const bareSize = s => String(s || '').toUpperCase().replace(/\s+/g, '').replace(/^(P|LT|C|ST)(?=\d)/, '');
export const vehicleLabel = v => [v.year, v.make, v.model, v.trim].filter(Boolean).join(' ').replace(/\s+/g, ' ').trim() || 'Vehicle';

/** Scans from the website's database, newest last. Never throws (the customer list works without them). */
export async function loadVinScans(env, from) {
  if (!env.WEBSITE_DB) return [];
  const q = cols => env.WEBSITE_DB.prepare(`SELECT scan_date, vin, year, make, model, trim, size, size_source, ts${cols} FROM vin_scans WHERE scan_date >= ?1 ORDER BY scan_date, ts`).bind(from).all();
  try { return (await q(', invoice_seq, pick')).results || []; }
  catch (e) { try { return (await q('')).results || []; } catch (e2) { return []; } }
}
export async function loadVehicleLinks(env) {
  try { return (await env.DB.prepare('SELECT job_key, vin, scan_date, kind FROM vehicle_links').all()).results || []; }
  catch (e) { return []; }
}

/**
 * jobs: buildJobs() jobs. scans: vin_scans rows. links: vehicle_links rows.
 * → Map(jobKey → { cars: [{ vin, label, size, date, how, sure }], maybe: [{ vin, label, size, date }] })
 *   how: 'picked' (a person said so) | 'size' (the only scan that day of the size sold) | 'only' (the only car and
 *   the only sale that day; sure only when the sizes agree or one is unknown... kept unsure when they differ).
 */
export function matchVehicles(jobs, scans, links) {
  const out = new Map();
  const slot = k => { if (!out.has(k)) out.set(k, { cars: [], maybe: [] }); return out.get(k); };
  const car = (s, how, sure) => ({ vin: s.vin, label: vehicleLabel(s), size: s.size || '', date: s.scan_date, how, sure });
  const yes = new Map(), no = new Set();
  for (const l of links || []) { if (l.kind === 'no') no.add(l.job_key + '|' + l.vin); else { if (!yes.has(l.vin)) yes.set(l.vin, []); yes.get(l.vin).push(l); } }

  // What each sale can be matched on
  const J = [];
  for (const j of jobs) {
    if (j.test || j.moved || j.voided || !j.date || jobType(j) === 'Consulting') continue;
    const key = jobKeyOf(j);
    const what = String((j.order && j.order.items) || (j.invoice && j.invoice.description) || j.label || (j.tdgDocs || []).filter(t => t.kind === 'invoice' && t.items).map(t => t.items).join('; ') || '');
    const sizes = new Set(tireSizes(what).map(bareSize));
    const bk = j.order ? installBooking(j.order.install) : null;
    const days = new Set();
    if (bk) days.add(bk.date);
    // the day they came in to pay: any payment that was not the online payment on the order's own day
    for (const p of j.payments || []) if (p.date && p.amount > 0 && (!j.order || p.date > j.date)) days.add(p.date);
    if (!j.order) days.add(j.date);            // a walk-in / counter invoice is made the day the car is there
    // an online order with no booking and nothing paid at the counter: any day in the next 30, on size alone
    const loose = j.order && !days.size ? [j.date, addDays(j.date, 30)] : null;
    J.push({ key, j, sizes, days, loose });
  }
  const byKey = new Map(J.map(x => [x.key, x]));

  // 1. What a person said
  const taken = new Set();   // scan_date|vin already placed
  const byInvoice = new Map(J.filter(x => x.j.invoiceNo).map(x => [String(x.j.invoiceNo), x]));
  for (const s of scans) {
    // tapped in the bay: this vehicle is for that invoice
    const x = s.invoice_seq ? byInvoice.get(String(s.invoice_seq)) : null;
    if (x && !no.has(x.key + '|' + s.vin)) { slot(x.key).cars.push(car(s, 'picked', true)); taken.add(s.scan_date + '|' + s.vin); }
  }
  for (const s of scans) {
    if (taken.has(s.scan_date + '|' + s.vin)) continue;
    for (const l of yes.get(s.vin) || []) {
      if (l.scan_date && l.scan_date !== s.scan_date) continue;
      if (!byKey.has(l.job_key)) continue;
      slot(l.job_key).cars.push(car(s, 'picked', true)); taken.add(s.scan_date + '|' + s.vin); break;
    }
  }

  // 2. Day by day
  const byDay = new Map();
  for (const s of scans) { if (taken.has(s.scan_date + '|' + s.vin)) continue; if (!byDay.has(s.scan_date)) byDay.set(s.scan_date, []); byDay.get(s.scan_date).push(s); }
  const fits = (x, s) => !no.has(x.key + '|' + s.vin) && !(s.pick === 'walkin' && x.j.order) && (x.days.has(s.scan_date) || (x.loose && s.scan_date >= x.loose[0] && s.scan_date <= x.loose[1] && s.size && x.sizes.has(bareSize(s.size))));
  const sameSize = (x, s) => !!s.size && x.sizes.has(bareSize(s.size));
  for (const [day, ss] of byDay) {
    const cand = J.filter(x => ss.some(s => fits(x, s)));
    if (!cand.length) continue;
    const left = new Set(ss), open = new Set(cand.filter(x => !slot(x.key).cars.length));
    // the only scan of the size sold, and the only sale of that size
    for (const s of ss) {
      const m = [...open].filter(x => fits(x, s) && sameSize(x, s));
      if (m.length !== 1) continue;
      const rivals = ss.filter(t => left.has(t) && fits(m[0], t) && sameSize(m[0], t));
      if (rivals.length !== 1) continue;
      slot(m[0].key).cars.push(car(s, 'size', true)); left.delete(s); open.delete(m[0]);
    }
    // one car and one sale left that day
    const rest = [...left], sales = [...open].filter(x => rest.some(s => x.days.has(s.scan_date) && fits(x, s)));
    if (rest.length === 1 && sales.length === 1 && fits(sales[0], rest[0])) {
      const x = sales[0], s = rest[0];
      // sizes that disagree are common (a truck on bigger tires than it came with), so it stays a question
      slot(x.key).cars.push(car(s, 'only', !(s.size && x.sizes.size && !sameSize(x, s))));
      continue;
    }
    for (const x of sales) for (const s of rest) if (x.days.has(s.scan_date) && fits(x, s)) slot(x.key).maybe.push(car(s, 'maybe', false));
  }
  // A long list, or one spread over several days, is noise, not a question
  for (const v of out.values()) { if (v.maybe.length > 3 || new Set(v.maybe.map(c => c.date)).size > 1) v.maybe = []; }
  return out;
}
