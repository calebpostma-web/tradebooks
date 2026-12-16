// ════════════════════════════════════════════════════════════════════
// CAPITAL COST ALLOWANCE (depreciation for tax), for the T2 estimate. Fixed assets: D1 fixed_assets (migration 0028).
// Pooled by class, declining balance, fiscal year Apr 1 – Mar 31. First year:
//   rii  = Reaccelerated Investment Incentive: acquired after 2024 and in use before 2030 → 1.5 × the class rate, no
//          half-year rule (Class 8: 30%). Bill C-15 (Budget 2025); MNP confirms when they file.
//   half = half-year rule (half the rate), full = 100%.
// Equipment bought on or after Sept 15, 2026 may get 100% under the proposed "productivity mega deduction": not
// assumed here (proposed, not law); add such an asset with first_year 'full' once MNP says so.
// Disposals: proceeds (up to cost) come off the class's UCC in that year.
// ════════════════════════════════════════════════════════════════════

const r2 = n => Math.round(n * 100) / 100;
const fyOf = d => { const y = +d.slice(0, 4), m = +d.slice(5, 7); return m >= 4 ? y : y - 1; };   // FY named by its start year
const FACTOR = { rii: 1.5, half: 0.5, full: null };

/** CCA for the fiscal year that starts Apr 1 of fyStartYear. */
export function ccaForYear(assets, fyStartYear) {
  const classes = new Map();
  for (const a of assets || []) {
    const k = String(a.cca_class);
    if (!classes.has(k)) classes.set(k, { cls: k, rate: +a.rate, assets: [] });
    classes.get(k).assets.push(a);
  }
  const out = [];
  let total = 0;
  for (const c of classes.values()) {
    const first = Math.min(...c.assets.map(a => fyOf(a.acquired)));
    let ucc = 0, row = null;
    for (let y = first; y <= fyStartYear; y++) {
      const adds = c.assets.filter(a => fyOf(a.acquired) === y);
      const addCost = adds.reduce((s, a) => s + +a.cost, 0);
      const gone = c.assets.filter(a => a.disposed && fyOf(a.disposed) === y).reduce((s, a) => s + Math.min(+a.proceeds || 0, +a.cost), 0);
      const open = ucc;
      let cca = Math.max(0, open - gone) * c.rate;
      for (const a of adds) cca += FACTOR[a.first_year || 'rii'] == null ? +a.cost : +a.cost * c.rate * FACTOR[a.first_year || 'rii'];
      cca = r2(Math.min(cca, open + addCost - gone));
      ucc = r2(open + addCost - gone - cca);
      row = { cls: c.cls, rate: c.rate, uccOpen: r2(open), additions: r2(addCost), disposals: r2(gone), cca, uccClose: ucc,
        assets: c.assets.filter(a => fyOf(a.acquired) <= y).map(a => ({ name: a.name, cost: +a.cost, acquired: a.acquired, firstYear: a.first_year })) };
    }
    if (row) { out.push(row); total += row.cca; }
  }
  return { fy: fyStartYear, cca: r2(total), classes: out };
}
