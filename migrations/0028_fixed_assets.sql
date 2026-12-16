-- Equipment depreciated over years instead of expensed (Caleb, Dec 16: tire machine and balancer).
-- cost = before HST (the HST is claimed as an ITC on the purchase line). line_id = the statement line it was paid with.
-- first_year: 'rii' = Reaccelerated Investment Incentive (acquired after 2024, in use before 2030: 1.5 x the full rate,
-- no half-year rule), 'half' = half-year rule, 'full' = 100% (immediate expensing).
CREATE TABLE IF NOT EXISTS fixed_assets (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  cca_class TEXT NOT NULL,
  rate REAL NOT NULL,
  cost REAL NOT NULL,
  acquired TEXT NOT NULL,
  line_id TEXT,
  first_year TEXT NOT NULL DEFAULT 'rii',
  disposed TEXT,
  proceeds REAL,
  note TEXT,
  created_at TEXT DEFAULT (datetime('now'))
);
INSERT INTO fixed_assets (name, cca_class, rate, cost, acquired, line_id, first_year, note) VALUES
 ('Tire shop equipment from Capital Automotive (tire machine or balancer)', '8', 0.20, 2499.00, '2026-04-02', 'BMO|2026-04-02|-2823.87|1', 'rii', 'Caleb Dec 16: the tire machine and balancer are depreciated. $2,823.87 incl. HST $324.87 (ITC claimed).'),
 ('Tire shop equipment from Canadian Auto Equipment (2388546 Alberta Ltd.) (tire machine or balancer)', '8', 0.20, 2725.00, '2026-04-16', 'AMEX|2026-04-16|3079.25|1', 'rii', 'Caleb Dec 16: the tire machine and balancer are depreciated. $3,079.25 incl. HST $354.25 (ITC claimed).');
