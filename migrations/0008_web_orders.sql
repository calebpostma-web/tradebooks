-- Phase 2: one row per pctires.ca order, kept from the order email (the
-- website does not keep full orders itself). Job records are built from this,
-- the website's own invoice database (WEBSITE_DB) and Stripe (stripe_lines).
CREATE TABLE IF NOT EXISTS web_orders (
  order_no TEXT PRIMARY KEY,        -- PCT-XXXXXX
  order_date TEXT,                  -- YYYY-MM-DD
  customer TEXT, email TEXT, phone TEXT, vehicle TEXT,
  subtotal REAL, hst REAL, total REAL,
  deposit REAL,                     -- card deposit taken online
  paid_online REAL,                 -- deposit, or the total when paid in full online
  payment_label TEXT,               -- what the email says (klarna, card, e-transfer…)
  tires INTEGER, items TEXT, install TEXT,
  tdg_order TEXT, tdg_so TEXT,      -- TDG order # and sales order (SO…)
  tdg_subtotal REAL, tdg_fees REAL, tdg_hst REAL, tdg_total REAL,
  source TEXT,                      -- email | paste | backfill
  received_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_web_orders_date ON web_orders(order_date);
