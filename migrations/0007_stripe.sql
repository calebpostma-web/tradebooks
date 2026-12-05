-- Phase 1: Stripe payouts and the transactions inside each one,
-- read with the read-only key. Amounts are in cents.
CREATE TABLE IF NOT EXISTS stripe_payouts (
  id TEXT PRIMARY KEY,               -- po_...
  arrival_date TEXT NOT NULL,        -- YYYY-MM-DD, the day it reaches BMO
  amount INTEGER NOT NULL,
  currency TEXT,
  status TEXT,                       -- paid, in_transit, pending, failed, canceled
  automatic INTEGER,
  created TEXT,
  lines_synced INTEGER NOT NULL DEFAULT 0,
  line_count INTEGER,
  synced_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_stripe_payouts_arrival ON stripe_payouts(arrival_date);

CREATE TABLE IF NOT EXISTS stripe_lines (
  id TEXT PRIMARY KEY,               -- txn_... (balance transaction)
  payout_id TEXT NOT NULL,
  category TEXT,                     -- charge, refund, payout_minimum_balance_hold, ...
  created TEXT,                      -- ISO time of the sale or refund
  gross INTEGER, fee INTEGER, net INTEGER,
  description TEXT,
  source_id TEXT,                    -- ch_ / re_
  payment_intent TEXT,               -- pi_ (links to the website's invoice in phase 2)
  order_ref TEXT,                    -- PCT-... from the payment's metadata
  invoice_no TEXT,                   -- website invoice number, when the reader tagged it
  customer TEXT
);
CREATE INDEX IF NOT EXISTS idx_stripe_lines_payout ON stripe_lines(payout_id);
CREATE INDEX IF NOT EXISTS idx_stripe_lines_pi ON stripe_lines(payment_intent);

-- One row per sync run (throttles the on-demand route; shows when it last ran)
CREATE TABLE IF NOT EXISTS stripe_sync_runs (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ran_at TEXT NOT NULL DEFAULT (datetime('now')),
  result TEXT
);
