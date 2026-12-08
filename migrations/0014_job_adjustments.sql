-- Corrections to a sale that the website and Stripe can't know about.
--   cancel: order cancelled; `kept` = what we kept (e.g. a $50 deposit as a fee); the rest is not owed
--   ok:     the sale is right as it is (e.g. not a duplicate); `note` replaces the warning
CREATE TABLE IF NOT EXISTS job_adjustments (
  job_key TEXT PRIMARY KEY,          -- website order number (PCT-…) or invoice number (#5xxx)
  action TEXT NOT NULL,
  kept REAL,
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

-- A TDG invoice / credit linked to a sale by hand (e.g. the tires were swapped, so the amount and SO changed)
CREATE TABLE IF NOT EXISTS tdg_links (
  doc_number TEXT PRIMARY KEY,
  job_key TEXT NOT NULL,             -- PCT-… order number
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

-- Money taken at the counter that the website didn't record (e.g. cash on a split payment)
CREATE TABLE IF NOT EXISTS manual_payments (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  job_key TEXT NOT NULL,             -- PCT-… or #5xxx
  pay_date TEXT NOT NULL,            -- YYYY-MM-DD
  method TEXT NOT NULL,              -- Cash, Cheque, E-transfer, Debit …
  amount REAL NOT NULL,
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
