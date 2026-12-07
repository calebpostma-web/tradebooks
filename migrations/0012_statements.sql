-- Phase 4b: BMO and Amex statements uploaded in the app (PDF read in the browser,
-- checked against the statement's own totals before saving).
CREATE TABLE IF NOT EXISTS statements (
  id TEXT PRIMARY KEY,                 -- '<account>|<period_end>'
  account TEXT NOT NULL,               -- 'BMO' | 'AMEX'
  period_start TEXT NOT NULL,
  period_end TEXT NOT NULL,
  opening REAL,                        -- BMO opening balance / Amex previous balance
  closing REAL,                        -- BMO closing balance / Amex new balance
  debits REAL, credits REAL,
  line_count INTEGER,
  filename TEXT,
  uploaded_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS statement_lines (
  id TEXT PRIMARY KEY,                 -- '<account>|<date>|<amount>|<n>' (n = repeat on the same day)
  statement_id TEXT NOT NULL,
  account TEXT NOT NULL,
  line_date TEXT NOT NULL,             -- transaction date
  posted TEXT,                         -- Amex posting date
  description TEXT NOT NULL,
  amount REAL NOT NULL,                -- BMO: + in / − out.  Amex: + charge / − payment or credit
  balance REAL,                        -- BMO running balance
  card TEXT,                           -- Amex card holder ('CALEB POSTMA', 'ANDREA POSTMA', 'Payments')
  seq INTEGER                          -- order on the statement
);
CREATE INDEX IF NOT EXISTS idx_statement_lines_date ON statement_lines(account, line_date);

-- Andrea's own picks for lines the app can't place by itself (or overrides).
CREATE TABLE IF NOT EXISTS line_choices (
  line_id TEXT PRIMARY KEY,
  category TEXT NOT NULL,              -- category key (see _bank.js CATS)
  hst_mode TEXT NOT NULL DEFAULT 'auto', -- 'auto' (13/113) | 'none' | amount as text
  name TEXT,                           -- her name for the line, optional
  note TEXT,
  chosen_at TEXT NOT NULL DEFAULT (datetime('now'))
);
