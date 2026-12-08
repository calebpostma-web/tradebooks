-- Household books (Caleb, Dec 8 2026): the family's personal accounts, kept 100% apart
-- from the corporation's books. Separate tables; nothing in the business code reads them.
-- Amounts here are household cash flow: + money into the household, − money out
-- (a card charge is −, a card payment received is +).

CREATE TABLE IF NOT EXISTS hh_accounts (
  account TEXT PRIMARY KEY,            -- '<BANK>-<last 4>' e.g. 'BMO-1234', 'AMEX-1005'
  kind TEXT NOT NULL,                  -- 'bank' | 'card' | 'loan'
  label TEXT,                          -- "Joint chequing", "Andrea's Amex" …
  owner TEXT                           -- 'Caleb' | 'Andrea' | 'Joint'
);

CREATE TABLE IF NOT EXISTS hh_statements (
  id TEXT PRIMARY KEY,                 -- '<account>|<period_end>'
  account TEXT NOT NULL,
  period_start TEXT NOT NULL,
  period_end TEXT NOT NULL,
  opening REAL, closing REAL, debits REAL, credits REAL,
  line_count INTEGER,
  filename TEXT,
  uploaded_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS hh_lines (
  id TEXT PRIMARY KEY,                 -- '<account>|<date>|<amount>|<n>'
  statement_id TEXT NOT NULL,
  account TEXT NOT NULL,
  line_date TEXT NOT NULL,
  posted TEXT,
  description TEXT NOT NULL,
  amount REAL NOT NULL,                -- + in / − out (household view)
  balance REAL,
  card TEXT,                           -- card holder on an Amex statement
  seq INTEGER
);
CREATE INDEX IF NOT EXISTS idx_hh_lines_date ON hh_lines(line_date);

-- Picks for lines the rules can't place ('vendor:<key>' = always for that vendor)
CREATE TABLE IF NOT EXISTS hh_choices (
  line_id TEXT PRIMARY KEY,
  category TEXT NOT NULL,
  person TEXT,                         -- whose tax return (Caleb / Andrea / a child's name)
  note TEXT,
  chosen_at TEXT NOT NULL DEFAULT (datetime('now'))
);

-- Home office bills found on a household statement are linked here (one bill per line)
ALTER TABLE home_bills ADD COLUMN source_line TEXT;
CREATE UNIQUE INDEX IF NOT EXISTS idx_home_bills_source ON home_bills(source_line) WHERE source_line IS NOT NULL;
