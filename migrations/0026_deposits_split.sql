-- One bank deposit that pays several invoices (Andrea, Dec 15: $3,220 cash = #5052 + #5037 + #5019 + #5053),
-- and deposits typed in from the BMO app before the month's statement is uploaded.
CREATE TABLE IF NOT EXISTS bank_deposits (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  dep_date TEXT NOT NULL,             -- the day it went into BMO
  amount REAL NOT NULL,
  how TEXT,                           -- cash | cheque | cash and cheques
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE TABLE IF NOT EXISTS deposit_parts (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  deposit TEXT NOT NULL,              -- 'line:<statement_lines.id>' or 'dep:<bank_deposits.id>'
  job_key TEXT,                       -- the sale this part paid; NULL for the rest (tip, keep the change)
  amount REAL NOT NULL,
  kind TEXT NOT NULL DEFAULT 'sale',  -- sale | tip | keep
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS deposit_parts_dep ON deposit_parts(deposit);
