-- TDG's monthly Statement of Account (PDF). Negative balance = TDG owes PC Tires
-- (Customer Deposits: TDG charged the card for an order it hasn't invoiced, or never will).
CREATE TABLE IF NOT EXISTS tdg_statements (
  stmt_date TEXT PRIMARY KEY,        -- YYYY-MM-DD
  balance REAL NOT NULL,
  aging TEXT,                        -- JSON
  docs TEXT NOT NULL,                -- JSON [{type, date, number, description, amount, owing}]
  filename TEXT,
  received_at TEXT NOT NULL DEFAULT (datetime('now'))
);
