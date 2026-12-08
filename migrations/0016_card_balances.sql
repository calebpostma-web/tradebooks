-- Card balance typed in from the Amex app ("Current Balance"), so AP is right between statements.
CREATE TABLE IF NOT EXISTS card_balances (
  account TEXT NOT NULL,             -- AMEX
  as_of TEXT NOT NULL,               -- YYYY-MM-DD
  balance REAL NOT NULL,
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  PRIMARY KEY (account, as_of)
);
