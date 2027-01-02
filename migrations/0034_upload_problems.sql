-- Every statement upload that ended in a red message on the page (Statements or Household), with the message
-- Andrea saw. Jan 1 2027: her BMO / Amex upload failed and nothing said why. Read this table first when she
-- says an upload did not work. `head` = a CSV's heading rows only (long numbers masked), never transactions.
CREATE TABLE IF NOT EXISTS upload_problems (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id INTEGER,
  at TEXT NOT NULL DEFAULT (datetime('now')),
  page TEXT,
  file TEXT,
  size INTEGER,
  type TEXT,
  message TEXT,
  head TEXT,
  agent TEXT
);
