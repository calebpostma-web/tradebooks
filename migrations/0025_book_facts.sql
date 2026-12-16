-- Things Caleb has explained that are not a sale or a statement line yet (a bill that comes off another bill,
-- a purchase paid with his own cash). The Ask box reads them, so Andrea never has to ask him twice.
CREATE TABLE IF NOT EXISTS book_facts (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  fact TEXT NOT NULL,
  amount REAL,
  said_by TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
