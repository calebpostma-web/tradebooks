-- Home office bills paid from the personal chequing account (Andrea's "Home Office" sheet).
-- The company claims a share (allocation rate, 20%) of each; that share is "Due to Shareholder".
CREATE TABLE IF NOT EXISTS home_bills (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  bill_date TEXT NOT NULL,           -- YYYY-MM-DD
  kind TEXT NOT NULL,                -- Enbridge Gas, Hydro One, Property Tax, …
  total REAL NOT NULL,
  hst REAL NOT NULL DEFAULT 0,
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_home_bills_date ON home_bills(bill_date);
CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT);
INSERT OR IGNORE INTO app_settings (key, value) VALUES ('home_office_rate', '0.2');
