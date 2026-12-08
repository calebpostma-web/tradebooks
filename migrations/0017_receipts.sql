-- Receipts sent from the app's Receipt Scanner, so statement lines can be matched to them
-- (Receipt column, exact HST, and the category when the line had none).
CREATE TABLE IF NOT EXISTS receipts (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  rcpt_date TEXT,                    -- YYYY-MM-DD from the receipt
  vendor TEXT,
  total REAL NOT NULL,
  hst REAL,
  category TEXT,                     -- the scanner's category name
  account TEXT,                      -- card / bank tapped in the scanner
  drive_url TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_receipts_total ON receipts(total);
