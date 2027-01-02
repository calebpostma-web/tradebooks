-- Receipt files dropped in as a folder (2027-01-01)
-- Andrea keeps her own receipts as PDFs and photos (on a jump drive). She wants them findable for a CRA audit,
-- not only ticked "I have it". Each file she drops is kept in the books' Google Drive and tied to its purchase.
-- No amounts change: a tie only puts the file's link on the line (line_receipts.drive_url).
CREATE TABLE IF NOT EXISTS receipt_files (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id INTEGER,
  hash TEXT NOT NULL UNIQUE,            -- SHA-256 of the file: the same file dropped twice is kept once
  name TEXT NOT NULL,                   -- her own file name
  folder TEXT,                          -- the folder it sat in on her drive
  size INTEGER,
  mime TEXT,
  drive_id TEXT,
  drive_url TEXT,
  drive_name TEXT,
  vendor TEXT, doc_date TEXT, total REAL, hst REAL,   -- what was read off it (can be empty)
  read_by TEXT,                         -- 'text' | 'ai' | 'name' | null (could not be read)
  status TEXT NOT NULL DEFAULT 'open',  -- 'open' (no purchase yet) | 'tied' | 'old' (before the books) | 'have' (spare copy: the purchase had its receipt) | 'skip' | 'removed'
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
-- One file per purchase; one file can cover several purchases (a statement of five invoices).
CREATE TABLE IF NOT EXISTS receipt_ties (
  line_id TEXT PRIMARY KEY,
  file_id INTEGER NOT NULL,
  how TEXT,                             -- 'auto' | 'hand'
  had_tick INTEGER NOT NULL DEFAULT 0,  -- she had already ticked "I have the receipt" on this line
  tied_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_receipt_ties_file ON receipt_ties(file_id);
