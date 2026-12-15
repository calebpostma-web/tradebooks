-- Invoices sent before the shared 5000 number series (Andrea's 3422xx numbers, made in the Invoice Wizard,
-- saved as a PDF and emailed, but never saved in the books). Loaded by hand from the PDFs she sent, so every
-- invoice that went out is on the record. Read by _jobs.js as sales like the website's own invoices.
-- `number` is the number printed on the invoice; a few were used twice (342282 May + Nov, 342317 Oct), so the
-- row id, not the number, is the key.
CREATE TABLE IF NOT EXISTS old_invoices (
  id TEXT PRIMARY KEY,
  number TEXT NOT NULL,
  inv_date TEXT NOT NULL,
  customer TEXT,
  email TEXT,
  description TEXT,
  pre_tax REAL,
  tax REAL,
  total REAL NOT NULL,
  kind TEXT NOT NULL DEFAULT 'books',
  note TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
