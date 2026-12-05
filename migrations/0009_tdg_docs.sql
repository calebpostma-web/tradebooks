-- Phase 3: TDG invoices and credit memos, from TDG's document emails
-- ("Tire Discounter Group Inc.: Invoice #INV… | Sales Order #SO…, for the
-- amount of $…"). Matched to job records by sales order or amount + date.
CREATE TABLE IF NOT EXISTS tdg_docs (
  number TEXT PRIMARY KEY,          -- INV730684 / CM5156446409
  kind TEXT NOT NULL,               -- invoice | credit
  doc_date TEXT NOT NULL,           -- YYYY-MM-DD the email was sent
  so TEXT,                          -- SO739578 (invoices; older emails omit it)
  rma TEXT,                         -- RMA947109 (credit memos)
  amount REAL NOT NULL,             -- total incl. HST, always positive
  po TEXT,                          -- PCT-… when known (from the PDF)
  source TEXT,                      -- email | forward | backfill
  received_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_tdg_docs_date ON tdg_docs(doc_date);
CREATE INDEX IF NOT EXISTS idx_tdg_docs_so ON tdg_docs(so);
