-- Receipts, going forward (2026-12-11)
-- line_receipts: "I have the receipt for this line" (Andrea's own filing: paper or a PDF she keeps), or a Drive link.
CREATE TABLE IF NOT EXISTS line_receipts (
  line_id TEXT PRIMARY KEY,
  mark TEXT NOT NULL DEFAULT 'on file',     -- 'on file' | 'paper' | 'pdf' | free text
  drive_url TEXT,
  noted_at TEXT NOT NULL DEFAULT (datetime('now'))
);
-- TDG invoice / credit memo PDFs filed to Drive from the forwarded email
ALTER TABLE tdg_docs ADD COLUMN drive_url TEXT;
-- Receipts that arrived by email (forwarded to the intake address): where from, and the message id so a repeat is filed once
ALTER TABLE receipts ADD COLUMN source TEXT;
ALTER TABLE receipts ADD COLUMN ref TEXT;
ALTER TABLE receipts ADD COLUMN filename TEXT;
CREATE INDEX IF NOT EXISTS idx_receipts_ref ON receipts(ref);
