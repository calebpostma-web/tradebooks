-- Notes on a sale (Andrea, Dec 15: "I'll make a note" — there was nowhere to put one), and
-- money that reached the bank tied by hand to the sale it paid ("make the invoice" / "it's this invoice").
CREATE TABLE IF NOT EXISTS job_notes (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  job_key TEXT NOT NULL,              -- PCT-…, #5070, #342282 (2026-11-23)
  note TEXT NOT NULL,
  author TEXT,                        -- app | phone | Ask box | email | auto
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS job_notes_key ON job_notes(job_key);

CREATE TABLE IF NOT EXISTS money_links (
  source TEXT PRIMARY KEY,            -- 'et:<etransfers.id>' or 'line:<statement_lines.id>'
  job_key TEXT,                       -- the sale it paid; NULL = no invoice wanted for this one
  reason TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
