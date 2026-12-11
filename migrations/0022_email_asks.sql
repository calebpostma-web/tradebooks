-- Replies to the weekly email (2026-12-11). The Worker receives the reply, parks it here with a random id,
-- and hands that id to the Pages function /api/ask-email, which runs the Ask box (the AI key lives on Pages)
-- and returns the answer for the Worker to email back. One use, five minutes.
CREATE TABLE IF NOT EXISTS email_asks (
  id TEXT PRIMARY KEY,
  user_id INTEGER NOT NULL,
  kind TEXT NOT NULL,              -- 'ask' | 'apply' | 'cancel'
  question TEXT,
  proposal_id TEXT,
  sender TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  used_at TEXT
);
