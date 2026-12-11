-- Changes the Ask box has proposed (sorting statement lines). Nothing is applied until the
-- signed-in person confirms: POST /api/ask-apply { proposalId }.
CREATE TABLE IF NOT EXISTS ask_proposals (
  id TEXT PRIMARY KEY,
  user_id INTEGER,
  question TEXT,
  changes TEXT NOT NULL,              -- JSON: validated changes, as shown on the confirm card
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  applied_at TEXT,
  cancelled_at TEXT
);
