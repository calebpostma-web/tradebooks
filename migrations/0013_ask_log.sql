-- Questions asked in the app's Ask box, with the answers given (to see what
-- Andrea needs and where the books data falls short).
CREATE TABLE IF NOT EXISTS ask_log (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id INTEGER,
  asked_at TEXT NOT NULL DEFAULT (datetime('now')),
  question TEXT NOT NULL,
  answer TEXT,
  model TEXT,
  input_tokens INTEGER,
  cached_tokens INTEGER,
  output_tokens INTEGER,
  error TEXT
);
