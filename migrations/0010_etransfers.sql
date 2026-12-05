-- Phase 4a: Interac e-Transfer notices from the BMO account (forwarded from postmacontracting Gmail)
CREATE TABLE IF NOT EXISTS etransfers (
  id TEXT PRIMARY KEY,            -- 'ref:<Interac reference>' or 'x:<date>|<dir>|<amount>|<name>'
  et_date TEXT NOT NULL,          -- YYYY-MM-DD from the notice
  direction TEXT NOT NULL,        -- 'in' | 'out'
  done INTEGER NOT NULL DEFAULT 1,-- 1 = deposited / accepted; 0 = notice only
  needs_claim INTEGER NOT NULL DEFAULT 0, -- 'sent you $X. Claim your deposit!' (not auto-deposit)
  name TEXT NOT NULL,
  amount REAL NOT NULL,
  ref TEXT,
  memo TEXT,                      -- sender's message (Prema invoice number on our payments)
  reply TEXT,                     -- recipient's reply message
  source TEXT,
  received_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_etransfers_date ON etransfers(et_date);
