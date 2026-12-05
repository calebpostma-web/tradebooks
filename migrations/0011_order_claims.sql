-- One booking per order number. The order-intake Worker claims the number
-- before booking; a second copy of the same email (sent a second apart)
-- finds the claim and is logged as a duplicate. Orders booked before this
-- table existed are still caught by bookOrder's own check of the Invoices tab.
CREATE TABLE IF NOT EXISTS order_claims (
  order_no TEXT PRIMARY KEY,
  user_id INTEGER,
  claimed_at TEXT NOT NULL DEFAULT (datetime('now'))
);
