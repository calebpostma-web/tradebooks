-- "Is this the e-transfer for that order? Email the receipt." (Caleb, Dec 19: Darren Hogan's order #5067 was
-- paid by an e-transfer the books matched on their own, and nothing told him it was received.)
-- One row per e-transfer the books put on a website order by themselves. Nothing goes to a customer until
-- someone answers in the app: send = email the website's receipt, yes = right but no receipt, no = not this sale
-- (the matcher then never puts that e-transfer on that sale again).
CREATE TABLE IF NOT EXISTS receipt_asks (
  id TEXT PRIMARY KEY,                  -- '<etransfers.id>|<sale key>', e.g. 'ref:C1AC…|#5067'
  et_id TEXT NOT NULL,                  -- etransfers.id
  et_ref TEXT,                          -- Interac reference; the website payment is 'books:et:<ref>'
  job_key TEXT NOT NULL,                -- '#5067'
  invoice_no TEXT,
  order_no TEXT,
  customer TEXT,
  email TEXT,                           -- the address on the order when the ask was made
  amount REAL NOT NULL,
  et_name TEXT,
  et_date TEXT,
  memo TEXT,
  how TEXT,                             -- why the books matched it: memo | name + amount | name, part payment | tied by hand
  sale_total REAL,
  owing_after REAL,
  status TEXT NOT NULL DEFAULT 'ask',   -- ask | sent | yes | no | gone (the match no longer holds)
  sent_to TEXT,
  answered_at TEXT,
  answered_by TEXT,
  notified_at TEXT,                     -- when the "is this the one?" email went to the books inbox
  created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS receipt_asks_status ON receipt_asks(status);
