-- Hours the kids enter themselves on the hours page (aibookkeeper.ca/hours?k=<private link>).
-- They wait here until Caleb or Andrea OK them; an OK copies them into the Work Log tab, where pay runs read them.
-- Nothing is ever deleted: a removed or refused entry keeps its row with a status.
CREATE TABLE IF NOT EXISTS kid_hours (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id INTEGER NOT NULL,
  employee_id TEXT NOT NULL,
  employee_name TEXT NOT NULL,
  work_date TEXT NOT NULL,
  hours REAL NOT NULL,
  tasks TEXT NOT NULL,
  note TEXT,
  status TEXT NOT NULL DEFAULT 'pending',   -- pending | approved | refused | removed
  entered_at TEXT NOT NULL DEFAULT (datetime('now')),
  decided_at TEXT,
  decided_by INTEGER,
  rate REAL,
  reason TEXT
);
CREATE INDEX IF NOT EXISTS kid_hours_user_status ON kid_hours (user_id, status, work_date);
CREATE INDEX IF NOT EXISTS kid_hours_emp ON kid_hours (user_id, employee_id, work_date);
