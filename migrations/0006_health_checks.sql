-- ══════════════════════════════════════════════════════════════════
-- Migration 0006 — health checks
--
-- One row per run of the twice-daily health check (order-intake Worker
-- cron, see functions/_health.js). ok = 1 when every check passed;
-- detail = the checks as JSON. Used to email once on failure and once
-- on recovery, and later to show a status line on the app's home screen.
--
-- Run with:
--   npx wrangler d1 execute tradebooks-db --remote --file=./migrations/0006_health_checks.sql
-- ══════════════════════════════════════════════════════════════════

CREATE TABLE IF NOT EXISTS health_checks (
  id         INTEGER PRIMARY KEY AUTOINCREMENT,
  checked_at TEXT NOT NULL DEFAULT (datetime('now')),
  ok         INTEGER NOT NULL,
  detail     TEXT
);
CREATE INDEX IF NOT EXISTS idx_health_checks_at ON health_checks(checked_at DESC);
