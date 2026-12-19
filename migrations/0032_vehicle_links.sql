-- Which vehicle (a VIN scanned in the bay, pctires.ca/tech → vin_scans in the website's database) a sale was for,
-- when a person said so: kind 'yes' = this sale was this vehicle, 'no' = it was not. Automatic matches are never
-- stored (they are worked out each time, like the sale records). See functions/_vehicles.js.
CREATE TABLE IF NOT EXISTS vehicle_links (
  job_key TEXT NOT NULL,
  vin TEXT NOT NULL,
  scan_date TEXT,
  kind TEXT NOT NULL DEFAULT 'yes',
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  PRIMARY KEY (job_key, vin)
);
