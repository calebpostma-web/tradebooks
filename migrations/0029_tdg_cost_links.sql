-- Tire cost on sales that have no website order (Caleb, Dec 17 2026: "the costs should be accurate").
-- tdg_docs.po / items: the PO name and the tires on TDG's invoice PDF (PO = the PCT number for website orders,
-- a customer's name for orders Caleb places by hand).
-- tdg_links.parts: one TDG invoice whose tires went to several sales: JSON [{ "key": "#342300", "amount": 1065.45 }]
-- (amounts incl. HST). job_key may now be any sale key (#5073, #342282 (2026-11-23)), not only PCT-….
ALTER TABLE tdg_docs ADD COLUMN items TEXT;
ALTER TABLE tdg_links ADD COLUMN parts TEXT;
