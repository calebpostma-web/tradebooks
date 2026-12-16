-- One purchase split across several of Andrea's columns (Costco: tire shop supplies + uniforms, one HST).
-- JSON [{ "category": "<CATS key>", "amount": <before HST, positive> }, ...], or NULL for a one-category pick.
ALTER TABLE line_choices ADD COLUMN parts TEXT;
