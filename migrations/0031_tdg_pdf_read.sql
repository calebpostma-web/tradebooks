-- TDG invoice / credit memo PDFs: was the PDF read for its PO and tires? NULL = not yet, 'ok', 'hand' (filled in
-- by a person before Dec 18 2026), or 'no: <why>'. See functions/_tdg_pdf.js.
ALTER TABLE tdg_docs ADD COLUMN pdf_read TEXT;
UPDATE tdg_docs SET pdf_read = 'hand' WHERE (po IS NOT NULL AND po != '') OR (items IS NOT NULL AND items != '');
