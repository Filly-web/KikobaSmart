-- CETTP V3.11.3: safely widen intelligent match explanation storage.
-- PostgreSQL ALTER COLUMN TYPE preserves all existing reconciliation records.
ALTER TABLE bank_recon_matches
    ALTER COLUMN method TYPE VARCHAR(255);
