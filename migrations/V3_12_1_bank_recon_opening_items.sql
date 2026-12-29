-- CETTP V3.12.1 additive migration: identify legacy opening outstanding imports.
-- Original transaction dates and all existing records are retained.
ALTER TABLE bank_recon_transactions ADD COLUMN is_opening_item BOOLEAN NOT NULL DEFAULT FALSE;
