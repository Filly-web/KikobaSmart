-- CETTP V3.12.59: additive verification timestamp for EFD invoice requests.
-- Safe for existing records; historical rows remain NULL until processed/reprocessed.
ALTER TABLE efd_invoice_requests
    ADD COLUMN IF NOT EXISTS verified_at TIMESTAMP NULL;
