-- CETTP V3.12.60: idempotent repair for databases missing the V3.12.59 column.
-- Safe additive change: existing rows and attachment data are preserved.
ALTER TABLE efd_invoice_requests
    ADD COLUMN IF NOT EXISTS verified_at TIMESTAMP NULL;
