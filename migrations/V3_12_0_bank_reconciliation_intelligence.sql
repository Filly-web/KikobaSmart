-- CETTP V3.12.0 additive migration for bank reconciliation metadata.
-- The application startup migration applies equivalent ALTER TABLE statements
-- after checking existing columns, including on SQLite.
ALTER TABLE bank_recon_transactions ADD COLUMN cheque_number VARCHAR(100);
ALTER TABLE bank_recon_transactions ADD COLUMN counterparty VARCHAR(240);
