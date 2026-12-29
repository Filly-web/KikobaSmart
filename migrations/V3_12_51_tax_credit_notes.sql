-- V3.12.51: additive Tax Credit Note register and audit tables.
-- Safe to run more than once; does not alter or delete existing CETTP data.
CREATE TABLE IF NOT EXISTS tax_credit_notes (
 id SERIAL PRIMARY KEY,
 credit_note_no VARCHAR(100) NOT NULL UNIQUE,
 insured_name VARCHAR(200) NOT NULL, mobile_number VARCHAR(60) NOT NULL, country VARCHAR(100) NOT NULL DEFAULT 'Tanzania',
 customer_tin VARCHAR(40) NOT NULL, vrn VARCHAR(40), reference VARCHAR(120), agent VARCHAR(160) NOT NULL,
 cover_type VARCHAR(120) NOT NULL, debit_note_no VARCHAR(100) NOT NULL, premium_description VARCHAR(500) NOT NULL,
 cancellation_reason TEXT NOT NULL, net_amount NUMERIC(18,2) NOT NULL, vat_amount NUMERIC(18,2) NOT NULL DEFAULT 0,
 gross_amount NUMERIC(18,2) NOT NULL, exchange_rate NUMERIC(18,6) NOT NULL DEFAULT 0, prepared_by VARCHAR(120) NOT NULL,
 credit_note_date DATE NOT NULL, cancelled_efd_verification_code VARCHAR(180), efd_code_updated_by VARCHAR(120),
 efd_code_updated_at TIMESTAMP WITHOUT TIME ZONE, document_filename VARCHAR(180) NOT NULL, document_data BYTEA NOT NULL,
 status VARCHAR(20) NOT NULL DEFAULT 'Processed', created_by VARCHAR(120) NOT NULL,
 created_at TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_tax_credit_notes_credit_note_no ON tax_credit_notes (credit_note_no);
CREATE INDEX IF NOT EXISTS ix_tax_credit_notes_insured_name ON tax_credit_notes (insured_name);
CREATE INDEX IF NOT EXISTS ix_tax_credit_notes_cancelled_efd_verification_code ON tax_credit_notes (cancelled_efd_verification_code);
CREATE INDEX IF NOT EXISTS ix_tax_credit_notes_status ON tax_credit_notes (status);
CREATE INDEX IF NOT EXISTS ix_tax_credit_notes_created_at ON tax_credit_notes (created_at);
CREATE TABLE IF NOT EXISTS tax_credit_note_audit (
 id SERIAL PRIMARY KEY, credit_note_id INTEGER NOT NULL REFERENCES tax_credit_notes(id), actor VARCHAR(120) NOT NULL,
 action VARCHAR(80) NOT NULL, details TEXT, created_at TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_tax_credit_note_audit_credit_note_id ON tax_credit_note_audit (credit_note_id);
CREATE INDEX IF NOT EXISTS ix_tax_credit_note_audit_created_at ON tax_credit_note_audit (created_at);
