-- CETTP V3.9.0 additive PostgreSQL migration.
-- Safe to execute repeatedly. Does not alter or remove existing CETTP data.
CREATE TABLE IF NOT EXISTS bank_recon_accounts (
 id SERIAL PRIMARY KEY, account_code VARCHAR(40) NOT NULL UNIQUE, account_number VARCHAR(80) NOT NULL,
 account_name VARCHAR(180) NOT NULL, responsible_officer VARCHAR(160) NOT NULL DEFAULT 'Filbert',
 bank_name VARCHAR(120), gl_account_code VARCHAR(80), active BOOLEAN NOT NULL DEFAULT TRUE,
 created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_accounts_account_code ON bank_recon_accounts(account_code);
CREATE INDEX IF NOT EXISTS ix_bank_recon_accounts_account_number ON bank_recon_accounts(account_number);
CREATE TABLE IF NOT EXISTS bank_recon_periods (
 id SERIAL PRIMARY KEY, account_id INTEGER NOT NULL REFERENCES bank_recon_accounts(id),
 period VARCHAR(7) NOT NULL, status VARCHAR(40) NOT NULL DEFAULT 'Not Started',
 date_tolerance INTEGER NOT NULL DEFAULT 3, bank_opening NUMERIC(18,2), bank_closing NUMERIC(18,2),
 book_opening NUMERIC(18,2), book_closing NUMERIC(18,2), prepared_by VARCHAR(160), reviewed_by VARCHAR(160),
 approved_by VARCHAR(160), created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
 updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP, CONSTRAINT uq_bank_recon_account_period UNIQUE(account_id,period)
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_periods_account_id ON bank_recon_periods(account_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_periods_period ON bank_recon_periods(period);
CREATE TABLE IF NOT EXISTS bank_recon_batches (
 id SERIAL PRIMARY KEY, period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 source_type VARCHAR(30) NOT NULL, filename VARCHAR(255) NOT NULL, uploaded_by VARCHAR(160),
 uploaded_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP, row_count INTEGER NOT NULL DEFAULT 0
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_batches_period_id ON bank_recon_batches(period_id);
CREATE TABLE IF NOT EXISTS bank_recon_transactions (
 id SERIAL PRIMARY KEY, period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 batch_id INTEGER NOT NULL REFERENCES bank_recon_batches(id), source_type VARCHAR(20) NOT NULL,
 transaction_date DATE NOT NULL, value_date DATE, reference VARCHAR(180), normalized_reference VARCHAR(180),
 description VARCHAR(1000), debit NUMERIC(18,2) NOT NULL DEFAULT 0, credit NUMERIC(18,2) NOT NULL DEFAULT 0,
 amount NUMERIC(18,2) NOT NULL, running_balance NUMERIC(18,2), currency VARCHAR(10) DEFAULT 'TZS',
 match_status VARCHAR(30) NOT NULL DEFAULT 'Unmatched', created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_transactions_period_id ON bank_recon_transactions(period_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_transactions_batch_id ON bank_recon_transactions(batch_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_transactions_transaction_date ON bank_recon_transactions(transaction_date);
CREATE INDEX IF NOT EXISTS ix_bank_recon_transactions_normalized_reference ON bank_recon_transactions(normalized_reference);
CREATE TABLE IF NOT EXISTS bank_recon_matches (
 id SERIAL PRIMARY KEY, period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 match_type VARCHAR(30) NOT NULL DEFAULT 'one-to-one', method VARCHAR(80) NOT NULL,
 confidence VARCHAR(30) NOT NULL, amount NUMERIC(18,2) NOT NULL, created_by VARCHAR(160),
 created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_matches_period_id ON bank_recon_matches(period_id);
CREATE TABLE IF NOT EXISTS bank_recon_match_items (
 id SERIAL PRIMARY KEY, match_id INTEGER NOT NULL REFERENCES bank_recon_matches(id),
 transaction_id BIGINT NOT NULL UNIQUE REFERENCES bank_recon_transactions(id)
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_match_items_match_id ON bank_recon_match_items(match_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_match_items_transaction_id ON bank_recon_match_items(transaction_id);
CREATE TABLE IF NOT EXISTS bank_recon_exceptions (
 id SERIAL PRIMARY KEY, period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 transaction_id INTEGER REFERENCES bank_recon_transactions(id), category VARCHAR(80) NOT NULL,
 explanation TEXT, responsible_officer VARCHAR(160), expected_resolution_date DATE,
 status VARCHAR(30) NOT NULL DEFAULT 'Open', created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_exceptions_period_id ON bank_recon_exceptions(period_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_exceptions_transaction_id ON bank_recon_exceptions(transaction_id);
CREATE TABLE IF NOT EXISTS bank_recon_approvals (
 id SERIAL PRIMARY KEY, period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 action VARCHAR(30) NOT NULL, comments TEXT, actor VARCHAR(160), created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_approvals_period_id ON bank_recon_approvals(period_id);
CREATE TABLE IF NOT EXISTS bank_recon_audit_logs (
 id SERIAL PRIMARY KEY, period_id INTEGER REFERENCES bank_recon_periods(id),
 action VARCHAR(100) NOT NULL, details TEXT, actor VARCHAR(160), created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_audit_logs_period_id ON bank_recon_audit_logs(period_id);
