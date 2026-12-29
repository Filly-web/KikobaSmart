-- V3.12.30: Additive CETTP Bank Reconciliation AI Assistant tables.
-- Existing reconciliation transactions, matches, users and other modules are not modified.
CREATE TABLE IF NOT EXISTS bank_recon_ai_analyses (
    id SERIAL PRIMARY KEY,
    period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
    engine VARCHAR(40) NOT NULL DEFAULT 'CETTP Internal',
    status VARCHAR(30) NOT NULL DEFAULT 'Completed',
    examined_count INTEGER NOT NULL DEFAULT 0,
    suggestion_count INTEGER NOT NULL DEFAULT 0,
    summary TEXT,
    created_by VARCHAR(160),
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_analyses_period_id ON bank_recon_ai_analyses(period_id);
CREATE TABLE IF NOT EXISTS bank_recon_ai_suggestions (
    id SERIAL PRIMARY KEY,
    analysis_id INTEGER NOT NULL REFERENCES bank_recon_ai_analyses(id),
    period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
    bank_transaction_id INTEGER NOT NULL REFERENCES bank_recon_transactions(id),
    book_transaction_id INTEGER NOT NULL REFERENCES bank_recon_transactions(id),
    confidence NUMERIC(5,2) NOT NULL DEFAULT 0,
    source VARCHAR(30) NOT NULL DEFAULT 'Internal',
    classification VARCHAR(40) NOT NULL DEFAULT 'Review',
    rationale TEXT,
    status VARCHAR(30) NOT NULL DEFAULT 'Pending Review',
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    decided_at TIMESTAMP,
    decided_by VARCHAR(160)
);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_suggestions_analysis_id ON bank_recon_ai_suggestions(analysis_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_suggestions_period_id ON bank_recon_ai_suggestions(period_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_suggestions_bank_transaction_id ON bank_recon_ai_suggestions(bank_transaction_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_suggestions_book_transaction_id ON bank_recon_ai_suggestions(book_transaction_id);
CREATE INDEX IF NOT EXISTS ix_bank_recon_ai_suggestions_status ON bank_recon_ai_suggestions(status);
