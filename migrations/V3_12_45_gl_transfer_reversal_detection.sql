-- CETTP V3.12.45: additive table for auditable GL transfer/reversal candidate detections.
-- Safe to run against an existing database; does not alter or delete existing rows.
CREATE TABLE IF NOT EXISTS bank_recon_transfer_detections (
 id SERIAL PRIMARY KEY,
 period_id INTEGER NOT NULL REFERENCES bank_recon_periods(id),
 original_gl_id INTEGER NOT NULL,
 related_gl_id INTEGER NOT NULL,
 classification VARCHAR(50) NOT NULL DEFAULT 'Review',
 confidence_score INTEGER NOT NULL DEFAULT 0,
 explanation TEXT NOT NULL,
 review_status VARCHAR(30) NOT NULL DEFAULT 'Pending',
 reviewer VARCHAR(160),
 reviewer_comment TEXT,
 reviewed_at TIMESTAMP,
 created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
 CONSTRAINT uq_transfer_detection_pair UNIQUE (period_id, original_gl_id, related_gl_id)
);
CREATE INDEX IF NOT EXISTS ix_transfer_detection_period ON bank_recon_transfer_detections(period_id);
CREATE INDEX IF NOT EXISTS ix_transfer_detection_original ON bank_recon_transfer_detections(original_gl_id);
CREATE INDEX IF NOT EXISTS ix_transfer_detection_related ON bank_recon_transfer_detections(related_gl_id);
