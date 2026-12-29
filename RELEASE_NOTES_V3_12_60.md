# CETTP V3.12.60 – Manual Invoice Workflow Database Compatibility Fix

## Issue addressed
Some existing Render PostgreSQL databases did not contain `efd_invoice_requests.verified_at`, although the V3.12.59 application model selected that column. This caused `/initiator` and other EFD request queries to fail with `psycopg.errors.UndefinedColumn`.

## Fix
- Added an idempotent startup schema check that adds `verified_at TIMESTAMP NULL` when the EFD invoice request table exists and the column is missing.
- The check runs after `db.create_all()` and before normal request queries.
- Added a standalone SQL migration for operators who prefer to apply the database change manually.
- No existing records, attachments, columns, or tables are deleted or overwritten.
- Manual invoice workflow behaviour from V3.12.59 is otherwise unchanged.

## Deployment
1. Back up the existing production database.
2. Deploy this complete ZIP to the existing Render service, preserving the current environment variables, database URL, build command and start command.
3. On startup, CETTP checks for `efd_invoice_requests.verified_at` and adds it if absent. Alternatively, run `migrations/V3_12_60_efd_request_verified_at.sql` once against the same production PostgreSQL database before deploying. The SQL is safe to run more than once.
4. Confirm the Render deploy logs show a successful startup. If the column was missing, the logs will include `Applied additive schema repair: efd_invoice_requests.verified_at added`.
5. Test `/initiator`, open an existing manual invoice request, and verify that historical requests and attachments remain accessible.

## Validation
- Python syntax compilation: see deployment validation results accompanying this release.
- Database migration is additive and idempotent. Live Render/PostgreSQL integration testing cannot be performed from this build environment.
