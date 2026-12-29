# CETTP V3.12.59 – Manual Invoice Request Workflow

## Changes
- Manual invoice processing now retains and returns the Initiator's original uploaded Word invoice. Tax Compliance no longer uploads a second processed file.
- Tax Compliance can open/download the original invoice and process the request using the TRA verification code and receipt time only.
- Manual invoice processing stores the verification timestamp and returns the request using the existing `Completed` status convention.
- Initiator notification uses the existing CETTP central email/notification mechanism and directs the Initiator to My EFD Requests.
- Initiator request listing now displays invoice description, verification code, verification date/time and the available invoice action.
- Request detail displays invoice description and verification information.
- Added a duplicate-warning check for manual requests based on normalized customer name and invoice description. Matching requests show their reference, submission date and status; the Initiator can choose to continue. Rejected, cancelled, deleted and draft requests are excluded. Digital invoice requests are excluded.
- Existing digital invoice generation and processed-document handling are retained.

## Database
Run `migrations/V3_12_59_efd_request_verified_at.sql` against the existing production database before deploying the application. The change is additive and does not alter or delete existing data.

## Deployment
1. Back up the production database and current deployment ZIP.
2. Apply the additive SQL migration to the existing database.
3. Deploy the complete ZIP to the existing Render service using the current build/start commands and environment variables.
4. Confirm the deployed `VERSION` reports `3.12.59`.
5. Test manual request submission, duplicate warning, Tax Compliance processing, Initiator download and existing digital invoice processing.

## Notes
- The returned manual invoice is the exact original uploaded file. CETTP does not add an EFD QR code or rewrite the Word document; Tax Compliance must ensure the uploaded original is the document intended to be returned.
- Duplicate matching is an exact normalized customer + description comparison (case-insensitive and whitespace-collapsed), not semantic/fuzzy matching.
