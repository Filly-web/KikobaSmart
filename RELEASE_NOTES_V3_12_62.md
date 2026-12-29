# CETTP V3.12.62 – Manual EFD Invoice QR and Processed Delivery Fix

## Manual invoice processing
- Corrected the manual `Process and Return to Initiator` workflow to generate a processed DOCX directly from the original invoice bytes retained in CETTP.
- Reuses CETTP's existing `make_verification_url` and `make_qr_image` utilities. The URL format is `https://verify.tra.go.tz/{verification_code}_{receipt_time_without_colons}`.
- Appends a TRA verification section to the original DOCX containing the verification code, receipt time, full verification URL, and a 2-inch embedded QR image. Existing invoice pages/content are retained.
- Saves the exact generated document in the existing `processed_file_data` and `processed_filename` database fields. The filename receives `_processed` before the extension without repeating the suffix.
- The original upload remains separately stored and available through the original-invoice route.
- The processed download endpoint no longer falls back to serving an original upload under a processed-invoice label.

## Email and retention
- Completion email continues to use the existing `_central_send_email` framework and attaches the saved processed document.
- Completion email body includes the TRA code, receipt time, verification URL, and request reference.
- SMTP failure does not undo or delete the saved processed invoice; the existing failure flash and notification logging remain in place.
- Initiator request list/detail views expose receipt details, TRA verification URL, and processed download.

## Format support
- Automatic embedding is supported for `.docx` files using `python-docx`.
- Legacy `.doc` is not safely editable by `python-docx`. Processing is stopped with a clear error and the original is preserved; no unprocessed file is represented as a completed processed invoice. Convert the source to `.docx` and resubmit.
- No database migration is required. Existing processed-file columns are reused.

## Validation performed
- Python compilation checks passed for `app.py` and `efd_portal.py`.
- ZIP integrity check passed.
- Source-level workflow checks confirm the manual branch generates and persists the processed DOCX before status completion and email dispatch.
- Full Flask route/database/SMTP integration tests could not be executed in this build environment because Flask and the application's runtime dependencies are not installed. Production email delivery and live PostgreSQL behavior must be confirmed after deployment.


## Compatibility update – previously submitted manual invoices

- Existing unprocessed manual EFD requests are eligible for the same V3.12.62 processing flow, including requests carrying legacy status labels (provided the original uploaded invoice is retained and the request is not Draft, Completed, Rejected, Cancelled, or Deleted).
- Tax Compliance can open the existing request, start review, enter the TRA verification code/date/receipt time, and process it without asking the Initiator to submit the invoice again.
- The existing request reference, requester details, original invoice bytes, and submission history are preserved. The processed DOCX is generated and retained using the same QR, email, and download workflow.
- No database migration or bulk status rewrite is required.
