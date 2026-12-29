# CETTP V3.12.61 – Manual Invoice EFD QR Generation

## Changes
- Manual invoice processing now generates a processed DOCX rendition containing the TRA verification URL as a QR code, together with the verification code and receipt time.
- The generated file is named using the original filename plus `_processed` before the extension (for example, `Invoice.docx` becomes `Invoice_processed.docx`).
- The original uploaded attachment remains unchanged in `original_file_data`; the generated processed rendition is stored in the existing processed attachment fields.
- Existing download routing already prioritizes the processed rendition for completed requests.
- The QR generation reuses CETTP's existing `make_verification_url` and `make_qr_image` helpers.

## Compatibility
- Automatic QR insertion is supported for `.docx` manual invoice attachments.
- Legacy `.doc` files are not rewritten because python-docx cannot safely edit the binary Word 97–2003 format. Processing such a file is stopped with a clear message; the original is preserved. Convert to `.docx` and resubmit to obtain the QR-stamped processed copy.
- No database migration is required; existing processed attachment columns are reused.

## Deployment
Deploy the complete ZIP to the existing Render service. Preserve the existing PostgreSQL database and environment variables. No database reset or migration is required.
