# Britam CETTP V3.8.3 – Tax & Compliance Portal

Integrated internal portal for cancellation and endorsement tracking plus VAT and WHT reconciliation workflows.

## Features
- Initiator workflow for new cancellation/endorsement cases.
- Tax Compliance workspace protected by a configurable access code (default development code: `4823`).
- Tracking of original invoices, adjustment/VAT amounts, credit notes, replacement invoices, adjustment references, TRA status and acknowledgement.
- Workflow statuses, search/filter, case detail and audit history.
- Dashboard metrics and Chart.js visualizations.
- VAT reconciliation workspace with period-based imports, source matching, exception reporting and batch controls.
- Monthly EFD Compliance Check comparing AIMS `TaxEfdCode` values with TRA `RCTVNUM` receipt codes, with month-specific batches, exception reporting, Excel export, role-authorized deletion and bounded bulk insertion for large reports.
- Administrator and Tax Compliance permanent deletion of uploaded EFD reports and online EFD invoice requests, including already processed invoices; CETTP Admin remains the only role permitted to replace a monthly AIMS/TRA batch.
- Generic reconciliation columns support VAT streams (e.g. General/Medical premiums, facultative inwards, commission receivable, fronted business, salvage and fees) and WHT streams (e.g. agents commissions and other payees) using the Source and Category fields.
- SQLite by default for development; PostgreSQL via `DATABASE_URL` in production.
- Flask-WTF CSRF protection, SQLAlchemy ORM and Flask-Migrate support.

## Local run
```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
set FLASK_APP=app.py
flask run
```
Open http://127.0.0.1:5000.

## Render deployment
1. Push this folder to a Git repository.
2. Create a Render Blueprint from `render.yaml`.
3. Set `TAX_ACCESS_CODE` in Render environment variables. For production, use a strong secret code rather than the development default.
4. Confirm the managed PostgreSQL database is attached and `DATABASE_URL` is set.
5. Deploy and test `/health`, initiation, tax access, updates and history.

## Important production controls
- The requested no-username/password design is implemented as role selection plus a tax access code. This is a lightweight access gate, not user authentication. Anyone who knows the code can enter Tax Compliance and actions are not attributable to verified individuals.
- Do not use the default code `4823` in production. Set `TAX_ACCESS_CODE` through Render environment variables.
- Set a strong random `SECRET_KEY`; keep it private.
- For stronger auditability, add individual SSO/user accounts, role-based authorization, rate limiting, security monitoring, and a documented retention policy before handling sensitive customer/policy information.
- Database migrations: `flask db init` (once), `flask db migrate -m "initial schema"`, `flask db upgrade`. The application currently calls `db.create_all()` on startup for simple first-run development; for controlled production schema evolution, remove that startup call after initializing migrations and use release/deploy migration commands.


## Corporate visual redesign (V3.6.0)
The portal now uses a corporate navy-and-blue visual identity across the workspace selector, role access screens, shared application shell, navigation, dashboards and internal page components. Forms, tables, cards, alerts, buttons, modals and responsive layouts use a consistent design system. The standalone EFD Invoice Portal palette has also been aligned. Existing authentication behavior, workflows, route permissions, database models and production configuration are retained. See `CHANGELOG_V3_6_0_CORPORATE_VISUAL_REDESIGN.md` for release scope and validation boundaries.

## Reconciliation upload template
Download the VAT or WHT CSV template from the reconciliation screen. Required columns are `period`, `source`, `book_amount`, and `tra_amount`. Optional columns are `reference`, `counterparty`, `category`, and `notes`. XLSX uploads read the first worksheet and first row as column headers. Amounts are interpreted as TZS and row variance is Books minus TRA. Uploads append data; check for duplicates before importing.

## Security and tax review
This module provides reconciliation calculations and exception visibility, not automatic confirmation of TRA records or a substitute for tax review. Restrict access, protect the access code and secret key, back up the database, and verify source data before making filings.


## Premium Register Cancellation & Endorsement Tracker (added to the V1.1 base)

Tax Compliance users can open **Register Cancellations** from the sidebar and upload an AIMS Premium Register in standard, unprotected `.xlsx` or `.csv` format. The importer searches for the `POLICY NO` and `GROSS PREMIUM` headings, then groups positive and negative signed premiums by policy number. Negative rows are classified as: exact positive amount match, different positive amount on the same policy (review as a potential endorsement), or pure cancellation where no positive row exists for that policy.

Each detected negative transaction is retained in the tracker. Tax Compliance should record the reason, TRA status and TRA reference. The **Auto-fill matched figures / Import to CETTP** action creates linked records in the existing case workflow; selected rows are imported when checkboxes are selected, otherwise all unimported rows are imported. The Excel export includes the cancellation reason, classification, TRA status/reference and CETTP case reference.

**Important:** pairing is a suggested control based on policy number and premium amount; verify it against source documents before submitting a cancellation or endorsement to TRA. The uploaded Premium Register previously provided could not be opened by standard XLSX tools (it may be encrypted or not a standard XLSX). Save an accessible unprotected workbook or CSV export for importing. This enhancement does not change the V1.1 database configuration or add PostgreSQL persistence changes.


## Monthly Premium Register tracking (V1.1 enhancement)

In Tax Compliance, open **Premium Register Cancellations & Endorsements**. Select the reconciliation month and upload that month's AIMS Premium Register. Every upload is retained as a separate batch with a monthly history. Filter the register by month, export that month to Excel, or export all tracked months. The Excel report includes reporting month, matching classification, cancellation/endorsement reason, TRA status/reference and CETTP case reference. Re-uploading a month does not overwrite earlier batches.

See `CHANGELOG_V1_1_MONTHLY_REGISTER.md` for the enhancement notes. This release is based on the V1.1 enhancement package and does not intentionally add the V1.2 persistence changes.

### Duplicate prevention for cancellations and endorsements
The cancellation/endorsement workflow checks for repeated actions across initiator-created cases and Premium Register imports. It normalizes policy numbers and compares action type, date, document/invoice number and absolute adjustment amount. Exact duplicates are blocked or skipped with an alert. Where the policy already has related activity but the date/document/amount differs, the system raises a review warning rather than blocking it, because a policy may legitimately have more than one endorsement.

### Case and monthly tracking administration
- Tax Compliance can delete an individual case from the Case Register; linked Premium Register tracker rows are deleted with it. Deletion is permanent and requires confirmation.
- Tax Compliance can delete an individual Premium Register tracking row or delete a selected monthly upload batch from the monthly upload history.
- Deleting a batch removes its tracker rows and the CETTP cases that were created by that register import. Cases originally raised by an Initiator are preserved; their tracker links are removed with the batch.
- The Case Register provides an Excel export. Current search, workflow status, and request type filters are applied to the export.
- Destructive actions use POST requests protected by Flask-WTF CSRF.


## Centralized Gmail SMTP email service (V3.11.7)

All outbound CETTP email is routed through one central Gmail SMTP delivery function. It is used for cancellation/endorsement case notifications, Investment WHT maturity and certificate reminders, user access emails, and the email configuration test. The **Email Settings & Logs** workspace shows the active non-secret SMTP settings, sends a test message, and displays the latest 100 delivery attempts.

Configure these variables in the existing Render service environment:

| Variable | Purpose |
|---|---|
| `SMTP_HOST` | `smtp.gmail.com`. The application also ignores a legacy Yahoo host value and falls back to Gmail. |
| `SMTP_PORT` | `587` using STARTTLS (or `465` for implicit TLS). |
| `SMTP_USERNAME` | The Gmail address used to send CETTP notifications. |
| `SMTP_PASSWORD` | Google App Password for that Gmail account. Store only as a Render secret; never commit it. Spaces copied from Google's grouped display are automatically removed. |
| `SMTP_FROM` | The same Gmail sender address; may be omitted, in which case `SMTP_USERNAME` is used. |
| `SMTP_TIMEOUT` | Optional connection timeout in seconds; default 15, allowed range 5–60. |
| `CETTP_TAX_COMPLIANCE_EMAIL` | Approved recipient(s), comma/semicolon separated. |
| `CETTP_INVESTMENT_WHT_EMAIL` | Optional Investment WHT recipient override; falls back to `CETTP_TAX_COMPLIANCE_EMAIL`. |
| `CETTP_EMAIL_TEST_TO` | Optional default test recipient. |
| `CETTP_BASE_URL` | Public CETTP base URL used in case notification links. |

**Google setup:** Enable 2-Step Verification on the Gmail account, generate an App Password for CETTP, and use that App Password as `SMTP_PASSWORD`. Do not use the normal Gmail account password. In Render, replace the old Yahoo values for `SMTP_HOST`, `SMTP_USERNAME`, `SMTP_PASSWORD`, and `SMTP_FROM` with the Gmail values. Set `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=587`, `SMTP_USERNAME` to the Gmail address, `SMTP_PASSWORD` to its App Password, and `SMTP_FROM` to the same Gmail address (or omit it). The application rejects a Yahoo username and ignores legacy Yahoo host/from values so the old Yahoo sender is not used.

Use STARTTLS on port 587. No email password is embedded in the source. Delivery attempts are recorded in the central email log; email failure does not roll back case submission or other CETTP work. Render Free networking may still prevent outbound SMTP connections; the application cannot override hosting-provider network restrictions.

Open **Email Settings & Logs** from the Tax Compliance sidebar to test delivery and inspect outcomes. Existing database tables and production records are preserved; no database migration is required for this SMTP provider change.

## In-app Tax Compliance notifications (no email required)

New cancellation and endorsement requests now create an in-portal notification after the case is saved. Tax Compliance can view alerts from the bell icon or the **Notifications** sidebar link after logging in. Each alert shows the case reference, request type, policy, customer, initiator, and submission timestamp. The notification list distinguishes **Unread** from **Read** items; opening a notification records it as read for the current Tax Compliance actor, and **Mark all as read** is also available. The unread badge updates on page loads.

These notifications work without configuring Microsoft 365 or any email address. Email delivery remains optional and separate. The notification and per-actor read receipt records are created in the same application database as the other CETTP records. For a deployed database, ensure the app's startup `db.create_all()` can create the two new tables (`in_app_notification` and `in_app_notification_read`); for stricter production change control, create them through the project's migration process before deploying.


## Integrated EFD-to-Invoice Portal

The home page now offers three entry options: Initiator Workspace, Tax Compliance Workspace, and EFD-to-Invoice Portal. The EFD utility is mounted under `/efd-invoice/` and does not replace CETTP case workflows. It processes Word `.docx` invoice templates, adds TRA verification details and a QR code, and records processing history in a separate SQLite database.

Set `EFD_PORTAL_DATA_DIR` to a persistent writable directory if EFD processing history must survive redeployments. Without a persistent disk or external database, SQLite history stored on an ephemeral host filesystem can be lost. This EFD utility currently has no separate login, so restrict access using the organisation's approved access controls before exposing it outside the intended internal users.


## Tax Compliance Calendar & Monitoring (V2.4)
The portal now includes a Tax Compliance Calendar for manually maintained filing and payment obligations. Tax Compliance can create/edit obligations, assign owners, track due dates/statuses, attach evidence, view audit history, and export the register to CSV. Dates are deliberately not hard-coded: validate each deadline against current TRA requirements. Background email/push reminders and automatic recurring-period generation are not part of this release. The three new calendar tables are created by the existing `db.create_all()` startup call; back up the production database before deployment.

## Tax Compliance Calendar V2.5
See `CHANGELOG_V2_5_COMPLIANCE_CALENDAR_WORKSPACE_RECURRING_MANUAL.md` for the workspace integration, recurring deadline schedule and manual one-time deadline improvements.

## V2.6 calendar display update

The Tax Compliance Calendar now opens on the current month and shows only obligations due in that month. Use Previous month / Next month to review other periods. Dashboard counters are scoped to the selected month. Monthly VAT obligations are separated into TRA VAT Return and ZRA VAT Return, both configured for the 20th. Existing recurring generic VAT rows are re-labelled as TRA VAT during schedule generation to avoid duplication. No schema migration is required.

---


## CETTP V3.0.0 – VAT Control Account

The Tax Compliance Workspace now includes a VAT Control Account for ERP ledgers 330101 (Output VAT) and 330107 (VAT Recoverable). Upload one ERP `.xlsx` workbook containing both account worksheets. The module reads monthly report periods, opening balances and transaction details, suggests VAT classifications, records manual adjustments/imported-service VAT/import VAT/payments, captures TRA VAT return figures and exports the final account to Excel.

See `README_V3_0_0_VAT_CONTROL_ACCOUNT.md` for user instructions and `CHANGELOG_V3_0_0_VAT_CONTROL_ACCOUNT.md` for controls, sign convention, data retention and deployment details.

## Investment WHT Credits (V3.1.0)

The Tax Compliance Workspace includes an Investment WHT Credits register for bank deposits and other investments. It supports individual registration, Excel batch upload, actual-days/365 expected interest calculations with a bank-confirmed override, 10% expected WHT, maturity-based outstanding WHT receivable, actual WHT reconciliation, TRA certificate attachments, and scheduled email reminders. See `README_INVESTMENT_WHT_CREDITS.md` and `CHANGELOG_V3_1_0_INVESTMENT_WHT_CREDITS.md` for user instructions and reminder deployment configuration.


## V3.8.3 – EFD report deletion and large-upload reliability
- Administrator and Tax Compliance can delete an existing AIMS/TRA monthly batch and its associated rows. If the current batch is deleted, the latest remaining historical version is restored as current.
- CETTP Admin-only replacement permission is retained; Tax Compliance receives delete permission but not replace permission.
- EFD uploads accept files up to 35 MB (within the app's 40 MB request cap) and insert rows in bounded 250-row chunks inside one transaction. A failed chunk rolls back the entire upload.
- Online EFD invoice requests can be permanently deleted by Administrator and Tax Compliance from both the request detail and workplace list, including original/processed files, digital invoice data, request audit rows and related request email-log rows.
- EFD Invoice Portal processing-history records can be deleted by Administrator and Tax Compliance. This removes the history entry only; the standalone portal does not persist the downloaded DOCX output.
- No notification models, routes, templates, tables or notification behavior were intentionally changed.
- See `CHANGELOG_V3_8_3_EFD_DELETE_AND_LARGE_UPLOAD_FIX.md` and `TEST_RESULTS_V3_8_3.md`.


## V3.9.0 — Unified Login and Bank Reconciliation

- One public sign-in route (`/login`) authenticates registered CETTP users. Initiators route to `/initiator`; Tax Compliance and Administrators route to `/dashboard`. Administrator sessions retain the existing tax workspace role plus the administrator flag to preserve legacy module authorization.
- `/` and logout now lead to the common login route; legacy `/enter/tax` and `/enter/initiator` routes remain compatibility redirects.
- Bank Reconciliation is available to Tax Compliance and Administrator accounts at `/bank-reconciliation`.
- Eight standard bank/collection accounts are seeded additively when the new account table is empty. Administrator account additions use unique internal account codes, so the four 007008 collection channels remain distinct.
- Imports support `.xlsx` and `.csv` with standard-header detection for bank, GL and cashbook rows. Imports are period-specific and stored in new `bank_recon_*` tables.
- Existing production tables and records are not dropped or truncated. New tables are created with SQLAlchemy `checkfirst` startup schema handling.
- See `README_V3_9_0_DEPLOYMENT.md` and `migrations/V3_9_0_bank_reconciliation_additive.sql`.

## V3.12.51 – Tax Compliance Credit Note Generator

The Tax Compliance workspace now includes a Credit Notes register. It uses the retained `templates/credit_note_template.docx` master, fills the yellow-highlighted fields from the form, generates a downloadable Word document, and retains both the document and structured record in PostgreSQL. The register supports searching, downloading prior credit notes, and capturing/updating the cancelled EFD verification code against each record. Credit note generation and EFD-code changes are recorded in `tax_credit_note_audit`.

The two new tables are additive (`tax_credit_notes` and `tax_credit_note_audit`). Existing production tables and records are not reset or modified. The application startup `db.create_all()` creates missing tables only; an idempotent PostgreSQL SQL script is also included under `migrations/` for controlled manual migration workflows.


## V3.12.54 – Gmail SMTP and scheduled notification recovery

All CETTP email continues to use the central Gmail SMTP service (`smtp.gmail.com`, port `587`, STARTTLS). The sender address and Google App Password are supplied only through Render environment variables; no credentials are embedded in source code. `SMTP_USERNAME` and `SMTP_FROM` must be the current Gmail account used by CETTP, and `SMTP_PASSWORD` must be that account's Google App Password (not its normal sign-in password).

### Required Render environment variables

Set these on the existing CETTP web service and on the new Cron Job service: `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=587`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `SMTP_FROM`, `SMTP_STARTTLS=true`, `CETTP_TAX_COMPLIANCE_EMAIL`, and `INVESTMENT_WHT_CRON_TOKEN`. `CETTP_INVESTMENT_WHT_EMAIL` is optional and falls back to `CETTP_TAX_COMPLIANCE_EMAIL`. Keep the existing production `DATABASE_URL` and `SECRET_KEY`; do not replace or reset the database. The cron job must use the exact same `DATABASE_URL` as the CETTP web service.

### Enable daily reminders

Create a Render **Cron Job** using the same repository/branch and Python build environment as the web service. Set the command to `python run_scheduled_notifications.py` and schedule it once daily at `0 3 * * *` UTC (06:00 Africa/Dar_es_Salaam). Copy the required Gmail, database, recipient and cron-token environment variables from the existing web service. The runner sends Tax Compliance Calendar reminders for obligations due within five days and invokes the secured Investment WHT reminder process for maturity and TRA WHT certificate follow-ups.

Calendar reminder recipients are no longer hardcoded: they come from `CETTP_TAX_COMPLIANCE_EMAIL`. Reminder dates use `Africa/Dar_es_Salaam`. Failed email attempts are not marked as sent and can be retried by the next scheduled run; successfully sent reminders are de-duplicated. Investment WHT reminders use `CETTP_INVESTMENT_WHT_EMAIL` when set, otherwise the central Tax Compliance recipient list.

### Verification

After deploying, use **Email Settings & Logs** in CETTP to send a test email to an approved mailbox. Then inspect Render Cron Job logs after its first run. Confirm the log reports calendar and Investment WHT results, and check the central email log for delivery success/failure. SMTP acceptance means Gmail accepted the message for delivery; it does not guarantee that the recipient's mailbox did not quarantine it. Do not publish the App Password or cron token in tickets, screenshots or source control.


## Release V3.12.61
See `RELEASE_NOTES_V3_12_61.md` for manual invoice EFD QR generation and processed filename behaviour.
