# Kikoba Smart V3.2.50 — Gmail SMTP notification update

## Scope
This release standardizes outbound notification email delivery on Gmail SMTP. Existing in-app notifications, email templates, recipient preferences, delivery queue, retry behaviour, immediate email delivery and the five-minute email worker remain in place.

## Render environment variables
Set the following values on BOTH the Kikoba Smart web service and email-worker Cron service:

- `SMTP_HOST=smtp.gmail.com`
- `SMTP_PORT=587`
- `SMTP_USERNAME=<YOUR_GMAIL_ADDRESS>`
- `SMTP_PASSWORD=<GOOGLE_APP_PASSWORD>`
- `SMTP_FROM=<YOUR_GMAIL_ADDRESS>`
- `APP_BASE_URL=https://<your-kikoba-render-domain>`

Use a Google-generated App Password, not the normal Gmail password. Enable 2-Step Verification on the Google account first. Generate an App Password from Google Account security settings if the option is available. Enter the 16-character password in Render without spaces. Never put the password in source code, ZIP files, chat messages or committed configuration.

Port 587 uses STARTTLS. The sender address should normally match `SMTP_USERNAME`. The application also retains support for port 465 with implicit TLS if deliberately configured, but the recommended Gmail setup is port 587 with STARTTLS.

## Deployment and testing
1. Back up the existing PostgreSQL database as a precaution.
2. Deploy this ZIP to the existing Kikoba Smart Render service.
3. Update `SMTP_HOST`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD` and `SMTP_FROM` on the web service.
4. Set the same SMTP values on the email-worker Cron service.
5. Keep `KIKOBA_EMAIL_WORKER_TOKEN`, `DATABASE_URL`, `SECRET_KEY` and `APP_BASE_URL` unchanged unless separately required.
6. Restart/redeploy both services so the new environment values are loaded.
7. In Render Shell, run `flask --app wsgi.py check-kikoba-email-config`.
8. Then run `flask --app wsgi.py test-kikoba-email` and confirm receipt of the test email.
9. Check Notification Centre → Email Delivery Logs and retry failed deliveries after correcting any SMTP issue.
10. Confirm the five-minute email worker continues to run and process queued reminders/statements.

## Important
- Environment-variable presence does not prove SMTP authentication or inbox delivery; the test command is required.
- Google account or Google Workspace policies may block App Passwords or SMTP access. If App Passwords are unavailable, use an approved Google Workspace SMTP relay or another supported authenticated mail provider rather than using the normal account password.
- In-app notifications are stored independently and continue to work even if email delivery fails.
- No database schema migration is required for this SMTP-provider update.
- No financial calculations, loan records, contribution records, approvals, CETTP tables or shared database records are intentionally changed.

## Cron worker
Keep the existing POST worker configuration:
- URL: `https://<your-kikoba-render-domain>/internal/email-worker`
- Method: `POST`
- Header: `Authorization: Bearer <KIKOBA_EMAIL_WORKER_TOKEN>`
- Schedule: every 5 minutes
- Request body: empty

Do not change or expose the worker token as part of the SMTP update.
