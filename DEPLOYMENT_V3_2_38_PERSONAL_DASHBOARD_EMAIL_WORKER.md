# Kikoba Smart V3.2.38 — personal leader dashboard and reliable email worker

## Dashboard behaviour
Leaders now land on My Overview by default. The app scopes this view to the member record linked to the signed-in leader account. Leaders can still open Individual Overview and choose another member, or open Group Overview. If a leader account has no linked member record, the individual view prompts for a member selection rather than showing group totals as personal figures.

## Email delivery
This release adds a Render Cron worker that runs `flask --app wsgi.py send-kikoba-emails` every five minutes. The worker uses the same PostgreSQL database and SMTP environment settings as the web service. Ensure the Cron service is deployed and healthy.

The Email Delivery Logs page now distinguishes configured environment variables from proven SMTP authentication. Run `flask --app wsgi.py test-kikoba-email` from the Render Shell to authenticate with Gmail and submit a test message to `SMTP_FROM` (or `SMTP_USERNAME`). The command never prints the password. `check-kikoba-email-config` reports queue counts plus unverified/disabled recipient settings.

Emails are only queued for a recipient when their email setting is enabled, verified, and subscribed to the notification category. Confirm those three conditions in User Control / Email Management. Existing failed deliveries must be retried from Email Delivery Logs after the underlying issue is corrected.

Required settings: `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=587`, `SMTP_USERNAME=<YOUR_GMAIL_ADDRESS>`, `SMTP_PASSWORD` (Google-generated App Password), `SMTP_FROM=<YOUR_GMAIL_ADDRESS>`, `APP_BASE_URL` (public HTTPS app URL). Use STARTTLS on port 587. Run `flask --app wsgi.py test-kikoba-email` to authenticate with Gmail and submit a test message. Configure the same SMTP values on both the Render web service and email-worker Cron service.

## Database safety
Only application code, templates, tests, and Render service configuration are changed. No database schema migration is introduced. Notification tables remain Kikoba-prefixed; no CETTP/shared tables or records are changed. Back up the shared PostgreSQL database before deployment as a precaution.
