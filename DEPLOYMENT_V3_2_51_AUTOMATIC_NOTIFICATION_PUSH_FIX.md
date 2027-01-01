# KIKOBA SMART V3.2.51 — Automatic Notification Push Fix

## What changed

- Added `POST /internal/reminder-worker` as an independently authenticated reminder-generation endpoint. It uses `KIKOBA_REMINDER_WORKER_TOKEN`, returns HTTP 503 if the token is absent, HTTP 401 for an invalid bearer token, HTTP 500 for a processing failure, and HTTP 200 only after a successful generation run (or a safe no-op because another run already holds the lock).
- Kept `POST /internal/email-worker` and `KIKOBA_EMAIL_WORKER_TOKEN` separate. The email worker continues to process queued `KikobaEmailDelivery` rows using Gmail SMTP.
- Kept `flask --app wsgi.py queue-kikoba-reminders`; it now calls the same generation service as the new HTTP endpoint and prints actual counts and exclusion reasons.
- Added a Kikoba-only `kikoba_notification_push_run` table for generation history and diagnostics. The existing `init-kikoba-notifications` startup command creates it additively. No CETTP tables are referenced or altered.
- Separated in-app notification suppression from email eligibility. An existing in-app reminder is no longer treated as proof that an email was queued or delivered. Failed or excluded email attempts can be queued again on a later generation run; queued, sending and sent messages suppress duplicate email creation for the same recipient/category/subject during the 48-hour window.
- Added process and PostgreSQL advisory locking around reminder generation to protect against concurrent cron executions.
- Corrected notification category names and exposed all requested categories in member email management and user notification preferences without rewriting existing saved preferences.
- Added generation-run metrics and exclusion reasons to Administrator → Notification Centre → Email Delivery Logs. SMTP delivery outcomes remain visible in the email delivery table.
- Preserved the existing immediate transaction-notification path and administrator manual overdue reminder action.

## Deploy to Render

1. Back up the existing PostgreSQL database.
2. Deploy the complete V3.2.51 ZIP to the existing Kikoba Smart service.
3. Set `KIKOBA_REMINDER_WORKER_TOKEN` on the **web service** to a new long, random secret. Do not reuse the email worker token.
4. Confirm `KIKOBA_EMAIL_WORKER_TOKEN` remains configured for the existing email-worker endpoint. Keep the existing Gmail values (`SMTP_HOST`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `SMTP_FROM`) and `APP_BASE_URL` unchanged.
5. Redeploy/restart the web service. Its existing `init-kikoba-notifications` startup command creates the new Kikoba-owned generation-history table if it does not already exist. No manual SQL or CETTP migration is required.
6. Confirm the web service starts successfully and inspect logs for the notification-table initialization message.

## cron-job.org jobs

### Existing email delivery job — retain it

- URL: `https://kikobasmart.onrender.com/internal/email-worker`
- Method: `POST`
- Schedule: every 5 minutes
- Header: `Authorization: Bearer <YOUR_EXISTING_KIKOBA_EMAIL_WORKER_TOKEN>`
- Body: empty

### New reminder generation job

- URL: `https://kikobasmart.onrender.com/internal/reminder-worker`
- Method: `POST`
- Schedule: daily at 06:10
- Timezone: `Africa/Dar_es_Salaam`
- Header: `Authorization: Bearer <YOUR_KIKOBA_REMINDER_WORKER_TOKEN>`
- Body: empty

Do not configure the reminder-generation command as another daily Render Cron while cron-job.org is running it. Keep the two bearer tokens different. Do not paste either token into source code, ZIP files, screenshots or logs.

## Useful manual checks

In Render Shell:

```bash
flask --app wsgi.py queue-kikoba-reminders
flask --app wsgi.py check-kikoba-email-config
flask --app wsgi.py send-kikoba-emails
```

The first command reports generation counts and reasons why recipients were excluded. The second reports only whether SMTP variables are present. The third processes the queued email outbox; it does not generate reminders.

To test the new endpoint, use a POST request with the reminder bearer token. Expected authentication behaviour:

- No configured `KIKOBA_REMINDER_WORKER_TOKEN`: HTTP 503.
- Wrong/missing Authorization header while a token is configured: HTTP 401.
- Correct token and successful processing: HTTP 200 with JSON counts.

## Understanding the counts

- `candidates_found` / `reminder_candidates_processed`: identified scheduled instalments or overdue member groups.
- `notifications_created`: new in-app notification rows.
- `emails_queued`: new `kikoba_email_delivery` rows created by this run.
- `skipped_recipients`: recipients not emailed because an address is missing/unverified/disabled or their category preference excludes the notification. The reason is retained in generation history.
- `duplicate_suppressed`: duplicate notifications or emails intentionally prevented.
- Email delivery `Sent` and `Failed` counts are reported separately by the email worker and visible in Email Delivery Logs. A generation HTTP 200 does not mean Gmail delivered an email.

## Database and financial safety

This release adds only `kikoba_notification_push_run` to the Kikoba notification infrastructure. It does not modify CETTP tables, financial records, contribution calculations, loan repayment calculations, approval workflows or existing audit/financial records. It does not drop, rename or truncate tables.

## Verification limits

Python syntax and ZIP integrity checks are run before release. This build environment does not have the Flask dependencies installed and cannot reach the package index, so full Flask integration tests, live Gmail SMTP tests, live cron calls and production database tests cannot be claimed as completed. Perform the live endpoint and SMTP checks after deployment.
