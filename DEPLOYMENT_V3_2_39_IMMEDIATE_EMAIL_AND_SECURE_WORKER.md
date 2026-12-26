# Kikoba Smart V3.2.39 — Immediate event email + secure queued worker

## Behaviour

- Event-triggered contribution confirmations, contribution approval/rejection notices, loan repayment receipts and member announcements are written to the existing Kikoba email outbox in the same database transaction as their in-app notification/business event.
- After the business transaction commits, the web request immediately attempts SMTP delivery. These emails do not wait for cron-job.org.
- If SMTP is temporarily unavailable before delivery starts, the outbox record remains `Queued` for the worker. If SMTP rejects the message, the record becomes `Failed` and the error is recorded for administrator review/retry.
- Scheduled loan reminders, overdue reminders and monthly statements remain queued for the scheduled worker.
- A conditional status update claims each queued email (`Queued` → `Sending`) before SMTP submission so concurrent worker invocations cannot claim the same row.
- The existing `send-kikoba-emails` CLI command and the new HTTP endpoint use the same queue-processing function.

## Render web service environment

Keep existing `DATABASE_URL`, `SECRET_KEY`, `SMTP_HOST`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `SMTP_FROM`, and `APP_BASE_URL` unchanged. Add:

`KIKOBA_EMAIL_WORKER_TOKEN` = a long, random secret value. Store it as a secret in Render; do not commit it to source control or share it.

## cron-job.org configuration

- Title: `Kikoba Smart Email Worker`
- URL: `https://smartkikoba.onrender.com/internal/email-worker`
- Schedule: every 5 minutes
- Request method: `POST`
- Advanced → Headers: `Authorization: Bearer YOUR_KIKOBA_EMAIL_WORKER_TOKEN`
- No request body is required.

Do not use a browser GET request to test this route. GET is intentionally unsupported; test with POST and the Authorization header. An unauthenticated POST should return 401; if the token environment variable is missing, it returns 503. A successful run returns JSON with `sent`, `failed`, and `skipped` counts.

## Deployment steps

1. Back up the existing PostgreSQL database.
2. Deploy this source to the existing Kikoba Smart Render web service; keep its existing database URL and service.
3. Add `KIKOBA_EMAIL_WORKER_TOKEN` to the web service environment and restart/redeploy.
4. Confirm the endpoint is present in the deployed source and responds to authenticated POST.
5. Configure cron-job.org with POST and the Authorization header above.
6. Check Notification Centre → Email Delivery Logs after an immediate event and after a cron run.

No database migration or new table is required for this release. The endpoint only reads and updates the existing Kikoba `kikoba_email_delivery` rows. Do not run database reset commands. No CETTP tables or financial records are modified.

## Validation

Run `python -m py_compile app.py` and `pytest -q`. SMTP and live Render/PostgreSQL endpoint tests must be performed in the deployed environment with the secret configured; source-level tests do not claim real inbox delivery.
