# Kikoba Smart V3.2.37 — dashboard views and Yahoo email diagnostics

## Dashboard

Leaders now have separate **Group Overview** and **Individual Overview** tabs. The individual view requires selecting a member and scopes contributions, loan principal/interest, net position, weekly payments and overdue obligations to that member. The group cash-led M-Koba figure remains a group-only measure. Member logins continue to see their own dashboard.

## Yahoo SMTP configuration on Render

Set these environment variables on the Kikoba Smart Render web service:

- `SMTP_HOST=smtp.mail.yahoo.com`
- `SMTP_PORT=587`
- `SMTP_USERNAME=temporarytin2026@yahoo.com`
- `SMTP_PASSWORD=<Yahoo-generated app password>`
- `SMTP_FROM=temporarytin2026@yahoo.com`
- `APP_BASE_URL=<the public HTTPS URL of Kikoba Smart>`

Use a Yahoo **App Password**, not the normal Yahoo account password. Do not include spaces in the app password. Keep the password only in Render environment settings; do not commit it to this ZIP or source control.

Run `flask --app wsgi.py check-kikoba-email-config` to verify that required settings are present without printing secret values. The Email Delivery Logs page also shows whether SMTP settings are present and which variable names are missing. This check confirms configuration presence only; successful delivery still depends on Yahoo accepting authentication and the recipient address.

## Email worker

Configure a Render Cron Job (or equivalent scheduler) to run every five minutes:

```sh
flask --app wsgi.py send-kikoba-emails
```

In-app notifications are stored independently and may appear immediately as pushed. That status does **not** mean an email was sent. Email status becomes `Sent` only after SMTP accepts the message; failures are recorded in Email Delivery Logs with the error.

## Database isolation

This release changes application code and templates only. It introduces no database migration and does not alter CETTP tables or existing shared records. Back up the shared database before deployment as a precaution.
