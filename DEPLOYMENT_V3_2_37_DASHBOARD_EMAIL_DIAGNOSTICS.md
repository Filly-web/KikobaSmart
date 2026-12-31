# Kikoba Smart V3.2.37 — dashboard views and Gmail email diagnostics

## Dashboard

Leaders now have separate **Group Overview** and **Individual Overview** tabs. The individual view requires selecting a member and scopes contributions, loan principal/interest, net position, weekly payments and overdue obligations to that member. The group cash-led M-Koba figure remains a group-only measure. Member logins continue to see their own dashboard.

## Gmail SMTP configuration on Render

Set these environment variables on the Kikoba Smart Render web service:

- `SMTP_HOST=smtp.gmail.com`
- `SMTP_PORT=587`
- `SMTP_USERNAME=<YOUR_GMAIL_ADDRESS>`
- `SMTP_PASSWORD=<Google-generated App Password>`
- `SMTP_FROM=<YOUR_GMAIL_ADDRESS>`
- `APP_BASE_URL=<the public HTTPS URL of Kikoba Smart>`

Use a Google-generated 16-character **App Password**, not the normal Gmail account password. Enable 2-Step Verification first. Some Google Workspace administrators may disable App Passwords. Do not include spaces in the app password. Keep the password only in Render environment settings; do not commit it to this ZIP or source control.

Run `flask --app wsgi.py check-kikoba-email-config` to verify that required settings are present without printing secret values. The Email Delivery Logs page also shows whether SMTP settings are present and which variable names are missing. This check confirms configuration presence only; successful delivery still depends on Gmail accepting authentication and the recipient address.

## Email worker

Configure a Render Cron Job (or equivalent scheduler) to run every five minutes:

```sh
flask --app wsgi.py send-kikoba-emails
```

In-app notifications are stored independently and may appear immediately as pushed. That status does **not** mean an email was sent. Email status becomes `Sent` only after SMTP accepts the message; failures are recorded in Email Delivery Logs with the error.

## Database isolation

This release changes application code and templates only. It introduces no database migration and does not alter CETTP tables or existing shared records. Back up the shared database before deployment as a precaution.
