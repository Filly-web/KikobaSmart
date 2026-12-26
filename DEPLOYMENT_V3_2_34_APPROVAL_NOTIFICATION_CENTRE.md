# Kikoba Smart V3.2.34 — Contribution Approval & Notification Centre

## Contribution posting rules

| Posting account | Result |
|---|---|
| Administrator | Posts immediately |
| Chairman | Posts immediately |
| Secretary | Pending Chairman approval |
| Treasurer | Pending Chairman approval |
| Accountant | Pending Chairman approval |
| Member | Cannot post contributions |

A pending submission is stored only in `kikoba_pending_contribution`. It does not create a `Transaction`, a contribution-week allocation, or affect balances, paid totals, reports, or receipts. Chairman approval creates the financial transaction and week allocations. Rejection leaves the financial ledger unchanged. Secretary, Treasurer, and Accountant monthly batch uploads are blocked to prevent bypassing the approval workflow; those users should use the individual contribution form.

## Notification functionality

- Personal in-app notification centre with unread count and mark-as-read.
- Chairman notification and approval queue for pending contributions.
- Contribution confirmation after posting/approval.
- Loan repayment receipt notification after repayment is committed.
- Member announcements from the existing Messages screen, to all active members or one selected member.
- Daily reminder command for upcoming loan instalments (3 days, 1 day and due date), overdue loans and overdue SHARE/SOCIAL obligations.
- Monthly member statement notifications and consolidated group-report notifications on the first day of the month.
- Email outbox with queued/sent/failed status, attempts, error text and manual retry.
- Administrator email-template management.
- Member email addresses remain editable in Member Management.
- Statement/report links require an authenticated Kikoba portal session; members are scoped to their own statements.

Email messages are queued first. Actual delivery requires SMTP environment variables. Custom email templates are stored and editable; event messages currently use the built-in system wording rather than automatically rendering custom placeholders.

## New database tables (Kikoba-owned only)

- `kikoba_pending_contribution`
- `kikoba_notification`
- `kikoba_email_delivery`
- `kikoba_email_template`

These tables use no foreign-key constraints to existing tables and have no impact on CETTP-owned tables. The startup command runs `init-kikoba-notifications`, which creates/verifies only these four tables using `checkfirst=True`. It does not run a general schema migration or alter existing tables/records.

## Render setup

1. Take and verify a PostgreSQL backup before deployment. Keep the current deployment/source available for rollback.
2. Deploy this source ZIP to the existing Kikoba Smart Render service. The start command is scoped to `init-kikoba-notifications` followed by Gunicorn.
3. Configure these environment variables to enable email:
   - `SMTP_HOST`
   - `SMTP_PORT` (normally `587`)
   - `SMTP_USERNAME`
   - `SMTP_PASSWORD`
   - `SMTP_FROM` (verified sender address)
   - `APP_BASE_URL` (public HTTPS base URL of the Kikoba Smart app, without a trailing slash)
4. Create a Render Cron Job using the same repository, branch, build environment and database/environment variables. Run `flask --app wsgi.py queue-kikoba-reminders` once daily.
5. Create a second Render Cron Job to run `flask --app wsgi.py send-kikoba-emails` regularly (for example every 5 minutes). Without these jobs, email remains queued and reminders are not generated automatically.
6. Test with one Secretary/Treasurer/Accountant contribution: confirm it is pending, approve it as Chairman, and verify that only then does it appear in contribution reports and balances. Also test rejection, Admin/Chairman immediate posting, member notifications, announcements and email delivery logs.

Do not run destructive reset or repair operations as part of this deployment. No CETTP table or record is to be changed.
