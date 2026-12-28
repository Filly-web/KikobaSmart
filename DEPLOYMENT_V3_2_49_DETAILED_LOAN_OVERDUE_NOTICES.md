# KIKOBA SMART V3.2.50 – Detailed Loan Overdue Notifications

## Changes
- Loan overdue reminders are sent on the first daily run after an instalment becomes overdue, then no more frequently than once every 48 hours while a balance remains.
- Each member receives one consolidated notice covering all of their currently overdue instalments.
- The notice lists loan reference, instalment number, due date, days overdue, principal due/paid/outstanding, interest due/paid/outstanding, and totals.
- In-app notices preserve line breaks and use a blue/teal/green panel with an amber action indicator.
- Email notices include a branded HTML layout and a plain-text alternative.
- Fully paid instalments are excluded; reminders stop when no overdue balance remains.

## Deployment
Replace the application with this ZIP and retain the existing daily `queue-kikoba-reminders` scheduled command. It checks daily and applies the 48-hour repeat interval automatically. No new database columns or migrations are required.


## Administrator manual re-push of overdue loan reminders

The Overdue Management page now includes an Administrator-only **Re-push loan overdue reminders** action. With no member filter selected, it re-issues the detailed overdue loan statement to all members who currently have unpaid overdue loan instalments. With a member selected, it re-issues only that member's statement. The action creates an in-app notification and queues/sends the detailed email using the configured verified notification recipient. It bypasses the normal 48-hour automated reminder interval but does not change loan balances, instalment records, payment history, or the automatic reminder schedule. A confirmation prompt is shown before submission.
