# KIKOBA SMART V1.0 – Overdue reminder re-push correction

## Changes
- Corrected Administrator manual loan-overdue re-push so the notification is committed and the immediate email delivery routine is invoked after commit.
- The Overdue Management action now provides an explicit recipient selector: all members with overdue loan instalments or one named member.
- Manual re-push bypasses notification category preferences for this specifically requested overdue reminder, while still requiring an enabled, verified email recipient for email delivery.
- If a member-level email setting is absent, disabled or unverified, the system now checks the linked active login account for an enabled, verified email address.
- The administrator receives a result message distinguishing immediate email delivery, failed delivery, queued email, and no eligible verified recipient. Email Delivery Logs remain the place to inspect SMTP errors.
- The action creates an in-app notification and attempts immediate email delivery. It does not alter instalment balances, repayment history, or the automatic 48-hour reminder schedule.

## Deployment
Deploy the ZIP to Render using the existing deployment process. Confirm SMTP environment variables are configured, then use Overdue Management to select either all overdue members or one member and re-push the loan reminder. Check Email Delivery Logs if an email attempt fails.
