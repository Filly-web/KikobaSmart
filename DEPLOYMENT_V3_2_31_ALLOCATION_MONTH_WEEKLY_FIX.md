# Kikoba Smart V3.2.31 – Allocation Month in Weekly Obligations

## Change
- Manual contribution posting now saves the selected **Allocated contribution month** in `Transaction.period_id`; payment date remains the actual cash receipt date.
- Weekly contribution status pools posted SHARE/SOCIAL receipts by allocated month, with payment-date fallback only for legacy rows without a contribution period.
- Overdue contribution assessment also groups receipts by allocated month.
- The manual receipt form clearly distinguishes Payment date from Allocated contribution month.
- Contribution reports continue to use the allocated contribution period.

## Example
A receipt paid on 28 December 2026 and allocated to January 2027 remains dated 28 December 2026 in the transaction history, but is counted in January 2027 contribution reports and weekly obligations. It is not counted in December 2026 obligations.

## Deployment
Deploy this application bundle to Render. No database schema migration is required; the existing `ContributionPeriod` relationship is used.
