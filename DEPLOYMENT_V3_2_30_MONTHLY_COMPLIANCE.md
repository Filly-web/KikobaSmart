# V3.2.30 – Intelligent Monthly Contribution Compliance

## Monthly minimums
- Shares: TZS 80,000 per calendar month.
- Social: TZS 20,000 per calendar month.
- Each category is assessed independently.
- Multiple posted receipts in the same month are aggregated.
- Payments may be weekly, in instalments, or in one lump sum.
- A monthly category is compliant once its own minimum is met.
- Excess remains attributable to the same month and is not carried forward to another month.
- Excess shares cannot offset social; excess social cannot offset shares.

## Overdue reporting
- Contribution overdue rows are monthly, not four separate weekly debt rows.
- A monthly shortfall becomes overdue after that month's final calendar day.
- The overdue amount is the monthly minimum less qualifying posted receipts in that same month.
- The weekly status page distributes the month's total receipts evenly across its four display weeks, so lump-sum and above-minimum payments are reflected consistently.

## Accounting safeguards
- Posted transaction amounts remain the source of truth.
- No historical receipt amount is rewritten.
- No automatic cash adjustment or M-Koba adjustment is created.
- The excess amount is not used to clear a future month.
- Loan instalment overdue calculations are unchanged.

Deploy to Render after taking a database backup. Verify a member with SHARE receipts of TZS 80,000+ and SOCIAL receipts of TZS 20,000+ in a month: that month should show no contribution arrears. Verify that the next month is still assessed independently.

## Allocation-month compliance correction

Weekly contribution status and monthly overdue-obligation calculations now use
`ContributionPeriod.period` as the authoritative month for posted SHARE/SOCIAL
receipts. The original transaction date remains the cash receipt date and is
used only for legacy transactions without a contribution period. The manual
receipt form now saves its `Contribution period` field (YYYY-MM) to
`Transaction.period_id`, rather than silently deriving the allocation month
from the payment date.
