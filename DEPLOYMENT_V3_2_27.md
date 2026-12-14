# VISIONARIES SMART KIKOBA V3.2.27 — Dual Balance Alignment

## New feature
The M-Koba Cash Inflows & Outflows page now offers two explicit balance-control methods for Administrator and Chairman roles:

1. **Use verified cash balance (cash-led):** the verified cash ledger balance is authoritative. The system records a separately disclosed `MkobaBalanceAdjustment` so the calculated M-Koba position aligns to cash. This does not change loans, repayments, shares, or social contributions.
2. **Use calculated M-Koba balance (M-Koba-led):** the calculated M-Koba position is authoritative. The system posts a separately disclosed `CashMovement` adjustment so the cash ledger aligns to M-Koba.

Both methods require a reason/reference and administrator confirmation. If the balances already agree, no adjustment is posted. The selected method changes only the non-underlying alignment ledger; it does not rewrite source transactions.

## Database
The new `mkoba_balance_adjustment` table is created by the application's existing `db.create_all()` startup schema check. For production, take a database backup before deployment and confirm the table is present after startup.

## Deployment checks
- Confirm the M-Koba Cash Inflows & Outflows page shows both control options.
- Test each option on a staging copy or with a small known variance.
- Confirm the selected target equals the resulting counterpart balance.
- Confirm no loan, repayment, share, or social contribution transaction changed.
- Confirm adjustment reason and direction are visible in the database/reporting records.

Python syntax compilation passed. Full pytest collection was not completed in the build environment because the test runner could not resolve the project `app` module during collection.
