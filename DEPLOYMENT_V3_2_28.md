# VISIONARIES SMART KIKOBA V3.2.28 — Selected M-Koba Balance Basis

## M-Koba formula
The formula-based balance is calculated strictly as:

`SHARE + SOCIAL - outstanding loan principal + collected loan interest`

Example: 8,448,000 + 2,451,000 - 7,736,666 + 1,010,000 = TZS 4,172,334.

## Persistent dashboard control
Administrators and Chairmen can choose one ongoing dashboard balance basis on the M-Koba Cash Inflows & Outflows page:

- **Cash Balance:** the dashboard follows the consolidated cash ledger closing balance. Subsequent posted cash IN increases it and posted cash OUT decreases it.
- **M-Koba Formula:** the dashboard follows the formula above. Subsequent posted shares, social contributions, loan principal movements and collected interest update it through their source transactions.

The selected basis is stored in the `Setting` table under `mkoba_balance_basis`; existing installations default to `mkoba` (formula-based) when no setting exists.

Selecting a basis does not edit member contributions, loan repayment records, outstanding principal, or collected interest. Under M-Koba Formula, the cash ledger receives a transparent alignment movement when needed so its opening position agrees with the selected formula balance. Under Cash Balance, the dashboard displays the actual consolidated cash-ledger balance without adding an artificial formula adjustment.

## Deployment
1. Back up the Render PostgreSQL database.
2. Deploy the ZIP using the existing Render start/build configuration.
3. Sign in as Administrator or Chairman.
4. Open M-Koba Cash Inflows & Outflows.
5. Review both balances and select the ongoing controlling basis.
6. Return to the dashboard and confirm its M-Koba balance label and amount match the selected basis.
7. Post a small test cash IN/OUT or test contribution in a controlled environment and confirm the selected balance updates as expected.

No destructive data migration is required. The selected basis is stored using the existing `Setting` table.
