# Kikoba Smart V3.2.32 – Loan Reconciliation Diagnostic Rectification

## Purpose
Fixes the reconciliation blind spot where loans were only listed if repayment allocation differences or unassigned repayment references existed. The diagnostic now lists every Loan row, including newly issued loans with no repayments.

## Changes
- Reconciliation is read-only and lists every loan.
- Compares loan principal with linked ledger disbursements.
- Compares schedule outstanding principal with net ledger outstanding principal (disbursements less principal repayments).
- Includes Posted and Reversal transaction rows, netting reversal rows negatively.
- Keeps instalment allocation comparisons and flags unassigned repayment references.
- Removes the Repair button from the reconciliation screen; this release is diagnostic only.
- No database schema changes or migrations are included.

## Safety
- No INSERT, UPDATE, DELETE, DROP, TRUNCATE, ALTER, or schema migration is performed by the new diagnostic code.
- No shared table or CETTP record is changed.
- The existing repair endpoint is retained for compatibility but is not linked from this diagnostic screen. Do not invoke it during this investigation.
- Take a database backup before deploying any application update, and deploy during a controlled window.

## Deployment
1. Back up the shared PostgreSQL database using the approved Render backup/export process.
2. Preserve the current deployed source as the rollback copy.
3. Review the diff and run the test suite in a staging environment first.
4. Deploy this application source bundle to the existing Render service. No migration command is required.
5. Open `/admin/loan-reconciliation` as Administrator. Confirm that newly issued loans and opening loans are both listed.
6. Check Rosemary Kimario's loan reference `LN-CDDCB0D522`; compare the loan principal, ledger disbursement, schedule outstanding, and ledger outstanding values.
7. Do not repair or alter any loan until its source transactions and receipt evidence have been reconciled.

## Important limitation
This code improves diagnosis; it does not itself establish which amount is correct for Rosemary, and it does not fix any existing database discrepancy. The values shown by the page must be reviewed against the loan receipt and original posted transaction history before any data correction is approved.
