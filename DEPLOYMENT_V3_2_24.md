# V3.2.24 — Loan Reconciliation & Repair

## What changed
- Added an Administrator-only Loan Reconciliation & Repair page.
- Compares each instalment's principal/interest paid values against surviving Posted loan repayment transaction rows.
- Highlights differences and posted transactions that cannot be mapped safely to an instalment.
- Adds an explicit, confirmed repair action that rebuilds schedule paid allocations from posted ledger rows.
- Updates loan Active/Closed status after repair. M-Koba calculations continue to derive from the posted transaction ledger; contribution and cash movement records are not changed.

## Deployment
1. Back up the Render PostgreSQL database.
2. Deploy this ZIP using the existing Render service settings.
3. Sign in as Administrator and open **Loan reconciliation** in Administration.
4. Review the diagnostic. Repair only the affected loan after confirming the posted transaction rows are correct.
5. If an unassigned transaction is shown, do not repair that loan until its transaction reference/description is investigated.

The diagnostic is read-only. The repair action does not delete transactions and does not modify SHARE, SOCIAL, cash movements or realised profit. It only rebuilds loan schedule paid allocations from the surviving posted repayment entries.
