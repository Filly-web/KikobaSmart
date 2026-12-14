# V3.2.22 Deployment – Permanent transaction deletion

1. Back up the production database before deploying.
2. Deploy the ZIP using the existing Render service configuration.
3. No database schema migration is required.
4. Sign in as Administrator or Chairman and open Reports & Member Statements > Transaction history.
5. Use **Delete permanently** on a wrongly posted loan repayment. Confirm the warning.
6. The selected repayment and all linked principal/interest components from that `REP-...` receipt are deleted. Loan instalment allocations and balances are restored.
7. Verify the member loan schedule, total paid, outstanding principal, outstanding interest, M-Koba cash ledger and member statement.

The operation is permanent. Take a database backup first. Loan disbursement rows are intentionally blocked from this transaction-history deletion route to avoid leaving an orphaned loan principal record.

Validation performed: Python syntax compilation and 67 available contract tests passed. The full test suite could not be run in this build environment because Flask is not installed in the system Python environment; Render installs dependencies from `requirements.txt` during deployment.
