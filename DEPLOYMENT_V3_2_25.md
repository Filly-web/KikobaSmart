# VISIONARIES SMART KIKOBA V3.2.25 — M-Koba zero-net-impact correction

## Issue addressed
A legacy reversal transaction could remain after its original loan repayment was permanently deleted. M-Koba's net loan-principal calculation includes `Posted` rows positively and `Reversal` rows negatively. If only the original row was deleted, the orphaned `Reversal` row continued to reduce net principal repayments, overstating outstanding principal and understating M-Koba by the orphaned principal amount (reported discrepancy: TZS 233,334).

## Changes
- Permanent deletion now finds linked reversal rows through both `Transaction.reversed_by` directions and deletes those linked rows in the same database transaction.
- Repayment batch rows are merged with linked rows without duplicate deletion attempts.
- Only original `Posted` repayment rows restore instalment allocations. Legacy `Reversal` rows are removed but are not applied to instalments a second time.
- Existing loan balances, valid repayments, contributions and realised profit are otherwise left unchanged.

## Deployment and verification
1. Back up the Render PostgreSQL database.
2. Deploy this ZIP using the existing Render service configuration.
3. Open Administration → Loan Reconciliation and review Rosemary's loan and the M-Koba balance.
4. If the orphaned reversal is still present, use the normal permanent-delete action on its linked original posted transaction; the linked reversal row will be removed with it. Do not run a manual M-Koba adjustment.
5. Confirm Rosemary's loan balance remains correct and the M-Koba variance is zero.

## Tests
- Python syntax compilation passed.
- 9 targeted contract tests passed.
- Full suite was not verified; one existing test collection failed because the test runner did not have the project root on `PYTHONPATH`. Use `PYTHONPATH=. pytest -q` in the project directory in the deployment/build environment.
