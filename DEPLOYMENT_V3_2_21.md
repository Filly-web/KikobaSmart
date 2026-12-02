# VISIONARIES SMART KIKOBA V3.2.21 – Historical Opening Loan Principal Fix

## What changed
The M-Koba dashboard previously read the opening loan principal from `OpeningBalance.loan_principal`. In this portal, however, the 31 October opening balance upload intentionally requires loan principal to be zero because each historic loan is uploaded individually through **Outstanding Loans as at 30 October 2026**. This meant historic loan disbursement and principal repayment transactions dated on or before 30 October were excluded from the M-Koba outstanding-principal component.

V3.2.21 now calculates opening outstanding principal from the historic loan ledger:

`Opening outstanding principal = historic disbursements through 31 October − historic principal repayments through 31 October`

It then adds post-opening-date disbursements and deducts post-opening-date principal repayments. Posted reversals are netted in the correct direction. Only principal is included; interest is not part of outstanding principal.

For legacy databases with no historical loan-disbursement ledger, the previous approved `OpeningBalance.loan_principal` value remains as a fallback. When historical loan transactions exist, the ledger is authoritative, preventing double counting of any legacy aggregate value.

## Deployment
- Replace the existing GitHub repository files with the contents of this ZIP.
- Keep the existing Render service, PostgreSQL database, `DATABASE_URL`, and all other environment variables.
- Build command: `pip install -r requirements.txt`
- Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`
- No new tables or columns are required. No database reset, table drop, truncation, or financial-record deletion is part of this release.
- Back up the existing PostgreSQL database before deployment as a normal precaution.

## Important validation after deployment
1. Open the leadership dashboard and check the **outstanding principal** component.
2. Compare it with the sum of unpaid principal across all imported active and partially paid loans.
3. Confirm fully repaid/closed loans contribute zero principal.
4. Confirm principal repayments posted after 31 October reduce the figure, and new loans after 31 October increase it.
5. Confirm reversals restore/reduce principal as appropriate.

The calculation change corrects the dashboard/reconciliation M-Koba principal component. It does not modify, recreate, or re-import existing loans or repayment records.

## Validation performed
- `app.py` Python compilation passed.
- 64 selected static/contract tests passed using `pytest -q --ignore=tests/test_financial_logic.py`.
- Flask is not installed in the packaging environment, so runtime-dependent financial tests and a live PostgreSQL/Render test were not performed.
