# V3.2.52 verification report

- `python -m py_compile app.py`: passed.
- `pytest -q -p no:cacheprovider tests/test_v3252_withdrawal_contract.py`: 6 passed.
- ZIP integrity (`unzip -t`): passed.
- ZIP contains 93 files, within the requested 100-file ceiling.

The six automated tests are static contract checks for the withdrawal model/table initialisation, mandatory reason and positive amount, approval routing and self-approval prevention, shares-first/social-second deduction and cash-out posting, no ledger posting on pending/rejected requests, and navigation/interface presence.

The environment does not contain the production Render database or live email service. Full Flask/database integration, live notification delivery, and actual Render deployment were not performed. Complete the controlled deployment checks in `DEPLOYMENT_V3_2_52_WITHDRAWAL_WORKFLOW.md` before using the workflow with live funds.
