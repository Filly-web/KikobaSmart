# V3.2.51 Verification Report

## Completed in the build environment

| Check | Result | Evidence |
|---|---|---|
| Python syntax compilation | PASS | `python -m py_compile app.py` completed without errors. |
| New notification contract tests | PASS — 5 tests | `pytest -q tests/test_v3251_notification_push_contract.py` — 5 passed. |
| Reminder-worker authentication contract | PASS (static contract) | Separate token, missing-token 503 and invalid-token 401 branches are present. |
| Existing email-worker and CLI contracts | PASS (static contract) | Existing endpoint and CLI command remain present and route through their existing worker/generator. |
| In-app/email suppression separation | PASS (static contract) | Email suppression checks outbox statuses, and email-only requeue paths do not create a duplicate in-app record. |
| Notification category availability | PASS (static contract) | Requested categories are available in member and user preference forms. |
| Generation history contract | PASS (static contract) | Kikoba-only run model, additive initialization and administrator display are present. |

## Not run / requires deployed environment

The build container does not have Flask, Flask-SQLAlchemy or the other application dependencies installed. Network access to the package index was unavailable, so the dependencies could not be installed. Consequently the full project test suite could not be collected, and the following integration/live tests remain unverified:

1. Authorized reminder-worker request against a running Flask app.
2. Unauthorized reminder-worker request against a running Flask app.
3. Missing reminder-worker token response against a running Flask app.
4. Live overdue-loan generation against PostgreSQL records.
5. Live overdue-contribution generation against PostgreSQL records.
6. Verified recipient email queue creation.
7. Unverified recipient exclusion reason.
8. Disabled email-notification exclusion reason.
9. Category-preference exclusion reason.
10. Repeated and concurrent Cron execution against PostgreSQL.
11. Gmail SMTP successful delivery.
12. Gmail SMTP failure and retry.
13. Existing email-worker runtime compatibility.
14. Existing immediate transaction email runtime compatibility.
15. Administrator manual reminder re-push runtime behaviour.

No production database was connected, no live Gmail message was sent, no cron job was invoked, and no Render deployment was performed. These must be verified after deployment using the deployment instructions.
