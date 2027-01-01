# KIKOBA SMART V3.2.51 — AUTOMATIC NOTIFICATION PUSH FIX

## Modified files

- `app.py` — added generation-run history, independent reminder worker, shared reminder generation service, PostgreSQL/process concurrency protection, explicit recipient skip reasons, separate email/in-app suppression and retry-safe requeue behaviour; retained the existing email worker and manual reminder path.
- `templates/email_management.html` — added the full notification category set to member email preferences.
- `templates/email_logs.html` — added generation history, actual email queue status totals and recipient configuration attention counts.
- `templates/base.html` — updated release label and static asset cache version to V3.2.51 while retaining Kishkwambi Technologies ownership branding.
- `VERSION.txt` — updated release identity.
- `DEPLOYMENT_V3_2_51_AUTOMATIC_NOTIFICATION_PUSH_FIX.md` — Render, environment and cron-job.org deployment instructions.
- `TEST_REPORT_V3_2_51.md` — verification results and integration-test limitations.
- `tests/test_v3251_notification_push_contract.py` — five static contract tests.

## Compatibility

Existing financial and approval logic was not intentionally modified. Existing recipient preference JSON is not rewritten. The new generation-history table is Kikoba-specific and is created by the existing `init-kikoba-notifications` startup command. The existing immediate transaction notification and manual overdue re-push flows are retained.
