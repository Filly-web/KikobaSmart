# Kikoba Smart V3.2.33 — Paired Reversal Accounting Rectification

## Scope
- Fixes paired legacy reversal accounting where the original transaction is already `Reversed` and a separate `Reversal` row remains.
- Keeps unmatched reversal rows as negative ledger movements for backward compatibility.
- Updates loan reconciliation to use the same effective signed amount and to resolve instalment numbers from the original repayment reference in reversal descriptions.
- Continues listing all opening/imported and newly issued loans.
- Displays paired reversals as informational audit notes.

## Safety
- No database schema changes or migrations.
- No INSERT, UPDATE, or DELETE statements are introduced by the diagnostic/accounting calculation.
- No transaction history is rewritten or deleted.
- Changes are confined to Kikoba Smart application code and templates; shared CETTP tables and records are not addressed.

## Deployment
1. Take a verified PostgreSQL backup before deployment.
2. Keep the currently deployed source available for rollback.
3. Deploy this source ZIP to the existing Kikoba Smart Render service.
4. Verify Rosemary Kimario (`LN-CDDCB0D522`) in `/admin/loan-reconciliation`: expected schedule and ledger outstanding principal should both calculate to TZS 750,000, with the paired reversal shown as informational rather than an unassigned repayment.
5. Verify other loans and contribution reports before enabling any unrelated changes.

Do not run any database repair action to apply this code correction. The package does not modify existing transaction rows.
