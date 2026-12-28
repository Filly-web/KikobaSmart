# KIKOBA SMART V3.2.46 – Contribution month reallocation

## Changes
- Added Administrator-only Contribution Reallocation workspace.
- Supports reallocating approved opening SHARE and SOCIAL balances from October 2026 to any other month, and subsequently between any months.
- Opening amounts are attributed to October 2026 by default. Reallocation changes attribution only; it does not create cash, duplicate a receipt, or alter the approved opening balance.
- Weekly obligation status includes the opening balance in its attributed month. October shows the opening SHARE/SOCIAL amount as paid while maintaining zero contribution obligation for that month.
- Posted receipts can be reallocated by complete receipt amounts. The original transaction date and amount remain unchanged; the contribution period and weekly allocation period are updated.
- Added an Alokop-inspired teal/green palette with navy navigation and UTT-style royal-blue accents.

## Deployment
The new `kikoba_opening_contribution_allocation` table is created by the existing `init-kikoba-notifications` startup command. Deploy the ZIP to Render as usual. No manual database data reset is required.

## Controls
- Administrator-only route: `/contributions/reallocate`.
- Opening balance reallocation is limited to approved opening batches and the available amount in the selected source month.
- Receipt reallocation is restricted to whole posted receipts to preserve transaction integrity.
