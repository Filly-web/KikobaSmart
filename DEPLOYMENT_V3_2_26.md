# VISIONARIES SMART KIKOBA V3.2.26 — M-Koba cash-ledger alignment

## Purpose
The M-Koba Cash Inflows & Outflows page now compares the cash-ledger expected closing balance with the independently calculated M-Koba net-fund balance. An Administrator or Chairman can post a controlled alignment adjustment equal to the difference.

## Behaviour
- Shows the calculated M-Koba target, current cash-ledger closing balance and difference.
- The `Align to calculated M-Koba` action posts one `CashMovement` with category `Other adjustment`.
- A positive difference is recorded as cash IN; a negative difference is recorded as cash OUT.
- The adjustment description records the before balance, target balance and reason.
- Repeating the action after a successful alignment creates no duplicate because the difference will be zero.
- The action does not edit or delete loan transactions, repayment allocations, shares, social contributions, or loan balances.
- Only Administrator and Chairman roles can post the alignment. Other authorised cash-ledger users can view the comparison.

## Deployment
1. Back up the Render PostgreSQL database.
2. Deploy this ZIP using the existing Render service configuration.
3. Open M-Koba Cash Inflows & Outflows.
4. Compare the calculated M-Koba balance and cash-ledger balance.
5. If the verified M-Koba figure is the intended target, an Administrator or Chairman may enter a reason/reference and select `Align to calculated M-Koba`.
6. Confirm that the new cash-ledger expected balance equals the calculated M-Koba target.

## Accounting note
This is a separately disclosed cash-ledger alignment entry. It is not a correction to the underlying member or loan subledgers and should only be posted after confirming that the calculated M-Koba balance is the approved target. The adjustment does not prove or repair the root cause of any historical transaction discrepancy.
