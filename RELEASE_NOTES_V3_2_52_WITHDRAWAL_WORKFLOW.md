# KIKOBA SMART V3.2.52 – Withdrawal workflow

## New functionality
- Added a dedicated Withdrawals module for member withdrawal requests and leader/Secretary initiated requests on behalf of members.
- Mandatory withdrawal amount and reason; records reference, initiator, submission date, approval authority and status.
- Requests notify active Chairman, Secretary and Treasurer accounts through the existing in-app and configured email notification pipeline.
- Ordinary members, Secretary, Treasurer and other leaders' requests route to Chairman approval.
- A withdrawal for the member account linked to a Chairman routes to Secretary approval, including requests initiated by another person. No user can approve a request they initiated.
- Rejection requires a reason and does not create financial entries.
- Approval recalculates available member contributions, deducts shares first and social contributions second, creates negative SHARE/SOCIAL ledger transactions, and records one OUT cash movement.
- Pending requests do not change member or group balances. Pending requests reserve availability to reduce the risk of over-requesting; availability is checked again at approval.
- Approved requests update the formula-based M-Koba balance through the contribution ledger and cash-based balance through the cash movement ledger.

## Deployment
The existing Render start command runs `init-kikoba-notifications`. V3.2.52 adds the new Kikoba-owned withdrawal table to that additive table-initialisation command. Deploy the ZIP and allow the normal Render startup command to run. No manual SQL or new cron job is required.

## Important account setup
For the system to recognise a Chairperson's personal member account and route that withdrawal to the Secretary, the Chairman user account must have its `member_id` linked to the corresponding member record. The same linkage is required for any leader requesting a personal withdrawal through their own login. If a leader login is not linked to their member record, the leader can still initiate on behalf of a selected member, but the app cannot infer which selected member is the leader's own account.

## Financial treatment
- Share deduction = lesser of approved amount and available shares.
- Social deduction = remaining approved amount after shares, limited to available social balance.
- If combined available shares and social are insufficient, approval is blocked and no entries are posted.
- One withdrawal request can create up to two negative contribution ledger transactions and one OUT cash movement. All entries are created in the same database transaction as approval.
- No loan-offset restriction was introduced because that rule was not confirmed.

## Verification
Python syntax compilation and static contract checks are included. This build environment does not provide the production Render database or live email service; live workflow, database migration and notification delivery must be confirmed after deployment.
