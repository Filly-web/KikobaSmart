# KIKOBA SMART V3.2.47 – Overdue reallocation recognition

## Fix
The overdue contribution calculation now includes administrator-approved month attribution rows in `OpeningContributionAllocation`, in addition to posted SHARE/SOCIAL receipts. Reallocated opening balances therefore reduce the outstanding obligation in the destination month and are no longer omitted from overdue reports.

## Integrity
Opening allocations are added as contribution credits only; they do not create cash receipts or alter the M-Koba cash/ledger balance. Posted receipts continue to be counted from the transaction ledger, so opening allocations are not double-counted as transactions.

## Deployment
Deploy this ZIP to the existing Render service. The existing startup table initialization remains responsible for ensuring the allocation table exists.
