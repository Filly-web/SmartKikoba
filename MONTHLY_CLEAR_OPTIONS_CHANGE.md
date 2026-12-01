# V3.2.13 – Monthly clear options

The Administrator's monthly clear screen now offers three explicit scopes:

1. Contribution entries only: deletes posted SHARE and SOCIAL transactions dated in the selected month and their week-allocation rows.
2. Opening balances only: deletes opening balance batches whose opening date falls in the selected month, including their member balance rows.
3. Both: performs both operations in one database transaction.

Member profiles and user/login accounts are never deleted, deactivated, or edited by this operation. Loans, loan repayments, cash movements, penalties, settings, contribution minimum history, applications, messages and records dated outside the selected month are not included.

The confirmation phrase depends on the selected scope. All changes are committed together or rolled back together. Back up the production database before using this destructive function.

Validation performed: Python syntax compilation, Jinja template parsing and ZIP integrity. Full Flask/PostgreSQL tests were not run because Flask is not installed in the build environment.


## V3.2.14 – Include reversed contribution transactions in monthly clear
- Contribution clearing now selects original SHARE/SOCIAL transactions dated in the selected month with status Posted or Reversed.
- It also deletes the matching reversal transaction using the existing `Reversal of <reference>` description and/or `reversed_by` link, even when the reversal transaction date falls in a later month.
- Preview count includes both original contribution rows and their paired reversal rows.
- Member accounts, opening balances (unless separately selected), loans, loan repayments, notification functionality, and unrelated transactions remain outside the contribution-clear scope.
