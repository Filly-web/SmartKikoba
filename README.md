# VISIONARIES SMART KIKOBA V3.2

Flask-based group savings and loan management portal. Currency: TZS. Production database: PostgreSQL on Render; local development defaults to SQLite.

## V3.2.10 – Administrator monthly entry clearing
- Added **Administration → Clear monthly entries**, restricted to Administrator role and protected by a selected-month confirmation phrase.
- Deletes only Posted financial transactions dated in the selected month and Posted cash movements dated in that month. This includes posted contributions, loan disbursements and repayments.
- Loans disbursed in the selected month are removed only when they have no linked transactions after month-end. If later linked entries exist, the entire operation is cancelled and rolled back.
- For repayments against loans issued before the selected month, the relevant instalment paid amounts are reduced using the stored instalment reference in the repayment description. If the allocation cannot be verified, the operation is cancelled and rolled back.
- Preserves member profiles, user accounts, opening balances, settings, contribution-rate history, applications, reconciliation records, older loans and entries dated outside the selected month. Existing notification-related code and database tables are not modified.
- The operation is atomic: all changes commit together or roll back together. Take a database backup before use.

## V1.7 changes
- Repayment History is optional; the Loan Register cumulative principal/interest paid figures can be imported without transaction-level receipt detail.
- Repayment History totals or principal/interest split differences are recorded as Administrator review findings, not immediate upload errors. The full workbook is held until approval.
- If history is absent or does not reconcile, the approved import posts only the cumulative Loan Register principal and interest totals once at 30 October 2026; it does not also post the non-reconciling detailed rows. This prevents duplicate cash/repayment recognition. Such summary postings are historical/unmatched for transaction-date M-Koba reconciliation.
- If Repayment History reconciles exactly, its dated payments and M-Koba references are posted individually.
- TZS input parsing accepts comma-separated amounts, optional TZS prefixes, blanks and a dash for zero. Invalid numeric cells produce a Decimal conversion error that is caught by the import's row-level exception handling (financial columns are validated before posting).

## V1.6 changes
- Administrator-set password/PIN field has no fixed 10-digit requirement; values remain securely hashed.

## V1.5 changes
- Partial instalment payments are accepted. The amount paid is allocated to interest and principal, then applied across the earliest scheduled instalments; the unpaid portion remains outstanding and its deadline continues to be tracked.
- Instalment-count inconsistencies, partial instalments, repayments that appear to cover a different number of instalments, and loans marked Closed with a remaining balance are recorded as review findings rather than automatically rejecting the whole workbook.
- If findings exist, the complete loan import is held and **no loans or transactions are posted**. The Administrator reviews the findings under **Administration → Loan Import Reviews** and approves or leaves them pending.
- After approval, the exact same Excel workbook must be uploaded again to post the batch. The workbook is fingerprinted; editing it after approval requires a fresh review. Structural/data-integrity failures (unknown members, duplicate loan numbers, negative/over-limit amounts, invalid dates and inconsistent repayment splits) remain hard errors and cannot be approved around.
- Each import remains atomic. The approval queue is stored in a new database table created by the existing `init-db` startup command; existing member and financial records are not deleted.

## V1.5 changes
- The historical loan import accepts **all loans** as at 30 October 2026, including fully paid/closed loans and active loans.
- Captures principal repaid and interest collected separately. The optional `Repayment History` sheet captures each actual receipt date, M-Koba transaction/receipt ID and total amount. Interest/principal components can be entered or left blank for automatic interest-first allocation. These dated receipts feed the M-Koba cash-flow reconciliation on their actual dates. If detailed history is unavailable for a loan, the importer posts its cumulative split at 30 October 2026 and retains the optional M-Koba reference.
- Fully repaid loans are retained with Closed status; interest collected is posted to the LOAN_INTEREST category and principal recovery to LOAN_PRINCIPAL.
- Fixes duplicate transaction references when a repayment spans multiple instalments. Each generated transaction now has a unique instalment-specific reference.
- Validates the complete workbook before posting and commits the import atomically; duplicate loan numbers/references and inconsistent amounts reject the whole upload.
- The importer remains backward-compatible with the previous V1.3 Outstanding Loans template headers.

## V1.3 changes
- Opening member balances can be uploaded as at **31 October 2026**.
- Existing outstanding loans can be uploaded separately as at **30 October 2026**, one loan per Excel row.
- Loan upload captures original loan date, original principal, flat interest rate, optional actual total interest charged, total instalments, fully paid instalments, cumulative amount paid to 30 October, and first due date.
- The application builds the remaining monthly instalment schedule, allocates historic paid amounts to the earliest instalments (interest first), and records the historic loan disbursement and payment movements.
- Loan pages show remaining instalments, overdue instalments, next due date and paid/overdue/future status for every instalment. Loan receipts continue to show the full schedule and current outstanding balances.
- New historical contributions, loans and repayments after the 31 October opening date are uploaded through the historical workbook (from 1 November 2026 onward).
- Added an Administrator-only **Clear group data** screen. It requires typing `CLEAR ALL GROUP DATA` and ticking a confirmation checkbox. It clears members, contributions, loans, loan instalments, opening batches, cash movements, M-Koba reconciliations and contribution periods. It retains administrator accounts and group settings; non-administrator accounts are deactivated and unlinked. It is not run automatically on deployment.
- Audit Trail functionality remains removed.

## Important accounting treatment
1. Upload the member contribution opening position dated **31 October 2026**.
2. Upload each outstanding loan with the loan register dated **30 October 2026**.
3. Do **not** enter aggregate loan principal or loan interest in the member opening-balance worksheet. The separate loan register creates each loan and its remaining balance. This prevents double counting. Keep the `Loan Principal` and `Loan Interest` columns at zero in the opening-balance sheet.
4. Enter each loan's total amount received up to 30 October 2026. Split it between `Interest Collected` and `Principal Repaid`; their sum must equal `Total Amount Paid`. The optional `Total Interest Charged` overrides the flat-rate calculation where the actual agreed interest differs. `Instalments Paid` is the count of fully settled instalments; fully settled loans must be marked `Closed` even if they were settled before the final scheduled date.
5. For transaction-date M-Koba reconciliation, optionally fill the `Repayment History` sheet with each actual receipt date, M-Koba transaction ID and amount. When the detailed rows reconcile to the Loan Register total and split, they are posted individually. If the sheet is absent or does not reconcile, the system creates an Administrator finding. After approval, it posts only the Loan Register cumulative interest and principal totals once on 30 October 2026; the detailed rows are not also posted. Summary-only loans are not matched by individual payment date and should be reconciled to M-Koba separately.
6. After the opening position is approved, upload contributions, new loans and repayments dated 1 November 2026 onward using the Historical Transactions workbook. Use unique transaction references and the same loan number on loan and repayment rows.

## Local setup
1. Python 3.12 or later recommended.
2. `python -m venv .venv` and activate it.
3. `pip install -r requirements.txt`
4. Set `SECRET_KEY`, `DATABASE_URL` (optional locally).
5. Set `BOOTSTRAP_ADMIN_USERNAME` and `BOOTSTRAP_ADMIN_PASSWORD` for first-time database setup.
6. `flask --app wsgi.py init-db`
7. `flask --app wsgi.py run`

## Render deployment
- Keep the existing Render service, PostgreSQL database and `DATABASE_URL`. Do not delete or recreate the production database.
- Build command: `pip install -r requirements.txt`
- Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`
- `init-db` creates missing tables and creates an administrator only if the configured username does not already exist. It does not clear or reset existing records.

## Clearing the old portal data
The ZIP does not automatically wipe the live database. After deploying and signing in as Administrator, open **Administration → Clear group data**, review the list of records to be deleted, type the exact phrase `CLEAR ALL GROUP DATA`, tick the checkbox and submit. Take a PostgreSQL backup first. The reset is permanent. It retains administrator login(s) and group settings; all non-administrator accounts are deactivated.

## Validation status
Python syntax compilation, source-contract checks and ZIP integrity are checked during packaging. A live Flask/PostgreSQL test cannot be claimed unless run against a configured test database. Test this release against a separate test database before clearing or loading live group records.

### Administrator-set passwords / PINs (V1.6)

The Users & Roles screen no longer imposes a 10-character/digit minimum on the initial password/PIN field. The administrator can set a non-empty password/PIN of the required length; the value is stored as a Werkzeug password hash, not in plain text. Users enter the same value on the login screen. Choose a strong, non-obvious PIN/password and do not reuse personal banking PINs.


## V1.8 — M-Koba expected cash balance
- M-Koba is treated as the group's current wallet (same cash account as M-Pesa for this release). The dashboard displays one **Expected M-Koba Balance** for all user roles.
- The expected balance is calculated as: opening M-Koba wallet balance + posted cash inflows − posted cash outflows.
- Cash inflows include share contributions, social contributions, penalties collected, loan principal repayments and loan interest received. Cash outflows include loan disbursements and posted cash movements marked OUT (expenses, withdrawals and other payments). Other cash receipts are entered as CashMovement marked IN.
- The 31 October 2026 opening-balance upload now includes an opening M-Koba wallet balance field. Enter the actual wallet balance at that date; it is the starting cash balance for subsequent movements. The latest approved opening wallet snapshot on or before a report date is used as the base, and only movements dated after that snapshot are added, preventing pre-opening history from being counted twice.
- The dashboard does not calculate a separate net-asset/group-funds balance and does not subtract outstanding loans from wallet cash. Outstanding loans remain tracked separately in the loan module.
- M-Koba reconciliation compares the expected wallet cash balance with the actual M-Koba statement balance. Differences remain visible and are not auto-adjusted.


## V1.9 — Unified M-Koba cashbook and cash-flow control
- M-Koba is treated as the single group cash wallet (the same cash account as M-Pesa for now). The dashboard and reconciliation use one expected cash balance, not a net-assets calculation.
- Cash IN is generated automatically from SHARE, SOCIAL, PENALTY, loan principal repayments and loan interest receipts. Cash OUT is generated automatically from loan disbursements.
- Other expenses, withdrawals, other receipts and other payments are entered through the manual M-Koba cash movement screen. The screen explicitly warns users not to re-enter contribution or loan movements, preventing double counting. Category and direction are validated together.
- The M-Koba cash ledger combines system-generated contribution/loan transactions with manual cash movements in one date-ordered view.
- Reversed posted transactions are reflected in the opposite cash direction; the original reversed posting is not counted as active cash.
- The expected balance is opening M-Koba cash + all cash IN − all cash OUT. The latest approved opening snapshot is the starting point; transactions dated on or before that snapshot are excluded from subsequent movements because they are already represented in the opening wallet balance.
- Manual cash movements dated on or before the approved opening snapshot are rejected to prevent hidden or duplicated pre-opening cash activity. Include those amounts in the approved opening wallet balance instead.
- The dashboard, M-Koba ledger and M-Koba reconciliation all use the same cash-flow calculation. Outstanding loan balances are not deducted from wallet cash.

## V1.9 deployment note
This release changes the calculation and presentation of the M-Koba cash ledger only. It does not require dropping or recreating existing database tables and does not clear group records. Existing approved opening snapshots and existing transaction/cash-movement rows remain in place. Because this release now includes reversed transactions in the opposite cash direction, review reversals and compare the expected wallet balance with the M-Koba statement after deployment.

## V1.9 validation
- Python compilation and AST parsing passed.
- All Jinja templates parsed successfully.
- 17 targeted source-contract tests passed (loan import, partial-payment approval, optional repayment history and M-Koba cash-flow contracts).
- Full pytest collection was not possible because Flask is not installed in the packaging environment; the Flask runtime and live PostgreSQL/Render integration have not been tested here.


## V2.1 — M-Koba opening balance linked to opening contributions and historical loans
- Removed the manually entered opening M-Koba wallet amount. The application now calculates the opening wallet position from the approved 31 October 2026 opening member balances and the historical loan register.
- Opening cash starts with cumulative SHARE + SOCIAL contributions recorded in the approved opening balance batch.
- Every imported historical loan disbursement dated on/before 31 October is treated as cash OUT. Historical principal repayments and interest collected dated on/before 31 October are treated as cash IN. This includes active, partly repaid and fully closed loans.
- Formula: **Opening M-Koba cash = opening SHARE + SOCIAL + historical principal repayments + historical interest collected − historical loan disbursements.**
- From 1 November 2026 onward, all new SHARE/SOCIAL/paid-penalty receipts, loan disbursements, principal/interest repayments and manual other receipts/payments flow into the same M-Koba cash ledger and dashboard balance.
- The M-Koba ledger displays the opening contribution total and individual historical loan cash movements, then all subsequent movements. The dashboard, cash ledger and reconciliation use the same calculation.
- Outstanding loan balances, unpaid penalties and loan instalment counts are not cash and are not directly added to or deducted from the wallet. The opening template's `Unpaid Penalty` column remains a receivable/obligation measure, not cash collected. Penalties actually collected are cash IN when recorded as `PENALTY` transactions.
- Existing database tables are retained. The legacy `mpesa_opening` column is left in place for backward compatibility but is no longer used in the expected M-Koba calculation. No destructive migration or automatic data reset is required.

## V2.1 validation notes
Python syntax compilation, source-contract tests, workbook presence, template parsing where available, and ZIP integrity are checked. Full Flask/PostgreSQL/Render integration must still be tested against a separate test database before production use.


V2.1 dashboard linkage correction: dashboard SHARE, SOCIAL and loan balances now use the latest approved opening batch applicable to the report date and add only transactions posted after that snapshot. This prevents later approved batches from being summed together and prevents pre-opening transactions from being double-counted. November SHARE/SOCIAL receipts and loan principal/interest repayments feed dashboard balances and the M-Koba cashflow automatically.


## V3.0 — 360° Cooperative Management update

V3.1 retains the V2.1 financial models, opening balances, historical loan imports, transaction ledger, M-Koba calculations and manual leader loan entry. It adds:

- A responsive sidebar workspace with simplified financial navigation.
- Immediate posting for authorised contribution, loan, repayment and cash-movement entries; these do not wait for a separate posting approval. Loan applications remain a separate leader-decision workflow.
- A member loan application page for existing registered members, with Airtel, Tigo, Halotel, Vodacom, TTCL and Other network choices. Application submission does not create a loan.
- Leader review (Administrator, Chairman, Secretary or Treasurer). Approval creates the loan, repayment schedule and loan-disbursement transaction in Loan Tracking. Rejection requires a reason. Manual loan entry remains available.
- Monthly/date-range and full-history contribution reports in Excel and PDF, with member summary and transaction detail in Excel.
- Administrator user deletion. Financial records are retained; creator/reviewer references to a deleted account are set to null. The current account and last active administrator are protected.

### Deployment note for existing V2.1 databases

Back up the production database first. Deploy the V3.0 source to the existing Render service and keep its existing `DATABASE_URL`; do not delete or recreate the database. The new `loan_application` table must be created once using the existing CLI command:

```bash
flask --app wsgi:app init-db
```

The command uses `db.create_all()` to create missing tables and does not clear existing records. Do not run the separate operational-data reset function. Verify the database backup before deployment.

### Transaction control

Authorised operational entries are posted immediately (status `Posted`) and update the financial ledger. Reversals remain available to authorised roles and preserve the original record. Loan applications are not financial transactions until a leader approves them.

### Verification limitation

Python syntax compilation and template parsing should be completed before release. Full Flask integration tests require installing the packages in `requirements.txt`; this build environment had no network access to install Flask, so it could not run the live Flask application or database integration tests here.


## V3.1 additions
- Member financial reports now export a detailed financial position, posted transactions, loan position and opening balances; member exports are scoped to the logged-in member.
- Group settings support separate minimum monthly SHARE and SOCIAL amounts.
- Contributions can be allocated across one or more of four monthly weeks; weekly obligation view calculates each week's shortfall.
- In-app notifications cover new loan applications and member loan decisions.
- Leaders can send all-member or individual-member portal messages; members can read messages in the portal.
- Normal members retain view-only loan access; loan payment posting remains restricted to authorised leaders.

Run `flask --app wsgi:app init-db` after deployment to create the new V3.1 tables. This uses `db.create_all()` and does not drop or reset existing tables or records. Back up the production database first.

### Existing database notification schema repair
The `init-db` command includes an additive compatibility repair for existing `in_app_notification` tables missing `recipient_user_id`. It adds the column and index, and copies legacy `user_id` values where that column exists. It does not drop tables or clear records. Keep the Render start command as `flask --app wsgi.py init-db && gunicorn wsgi:app`.


## V3.2 — Overdue management and dashboard integration
- Added a member-specific **My Overdues** dashboard showing overdue loan instalments and weekly SHARE/SOCIAL contributions, with amount due, amount paid, unpaid balance, due date and days overdue.
- Added a leaders' **Members with Overdues** dashboard showing member-level totals split by loan, SHARE and SOCIAL, oldest overdue date and overdue duration.
- Added an overdue register with filters by member, as-at date and obligation type, plus Excel and PDF exports.
- Loan instalments become overdue only after the due date has passed and only for their unpaid portion. Partial payments reduce the overdue balance; future instalments and fully paid instalments are excluded.
- Weekly contribution obligations are due on the 7th, 14th, 21st and final calendar day of each month. Partial receipts are reflected against their selected week. Reversed transactions are excluded.
- Overdue balances are obligations only; they are not treated as collected cash and do not increase M-Koba.
- Added an additive `contribution_minimum_history` table to retain the monthly SHARE/SOCIAL rates by effective month. The existing records and financial tables are preserved; no destructive migration is used.
- Existing notification models, routes, templates and notification-related logic were not changed as part of V3.2.

## V3.2 validation notes
Python syntax compilation, AST parsing, Jinja parsing and ZIP integrity are checked for this release. The packaging environment does not have Flask installed, so the full Flask test suite and live PostgreSQL/Render integration could not be executed here. Test against a separate database before production deployment.


### V3.2.1 existing notification-table compatibility repair
The `init-db` command now checks the existing `in_app_notification` table against all columns used by the current model: `recipient_user_id`, `title`, `body`, `target_url`, `created_at`, and `read_at`. Any missing columns are added in place. Where available, legacy recipient values (`user_id` or `recipient_id`) are copied into `recipient_user_id`; legacy message text (`message` or `content`) is copied into `body`. Existing rows are retained, and empty/default values are applied only where required for compatibility. No notification table or financial table is dropped or recreated.

For Render, retain the Start Command: `flask --app wsgi.py init-db && gunicorn wsgi:app`. The schema repair runs only when `init-db` executes. Back up the production database before deployment.


### December 2026 contribution commencement
SHARE and SOCIAL minimum contribution obligations and related overdue calculations commence from 1 December 2026, using the effective-dated minimums configured in Group Settings. November 2026 SHARE/SOCIAL overdue obligations are excluded. Loan instalment overdue calculations continue unchanged for November and subsequent months. Existing November contribution transactions are retained.


### November 2026 fixed contribution targets
November 2026 contribution status displays a fixed target of TZS 80,000 SHARE and TZS 20,000 SOCIAL per member for the month, split evenly across four weeks (TZS 20,000 SHARE and TZS 5,000 SOCIAL per week). Actual posted transactions and weekly allocations are shown against these targets. November targets are informational only: they do not create SHARE/SOCIAL overdue obligations or notifications. Loan instalment arrears continue to be calculated normally. From 1 December 2026, the system applies the effective-dated SHARE and SOCIAL minimums configured in Group Settings; changes made for December or later do not alter the November targets.

## V3.2.5 – Loan tracking role permissions
- Members have view-only access to their own loan records, repayment schedule, balances, and loan receipt.
- The loan issuance form is displayed only to Administrator, Chairman, Secretary, and Treasurer.
- The loan creation POST endpoint rejects every role outside those leader roles, including direct/manual requests.
- Repayment allocation controls are displayed only to Administrator, Chairman, Secretary, and Treasurer.
- The repayment allocation endpoint is protected by the same leader-only role restriction.
- Members cannot issue loans or allocate loan repayments; their existing loan application workflow remains separate.
- Accountant access to loan tracking is read-only; loan issuance and repayment allocation are leader-only.

## V3.2.6 dashboard and November contribution reminders

- Leaders and administrators retain the group dashboard and can select an individual member to view that member's weekly SHARE/SOCIAL payments for the selected month, monthly totals, and outstanding loan principal/interest.
- November 2026 contribution requirements are enforced as fixed monthly amounts: SHARE TZS 80,000 (TZS 20,000 per week) and SOCIAL TZS 20,000 (TZS 5,000 per week). Unpaid weekly balances become overdue after the 7th, 14th, 21st and final calendar day respectively.
- From December 2026 onward, effective-dated Group Settings continue to determine monthly contribution requirements.
- No financial records are deleted or reset by this update; no new database tables are required.


### V3.2.7 notification compatibility fix

The startup `init-db` command now safely makes the legacy `in_app_notification.case_id` column nullable when that column exists and is currently NOT NULL. This permits contribution reminders and other general notifications that are not associated with a case, while preserving existing notification rows and any foreign-key constraint. No table is dropped or recreated.

## Notification tool removal
The in-portal Notifications menu/page, notification creation hooks, reminder dispatcher, notification CLI command, and Render reminder Cron service have been removed. Overdue calculations and overdue reports remain available and operate without creating notifications. The existing `in_app_notification` database table and its records are left untouched; no notification schema migration, deletion, or database reset is performed. Portal Messages remain available as a separate communication feature.


## V3.2.12 – Retroactive contribution minimum effective dates
- Administrators can now select a past, current, or future month in Group Settings.
- Monthly SHARE and SOCIAL minimums apply from the selected effective month until superseded by another effective-dated setting.
- Overdue calculations and monthly contribution views use the rate effective for each month, so prior months can be corrected without rewriting later rate history.
- No notification functionality or notification database schema is changed by this update.


## Shared PostgreSQL database safety

The Administrator Clear All Operational Data action uses an explicit SMART KIKOBA operational-table allowlist. It does not enumerate-and-delete every database table. It preserves member and user accounts, settings, contribution minimum history, notification tables, unknown tables, and tables used by other web services. If another service shares the exact same SMART KIKOBA tables rather than using separate tables/schema, those shared rows cannot be distinguished by table name alone; isolate that service with its own PostgreSQL schema/database or tenant identifier before using destructive clearing.

## V3.2.16 – Leader contribution report choice, member annual goals and welcome
- Leaders and administrators can explicitly choose **Full group report** or **Individual member report** in Contribution Reports. Individual exports require a selected member; group exports include all members and group totals.
- Individual PDF contribution reports now include a transaction-level schedule with actual transaction date, category, amount, reference and description. Excel retains its transaction detail worksheet.
- Members can set or revise their own annual contribution goal (SHARE + SOCIAL). A new `member_year_goal` table stores one target per member and year; the existing `init-db` command creates this additive table without altering existing financial tables.
- Goal progress is calculated automatically from posted SHARE and SOCIAL transactions dated from 1 January through today (or year-end for a completed past year). Reversed transactions and penalties are excluded. Leaders can view a selected member's goal and progress on the individual dashboard; only the member can set their own goal.
- Successful login displays a personalized greeting: “Mambo Vipi, [First Name]! Karibu Visionaries Kikoba”.
- No notification routes, tables, schema, reminder code or notification records are changed. No other-service tables are changed. Existing database records are preserved.

## V3.2.20 update – M-Koba formula and monthly batch contributions

The M-Koba dashboard and reconciliation expected balance now follow:

`SHARE contributions + SOCIAL contributions - outstanding loan principal + realised loan interest actually collected`.

Only collected interest counts as profit; unpaid interest and penalties are excluded. Outstanding loan balances are principal only. Reversed contribution, principal and interest entries are netted out.

The Contributions & Penalties page now includes a Monthly Batch Contribution Upload. Download the Excel template, enter one row per member with SHARE and SOCIAL amounts, optionally specify the weeks covered, select the month/date and upload. Validation is performed for the complete workbook before posting. Posting is atomic; any error rolls back the whole batch. Identical month/date/data uploads are blocked to prevent duplicate posting.
