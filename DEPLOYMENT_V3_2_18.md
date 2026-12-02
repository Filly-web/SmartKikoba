# VISIONARIES SMART KIKOBA V3.2.18 — Clear Loans

## Upgrade
1. Back up the existing PostgreSQL database.
2. Replace the GitHub repository contents with this ZIP.
3. Keep the existing Render service, `DATABASE_URL`, and all environment variables.
4. Build command: `pip install -r requirements.txt`
5. Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`

No database reset or destructive migration is required.

## New feature
Administrator sidebar now includes **Clear loans**. The page previews loan-related record counts and requires the exact phrase `CLEAR ALL LOAN RECORDS` plus a checkbox. It removes loan rows, loan instalments, loan applications, loan import review records and transactions linked to loans (including reversals). Loan principal and interest fields in opening balances are zeroed while contribution/penalty/other opening amounts and batches remain.

Members, user accounts, contribution transactions, settings, contribution-rate history, annual goals and tables belonging to other services are not targeted. The action checks table signatures and external foreign-key references; it aborts and rolls back if a safety check fails.

**Important:** Back up production first. This is a permanent financial-data deletion tool. Code-level tests do not replace testing on a separate database copy.
