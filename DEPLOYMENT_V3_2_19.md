# VISIONARIES SMART KIKOBA V3.2.19 – Clear Loans Route Fix

This release retains V3.2.18 functionality and adds two alternate URLs for the same administrator-only Clear Loans page:

- `/admin/clear-loans`
- `/admin/loans/clear`
- `/clear-loans`

The Administration sidebar link remains available, and an additional dashboard shortcut is shown to Administrator users. All three URLs call the same protected handler and safety checks. No database reset or schema migration is required.

## Render deployment
1. Back up the existing PostgreSQL database.
2. Replace the repository files with this ZIP contents and push to the existing GitHub repository.
3. Confirm the latest commit deploys successfully in Render Events.
4. Keep the existing `DATABASE_URL` and other environment variables.
5. Log in as Administrator and open `/admin/clear-loans` (or either alias above).

Do not use Clear Loans until a verified database backup exists. The code has not been tested against the live production PostgreSQL database.
