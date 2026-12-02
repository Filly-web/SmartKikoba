# VISIONARIES SMART KIKOBA V3.2.20 – M-Koba Formula & Monthly Batch Contributions

## M-Koba calculation
The dashboard and reconciliation expected balance now use the approved net-fund formula:

`M-Koba = SHARE contributions + SOCIAL contributions - outstanding loan principal + realised loan interest actually collected`

- SHARE and SOCIAL are taken from the approved opening balance snapshot plus later posted contributions.
- Reversed contribution entries are deducted.
- Outstanding loans mean unpaid principal only. Opening unpaid principal is taken from the approved opening balance snapshot, then later disbursements and principal repayments are applied.
- Realised profit includes posted loan interest receipts only, net of reversals.
- Unpaid interest, penalties, future interest and other cash movements are excluded.
- The separate consolidated cash ledger remains available for tracing wallet cash movements; it is not the M-Koba net-fund formula.

## Monthly batch contribution upload
On **Contributions & Penalties**, authorised non-member users can:
1. Download the `Monthly Contributions` Excel template.
2. Enter one row per active member with Member No, SHARE Amount and SOCIAL Amount.
3. Optionally enter weeks covered for each category as `1,2,3,4` (or a subset). If blank, the amount is allocated equally across all four weeks.
4. Select the contribution month and transaction date, then upload the workbook.

Each positive category amount is posted as a separate SHARE or SOCIAL transaction and weekly allocations are created. The upload validates all rows before posting and commits as one transaction. If any row fails, the entire batch rolls back. Re-uploading identical contribution data for the same month and date is rejected to prevent double posting.

## Deployment
- Replace the existing GitHub repository files with this ZIP's contents.
- Keep the existing Render service, PostgreSQL database, `DATABASE_URL`, and other environment variables.
- Build command: `pip install -r requirements.txt`
- Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`
- `init-db` creates the new isolated `kikoba_monthly_contribution_batch` table through the existing non-destructive create-table process. The table is included in the SMART KIKOBA operational clear allowlist, and clearing a contribution month also removes that month’s batch-idempotency entries. No database reset or drop is required.
- Back up PostgreSQL before deployment as a normal precaution.

## Validation performed
- Python compilation passed.
- Jinja template parsing passed.
- 62 static/contract tests passed (the environment did not have Flask installed, so the runtime-dependent `test_financial_logic.py` was not run).
- No live Render or production PostgreSQL test was performed.
