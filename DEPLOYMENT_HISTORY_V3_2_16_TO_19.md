# Historical deployment notes (consolidated)
> These notes were combined to reduce the project ZIP file count. Their original contents are retained below.

---

## Original file: `DEPLOYMENT_V3_2_16.md`

# V3.2.16 deployment notes

1. Replace the application source files in the existing GitHub repository with the contents of this ZIP (the files are at the ZIP root).
2. Keep the existing Render PostgreSQL connection string, SECRET_KEY, and other environment variables.
3. Build command: `pip install -r requirements.txt`
4. Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`
5. The existing `init-db` command uses `db.create_all()` to create the new `kikoba_member_year_goal` table if it does not exist. It does not drop or recreate existing tables.
6. Back up the shared PostgreSQL database before deployment as a general precaution. The feature does not change notification tables or other service tables.

The annual goal is stored in a separately prefixed `kikoba_member_year_goal` table to reduce the chance of colliding with tables owned by another web service using the same PostgreSQL database.


---

## Original file: `DEPLOYMENT_V3_2_18.md`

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


---

## Original file: `DEPLOYMENT_V3_2_19.md`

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

