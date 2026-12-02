# V3.2.16 deployment notes

1. Replace the application source files in the existing GitHub repository with the contents of this ZIP (the files are at the ZIP root).
2. Keep the existing Render PostgreSQL connection string, SECRET_KEY, and other environment variables.
3. Build command: `pip install -r requirements.txt`
4. Start command: `flask --app wsgi.py init-db && gunicorn wsgi:app`
5. The existing `init-db` command uses `db.create_all()` to create the new `kikoba_member_year_goal` table if it does not exist. It does not drop or recreate existing tables.
6. Back up the shared PostgreSQL database before deployment as a general precaution. The feature does not change notification tables or other service tables.

The annual goal is stored in a separately prefixed `kikoba_member_year_goal` table to reduce the chance of colliding with tables owned by another web service using the same PostgreSQL database.
