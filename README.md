# Render deployment note – requirements.txt

The `requirements.txt` file at the repository root must contain only pip package requirement lines. It must not contain Python source code such as `import os, secrets, csv, io, hashlib`.

For this release, the root `requirements.txt` is:

```
Flask>=3.0,<4
Flask-SQLAlchemy>=3.1,<4
Flask-Migrate>=4.0,<5
Flask-WTF>=1.2,<2
psycopg[binary]>=3.2,<4
gunicorn>=22,<24
openpyxl>=3.1,<4
reportlab>=4.2,<5
python-dotenv>=1.0,<2
```

On GitHub, open the repository root, select `requirements.txt`, and replace its entire contents with the nine lines above. Save/commit the change. Do not rename `app.py` to `requirements.txt`, and do not paste Python imports into this file.

Render settings:
- Root Directory: blank (unless the application files are intentionally in a subdirectory; if so, set it to that exact subdirectory).
- Build Command: `pip install -r requirements.txt`
- Start Command: `flask --app wsgi.py init-db && gunicorn wsgi:app`

Keep the existing production PostgreSQL database and environment variables. Do not reset or clear financial records.
