from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
RESET = (ROOT / "templates" / "reset_data.html").read_text(encoding="utf-8")

def test_clear_all_uses_explicit_verified_operational_allowlist():
    assert 'required_columns = {' in APP
    assert 'inspector.get_columns(table, schema=schema)' in APP
    assert 'DELETE FROM {quoted_schema}.{quoted_table}' in APP

def test_clear_all_preserves_member_users_and_other_service_tables():
    assert '"member"' not in APP[APP.index('required_columns = {'):APP.index('targets = set()')]
    assert '"user"' not in APP[APP.index('required_columns = {'):APP.index('targets = set()')]
    assert 'external_references' in APP
    assert 'tables outside the verified SMART KIKOBA allowlist were preserved' in APP

def test_clear_page_no_longer_claims_members_or_users_are_deleted():
    assert 'does not clear members or user accounts' in RESET
    assert 'all member profiles and member numbers' in RESET.lower()
    assert 'every table outside the verified smart kikoba operational allowlist' in RESET.lower()
    assert 'CLEAR SMART KIKOBA OPERATIONAL DATA' in RESET
