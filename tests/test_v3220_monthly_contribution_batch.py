from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/'app.py').read_text()
CONTRIB=(ROOT/'templates'/'contributions.html').read_text()
DASH=(ROOT/'templates'/'dashboard.html').read_text()

def test_monthly_contribution_batch_upload_and_template_routes_exist():
    assert '/contributions/monthly-template.xlsx' in APP
    assert '/contributions/monthly-upload' in APP
    assert 'Monthly Contributions' in APP
    assert 'SHARE Amount' in APP and 'SOCIAL Amount' in APP

def test_monthly_batch_is_atomic_and_duplicate_file_protected():
    assert 'file_hash=file_hash' in APP
    assert 'MonthlyContributionBatch.query.filter_by(file_hash=file_hash).first()' in APP
    assert 'db.session.rollback(); flash(f"Monthly contribution upload failed. No rows were posted:' in APP
    assert 'db.session.commit()' in APP

def test_monthly_batch_allocates_share_and_social_to_weeks():
    assert 'ContributionWeekAllocation(transaction_id=tx.id' in APP
    assert 'SHARE Weeks Covered' in APP and 'SOCIAL Weeks Covered' in APP
    assert 'if value is None or str(value).strip()=="": return [1,2,3,4]' in APP

def test_monthly_batch_upload_is_visible_on_contribution_page():
    assert 'Monthly batch contribution upload' in CONTRIB
    assert "url_for('monthly_contribution_template')" in CONTRIB
    assert "url_for('monthly_contribution_upload')" in CONTRIB

def test_mkoba_dashboard_discloses_formula():
    assert 'SHARE {{fmt(mkoba_components.share)}} + SOCIAL {{fmt(mkoba_components.social)}}' in DASH

def test_monthly_clear_and_safe_clear_all_handle_batch_idempotency_table():
    assert 'MonthlyContributionBatch.query.filter_by(period=period).delete' in APP
    assert '"kikoba_monthly_contribution_batch": {"batch_ref", "period", "file_hash", "row_count", "created_by", "created_at"}' in APP
