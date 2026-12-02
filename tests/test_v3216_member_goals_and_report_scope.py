from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/"app.py").read_text(encoding="utf-8")
DASH=(ROOT/"templates"/"dashboard.html").read_text(encoding="utf-8")
REPORT=(ROOT/"templates"/"contribution_reports.html").read_text(encoding="utf-8")

def test_leaders_can_choose_group_or_individual_contribution_reports():
    assert 'name="report_type"' in REPORT
    assert "Full group report" in REPORT
    assert "Individual member report" in REPORT
    assert 'request.args.get("report_type"' in APP
    assert "Select a member for an individual report" in APP

def test_individual_pdf_includes_actual_transaction_details():
    assert "INDIVIDUAL CONTRIBUTION TRANSACTIONS" in APP
    assert "tx.transaction_date.strftime" in APP
    assert "tx.reference" in APP

def test_member_annual_goal_is_stored_per_member_and_year():
    assert "class MemberYearGoal(db.Model)" in APP
    assert '__tablename__ = "kikoba_member_year_goal"' in APP
    assert 'UniqueConstraint("member_id", "year", name="uq_member_year_goal")' in APP
    assert '@app.route("/my-year-goal", methods=["POST"])' in APP
    assert 'u.role != "Member"' in APP

def test_annual_goal_tracks_only_posted_share_and_social_transactions():
    assert 'Transaction.status=="Posted", Transaction.category.in_(["SHARE","SOCIAL"])' in APP
    assert "year_goal_actual" in DASH
    assert "year_goal_percent" in DASH
    assert "Save / update my goal" in DASH

def test_personalized_login_welcome_is_shown():
    assert "Mambo Vipi," in APP
    assert "Karibu Visionaries Kikoba" in APP
