from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/"app.py").read_text(encoding="utf-8")
PAGE=(ROOT/"templates"/"clear_loans.html").read_text(encoding="utf-8")
BASE=(ROOT/"templates"/"base.html").read_text(encoding="utf-8")
def test_admin_clear_loans_route_and_confirm_phrase():
    assert '@app.route("/admin/clear-loans", methods=["GET", "POST"])' in APP
    assert 'CLEAR ALL LOAN RECORDS' in APP and 'roles_required("Administrator")' in APP
def test_clear_loans_preserves_nonloan_records():
    route=APP[APP.index('def clear_loans():'):APP.index('@app.route("/admin/reset-operational-data"') ]
    assert 'OpeningBalance.loan_principal' in route and 'OpeningBalance.loan_interest' in route
    assert 'Transaction.loan_id.isnot(None)' in route
    assert 'Member.query' not in route and 'User.query' not in route
    assert 'external' in route and 'db.session.rollback()' in route
def test_clear_loans_ui_explains_scope_and_is_linked():
    assert 'contribution transactions' in PAGE.lower()
    assert 'other web services' in PAGE.lower()
    assert "url_for('clear_loans')" in BASE
