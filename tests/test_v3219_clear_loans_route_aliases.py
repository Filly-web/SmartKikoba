from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/"app.py").read_text(encoding="utf-8")
BASE=(ROOT/"templates"/"base.html").read_text(encoding="utf-8")
DASH=(ROOT/"templates"/"dashboard.html").read_text(encoding="utf-8")
def test_clear_loans_has_three_route_entry_points():
    assert '@app.route("/admin/clear-loans", methods=["GET", "POST"])' in APP
    assert '@app.route("/admin/loans/clear", methods=["GET", "POST"])' in APP
    assert '@app.route("/clear-loans", methods=["GET", "POST"])' in APP
    assert '@roles_required("Administrator")' in APP[APP.index('def clear_loans():')-100:APP.index('def clear_loans():')]
def test_clear_loans_is_reachable_from_admin_ui():
    assert "url_for('clear_loans')" in BASE
    assert "url_for('clear_loans')" in DASH
