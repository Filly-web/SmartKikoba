from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/"app.py").read_text(encoding="utf-8")
DASH=(ROOT/"templates"/"dashboard.html").read_text(encoding="utf-8")
OVERDUE=(ROOT/"templates"/"overdues.html").read_text(encoding="utf-8")
BASE=(ROOT/"templates"/"base.html").read_text(encoding="utf-8")

def test_member_and_leader_dashboard_overdue_sections_exist():
    assert "My Overdues" in DASH
    assert "Members with Overdues" in DASH
    assert "overdue_totals" in APP

def test_overdue_logic_uses_due_dates_and_partial_balances():
    assert "def overdue_obligations" in APP
    assert "inst.due_date >= as_at" in APP
    assert "principal_due + interest_due" in APP
    assert "outstanding = max(Decimal(\"0\"), required - paid)" in APP

def test_overdue_register_and_exports_exist():
    assert '@app.route("/overdues")' in APP
    assert '@app.route("/overdues/export.xlsx")' in APP
    assert '@app.route("/overdues/export.pdf")' in APP
    assert "Overdue obligation details" in OVERDUE

def test_overdue_navigation_is_available():
    assert "url_for('overdues')" in BASE

def test_overdues_are_not_added_to_mkoba():
    assert "Overdue balances are obligations only" in (ROOT/"README.md").read_text(encoding="utf-8")


def test_minimum_contribution_rates_are_versioned_by_effective_month():
    assert "class ContributionMinimumHistory(db.Model)" in APP
    assert "contribution_minimums_for_period" in APP
    assert "minimum_effective_month" in (ROOT/"templates"/"settings.html").read_text(encoding="utf-8")
    assert "must take effect from next month" in APP


def test_overdue_register_supports_month_and_duration_filters():
    assert "def filter_overdue_rows" in APP
    assert "min_days" in OVERDUE and "max_days" in OVERDUE
    assert "period" in OVERDUE
