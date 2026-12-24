from pathlib import Path

APP = Path(__file__).resolve().parents[1] / "app.py"


def test_weekly_status_uses_allocated_period_and_legacy_payment_date_fallback():
    source = APP.read_text(encoding="utf-8")
    start = source.index('def contribution_weekly_status():')
    end = source.index('@app.route("/overdues")', start)
    route = source[start:end]
    assert 'outerjoin(ContributionPeriod, Transaction.period_id == ContributionPeriod.id)' in route
    assert 'ContributionPeriod.period == period' in route
    assert 'Transaction.transaction_date >= month_start' in route
    assert 'Transaction.transaction_date <= month_end' in route


def test_overdue_monthly_compliance_uses_allocated_period():
    source = APP.read_text(encoding="utf-8")
    start = source.index('def overdue_obligations(')
    end = source.index('\ndef overdue_member_summary', start)
    helper = source[start:end]
    assert 'outerjoin(ContributionPeriod, Transaction.period_id == ContributionPeriod.id)' in helper
    assert 'allocated_period = tx.period.period if tx.period else tx.transaction_date.strftime("%Y-%m")' in helper


def test_manual_receipt_saves_selected_contribution_period():
    source = APP.read_text(encoding="utf-8")
    assert 'period=(request.form.get("period") or d.strftime("%Y-%m")).strip()' in source
    assert 'period_id=cp.id' in source
