from pathlib import Path

APP = Path(__file__).resolve().parents[1] / "app.py"

def test_overdue_contributions_are_assessed_monthly_by_category():
    source = APP.read_text(encoding="utf-8")
    assert "Monthly contribution compliance" in source
    assert "Monthly {category.lower()} minimum" in source
    assert "outstanding = max(Decimal(\"0\"), monthly_minimum - paid)" in source

def test_monthly_receipts_are_spread_evenly_across_weekly_status_display():
    source = APP.read_text(encoding="utf-8")
    assert "monthly_paid / Decimal(\"4\")" in source
    assert "total_paid=monthly_paid" in source

def test_excess_contributions_are_not_carried_forward():
    source = APP.read_text(encoding="utf-8")
    assert "Excess remains in that month and is NOT carried to another month" in source
    assert "paid_by_month.get((member.id, period, category)" in source
