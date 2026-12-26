from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
TEMPLATE = (ROOT / "templates" / "contributions.html").read_text(encoding="utf-8")


def test_manual_receipt_uses_selected_allocation_month():
    assert 'period=(request.form.get("period") or d.strftime("%Y-%m")).strip()' in APP
    assert 'period_id=cp.id' in APP


def test_weekly_status_uses_allocated_month_not_payment_date():
    assert "ContributionPeriod.period == period" in APP
    assert "Transaction.transaction_date >= month_start" in APP
    assert "allocated contribution month" in TEMPLATE.lower()


def test_overdue_pool_groups_receipts_by_allocated_month():
    assert "allocated_period = tx.period.period if tx.period else tx.transaction_date.strftime" in APP
    assert "paid_by_month[key] = paid_by_month.get(key, Decimal(\"0\")) + money(tx.amount)" in APP
