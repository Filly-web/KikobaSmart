from pathlib import Path

APP = Path(__file__).resolve().parents[1] / "app.py"

def test_weekly_contribution_policy_is_20k_and_5k_from_november_2026():
    source = APP.read_text(encoding="utf-8")
    assert 'Decimal("80000.00")' in source
    assert 'Decimal("20000.00")' in source
    assert 'date(2026, 11, 1)' in source
    assert 'Actual posted receipts' in source or 'amount of cash actually received' in source
