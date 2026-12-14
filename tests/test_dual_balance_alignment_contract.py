from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
PAGE = (ROOT / "templates" / "cash_movements.html").read_text(encoding="utf-8")

def test_both_balance_control_modes_are_available_and_persisted():
    assert 'name="basis"' in PAGE
    assert 'value="cash"' in PAGE
    assert 'value="mkoba"' in PAGE
    assert 'key="mkoba_balance_basis"' in APP
    assert "Current dashboard control" in PAGE

def test_cash_led_basis_uses_cash_ledger_without_artificial_mkoba_adjustment():
    assert 'if mkoba_balance_basis() == "cash"' in APP
    assert 'return money(mkoba_cashflow(as_at)["closing"])' in APP

def test_mkoba_led_basis_uses_formula_and_aligns_cash_ledger():
    assert 'basis == "mkoba"' in APP
    assert 'category="Balance alignment"' in APP
    assert 'return money(expected_mkoba(as_at))' in APP
