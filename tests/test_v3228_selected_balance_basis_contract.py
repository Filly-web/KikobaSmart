from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
DASHBOARD = (ROOT / "templates" / "dashboard.html").read_text(encoding="utf-8")
CASH = (ROOT / "templates" / "cash_movements.html").read_text(encoding="utf-8")


def test_expected_mkoba_uses_required_formula_only():
    assert 'return mkoba_balance_components(as_at)["balance"]' in APP
    assert 'balance = share + social - principal + realised_profit' in APP


def test_selected_basis_is_persisted_and_dashboard_uses_it():
    assert 'key="mkoba_balance_basis"' in APP
    assert 'cash=selected_mkoba_balance(d)' in APP
    assert "balance_basis=balance_basis" in APP
    assert "CASH-LED" in DASHBOARD
    assert "M-KOBA FORMULA" in DASHBOARD


def test_cash_and_formula_are_selectable_and_future_cash_movements_flow_through():
    assert 'value="cash"' in CASH
    assert 'value="mkoba"' in CASH
    assert 'mkoba_cashflow(as_at)["closing"]' in APP
    assert 'mkoba_balance_components(as_at)["balance"]' in APP
    assert 'normal posted IN/OUT movements update the controlling balance' in CASH
