from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
PAGE = (ROOT / "templates" / "cash_movements.html").read_text(encoding="utf-8")


def test_both_balance_alignment_modes_are_available():
    assert 'name="basis"' in PAGE
    assert 'value="cash"' in PAGE
    assert 'value="mkoba"' in PAGE
    assert "Use verified cash balance" in PAGE
    assert "Use calculated M-Koba balance" in PAGE


def test_cash_led_alignment_has_separate_mkoba_adjustment_model():
    assert "class MkobaBalanceAdjustment(db.Model)" in APP
    assert "MkobaBalanceAdjustment(" in APP
    assert "M-Koba net-fund balance, including separately disclosed cash-led alignments" in APP


def test_mkoba_led_alignment_posts_cash_movement():
    assert 'basis == "mkoba"' in APP
    assert 'category="Other adjustment"' in APP
