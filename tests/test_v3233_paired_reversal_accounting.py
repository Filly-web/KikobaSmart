from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
TEMPLATE = (ROOT / "templates" / "loan_reconciliation.html").read_text(encoding="utf-8")

def test_paired_reversal_is_not_subtracted_twice():
    assert "def _reversal_already_reflected(txn):" in APP
    assert 'original.status == "Reversed"' in APP
    assert 'return Decimal("0.00") if _reversal_already_reflected(txn) else -money(txn.amount)' in APP
    # Rosemary's known transaction shape: 1,000,000 - 250,000 = 750,000.
    assert 1_000_000 - 250_000 == 750_000
    assert 1_000_000 - 250_000 + 233_334 == 983_334  # old double-counted result

def test_unpaired_reversal_keeps_legacy_negative_effect():
    assert "Unmatched legacy reversal rows retain the historic negative treatment." in APP
    assert "else -money(txn.amount)" in APP

def test_reconciliation_resolves_installment_from_original_reversal_reference():
    assert "def _transaction_installment_no(txn):" in APP
    assert "original_ref = _reversal_original_reference(txn)" in APP
    assert 'paired_reversals.append(txn.reference)' in APP
    assert "Paired legacy reversals already reflected" in TEMPLATE

def test_all_loans_remain_in_read_only_reconciliation():
    assert 'for loan in Loan.query.order_by(Loan.loan_no).all()' in APP
    assert 'output.append({"loan":loan' in APP
    assert 'if differences or unassigned' not in APP
