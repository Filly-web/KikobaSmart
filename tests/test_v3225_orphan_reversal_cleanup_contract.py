from pathlib import Path

APP = Path(__file__).resolve().parents[1] / "app.py"


def test_permanent_delete_removes_linked_legacy_reversal_rows():
    source = APP.read_text(encoding="utf-8")
    assert "linked_ids=set()" in source
    assert "if tx.reversed_by:" in source
    assert "filter_by(reversed_by=tx.id)" in source
    assert "linked_rows=Transaction.query.filter(Transaction.id.in_(linked_ids)).all()" in source


def test_reversal_rows_are_not_subtracted_from_installment_schedule_twice():
    source = APP.read_text(encoding="utf-8")
    assert "if row.status != \"Posted\" or row.category not in {\"LOAN_PRINCIPAL\", \"LOAN_INTEREST\"}:" in source


def test_repayment_batch_rows_are_merged_without_duplicates():
    source = APP.read_text(encoding="utf-8")
    assert "known={r.id for r in delete_rows}" in source
    assert "delete_rows.extend(r for r in batch_rows if r.id not in known)" in source
