from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
TEMPLATE = (ROOT / "templates" / "loan_reconciliation.html").read_text(encoding="utf-8")

def test_reconciliation_includes_every_loan_not_only_exception_rows():
    assert 'for loan in Loan.query.order_by(Loan.loan_no).all()' in APP
    assert 'output.append({"loan":loan' in APP
    assert 'if differences or unassigned' not in APP

def test_reconciliation_compares_disbursement_and_net_outstanding():
    assert 'Transaction.category.in_(["LOAN_DISBURSEMENT","LOAN_PRINCIPAL","LOAN_INTEREST"])' in APP
    assert 'Transaction.status.in_(["Posted","Reversal"])' in APP
    assert 'ledger_outstanding=max(disbursement-ledger_principal_paid' in APP
    assert 'outstanding_principal_mismatch' in APP
    assert 'disbursement_mismatch' in APP

def test_reconciliation_page_is_diagnostic_without_repair_button():
    assert 'Repair schedule' not in TEMPLATE
    assert 'This page is diagnostic only' in TEMPLATE
    assert 'item.ledger_outstanding' in TEMPLATE
