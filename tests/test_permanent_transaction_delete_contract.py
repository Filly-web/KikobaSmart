from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text()
REPORTS = (ROOT / "templates" / "reports.html").read_text()


def test_transaction_reverse_route_permanently_deletes_without_creating_reversal():
    start = APP.index('def reverse_transaction(tid):')
    end = APP.index('@app.route("/admin/clear-monthly-entries"', start)
    route = APP[start:end]
    assert "db.session.delete(row)" in route
    assert 'txn_type="Reversal"' not in route
    assert 'status="Reversal"' not in route
    assert "Transaction permanently deleted" in route


def test_loan_repayment_delete_restores_installment_allocations():
    start = APP.index('def reverse_transaction(tid):')
    end = APP.index('@app.route("/admin/clear-monthly-entries"', start)
    route = APP[start:end]
    assert '"LOAN_PRINCIPAL", "LOAN_INTEREST"' in route
    assert 'principal_paid' in route and 'interest_paid' in route
    assert "loan_outstanding(loan)" in route
    assert "loan.status=" in route


def test_reports_offer_confirmed_permanent_delete_not_reversal_reason():
    assert "Delete permanently" in REPORTS
    assert "PERMANENTLY DELETE" in REPORTS
    assert 'name="reason"' not in REPORTS
