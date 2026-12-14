from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
TEMPLATE = (ROOT / "templates" / "loan_reconciliation.html").read_text(encoding="utf-8")
BASE = (ROOT / "templates" / "base.html").read_text(encoding="utf-8")


def test_admin_only_diagnostic_and_repair_routes_exist():
    assert '@app.route("/admin/loan-reconciliation")' in APP
    assert '@app.route("/admin/loan-reconciliation/<int:loan_id>/repair", methods=["POST"])' in APP
    assert 'def loan_reconciliation()' in APP
    assert 'def repair_loan_reconciliation(loan_id)' in APP
    assert 'roles_required("Administrator")' in APP


def test_repair_uses_posted_ledger_and_blocks_unmapped_rows():
    assert 'Transaction.query.filter_by(loan_id=loan.id,status="Posted")' in APP
    assert 'Cannot safely allocate' in APP
    assert 'inst.principal_paid=values["principal"]' in APP
    assert 'inst.interest_paid=values["interest"]' in APP


def test_diagnostic_is_linked_in_admin_navigation():
    assert "url_for('loan_reconciliation')" in BASE
    assert "Repair schedule" in TEMPLATE
    assert "The diagnostic does not change data" in TEMPLATE
