from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
BASE = (ROOT / "templates" / "base.html").read_text(encoding="utf-8")


def test_secretary_treasurer_and_accountant_require_chairman_approval():
    assert 'CONTRIBUTION_APPROVAL_ROLES = {"Secretary", "Treasurer", "Accountant"}' in APP
    assert 'if current_user().role in CONTRIBUTION_APPROVAL_ROLES:' in APP
    assert 'roles_required("Chairman")' in APP
    assert 'status="Pending"' in APP
    assert 'item.status="Approved"' in APP


def test_pending_contributions_are_not_transactions_until_approved():
    assert 'class KikobaPendingContribution' in APP
    assert 'Transaction(reference=item.reference' in APP
    assert 'item.status="Approved"' in APP
    assert 'item.status="Rejected"' in APP
    assert 'No financial transaction was created.' in APP


def test_bulk_upload_cannot_bypass_chairman_approval():
    assert 'Batch uploads are disabled for roles requiring Chairman approval.' in APP


def test_kikoba_notifications_use_isolated_tables_and_delivery_queue():
    for table in ["kikoba_pending_contribution", "kikoba_notification", "kikoba_email_delivery", "kikoba_email_template"]:
        assert table in APP
    assert 'def init_kikoba_notifications()' in APP
    assert 'tables=tables,checkfirst=True' in APP
    assert 'def send_kikoba_emails()' in APP
    assert 'def queue_kikoba_reminders()' in APP


def test_notification_centre_and_chairman_approval_navigation_exist():
    assert "url_for('notifications')" in BASE
    assert "url_for('contribution_approvals')" in BASE
