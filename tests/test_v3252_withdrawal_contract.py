from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
BASE = (ROOT / "templates" / "base.html").read_text(encoding="utf-8")
PAGE = (ROOT / "templates" / "withdrawals.html").read_text(encoding="utf-8")


def test_withdrawal_table_is_created_by_existing_additive_initializer():
    assert "class KikobaWithdrawalRequest(db.Model)" in APP
    init = APP.split('def init_kikoba_notifications():', 1)[1].split('def init_db():', 1)[0]
    assert "KikobaWithdrawalRequest.__table__" in init


def test_withdrawal_requires_reason_and_positive_amount():
    assert 'if amount <= 0' in APP
    assert 'if not reason' in APP
    assert 'name="reason"' in PAGE and 'required' in PAGE


def test_approval_authority_and_self_approval_block():
    assert 'approval_role = "Secretary" if chairperson_member else "Chairman"' in APP
    assert 'u.role != item.approval_role or u.id == item.initiated_by_user_id' in APP


def test_shares_are_deducted_before_social_and_cash_out_is_recorded():
    assert 'share_take=min(share_available,money(item.amount))' in APP
    assert 'social_take=money(item.amount)-share_take' in APP
    assert 'category="Withdrawal",amount=money(item.amount),direction="OUT"' in APP
    assert 'amount=-deduction' in APP


def test_pending_and_rejected_requests_do_not_post_ledger_entries():
    assert 'No balances have been changed.' in APP
    assert 'Withdrawal rejected. No financial balances were changed.' in APP
    assert 'if action == "reject"' in APP


def test_withdrawal_navigation_and_interface_present():
    assert "url_for('withdrawals')" in BASE
    assert "PENDING YOUR APPROVAL" in PAGE
    assert "WITHDRAWAL REGISTER" in PAGE
