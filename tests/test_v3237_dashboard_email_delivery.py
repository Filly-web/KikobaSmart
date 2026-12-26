from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/'app.py').read_text(encoding='utf-8')
DASH=(ROOT/'templates'/'dashboard.html').read_text(encoding='utf-8')
LOGS=(ROOT/'templates'/'email_logs.html').read_text(encoding='utf-8')

def test_leader_dashboard_has_separate_group_and_individual_views():
    assert 'request.args.get("view", "individual")' in APP
    assert 'u.member_id if view == "individual" else None' in APP or 'scope_member_id = selected_member.id if selected_member else -1' in APP
    assert 'scope_member_id = selected_member.id if selected_member else -1' in APP
    assert 'scope_member_id = mid if mid else -1' in APP
    assert "Group Overview" in DASH and "Individual Overview" in DASH
    assert "Individual net position" in DASH

def test_individual_view_uses_member_scoped_financial_calculations():
    assert 't=totals(d,scope_member_id)' in APP
    assert 'mkoba_balance_components(d, scope_member_id)' in APP
    assert 'overdue_obligations(d, scope_member_id)' in APP

def test_yahoo_smtp_requires_all_credentials_and_has_safe_diagnostic():
    assert 'def kikoba_smtp_status()' in APP
    assert '"SMTP_PASSWORD":os.getenv("SMTP_PASSWORD")' in APP
    assert 'check-kikoba-email-config' in APP
    assert 'Yahoo SMTP configuration is incomplete' in APP
    assert 'test-kikoba-email' in APP
    assert 'SMTP authentication and test-message submission succeeded' in APP
    assert 'Yahoo SMTP settings:' in LOGS
    assert 'test-kikoba-email' in LOGS
    assert 'In-app notifications can still appear as pushed while email remains undelivered.' in LOGS
