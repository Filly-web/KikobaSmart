from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
APP=(ROOT/'app.py').read_text(encoding='utf-8')
BASE=(ROOT/'templates'/'base.html').read_text(encoding='utf-8')
PAGE=(ROOT/'templates'/'email_management.html').read_text(encoding='utf-8')

def test_email_recipient_settings_are_in_a_kikoba_only_table():
    assert '__tablename__ = "kikoba_notification_recipient"' in APP
    assert 'class KikobaNotificationRecipient' in APP
    assert 'KikobaNotificationRecipient.__table__' in APP

def test_email_management_is_administrator_only():
    assert '@roles_required("Administrator")' in APP
    assert 'def notification_email_management()' in APP
    assert "notification_email_management" in BASE
    assert 'Email notification management' in PAGE

def test_admin_controls_email_address_verification_enablement_and_categories():
    for term in ['item.email=email','item.verified=','item.enabled=','item.categories_json=']:
        assert term in APP
    for term in ['name="email"','name="verified"','name="enabled"','name="categories"']:
        assert term in PAGE

def test_standard_templates_are_created_automatically_and_preserve_customizations():
    assert 'DEFAULT_KIKOBA_EMAIL_TEMPLATES' in APP
    assert 'def ensure_kikoba_email_templates()' in APP
    assert 'if not KikobaEmailTemplate.query.filter_by(template_key=key).first()' in APP
    assert 'ensure_kikoba_email_templates(); db.session.commit()' in APP
