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


def test_templates_page_is_system_generated_and_read_only():
    assert '@app.route("/notifications/email-templates")' in APP
    assert 'ensure_kikoba_email_templates(); db.session.commit()' in APP
    assert 'Add / update template' not in (ROOT/'templates'/'email_templates.html').read_text(encoding='utf-8')
    assert 'Automatically generated templates' in (ROOT/'templates'/'email_templates.html').read_text(encoding='utf-8')


def test_user_control_owns_user_email_settings():
    assert 'def users()' in APP
    assert 'action == "update_email"' in APP
    assert 'KikobaNotificationRecipient(target_type="user"' in APP
    users_page=(ROOT/'templates'/'users.html').read_text(encoding='utf-8')
    for term in ['name="email"','name="verified"','name="enabled"','name="categories"','Save email settings']:
        assert term in users_page


def test_member_notifications_can_use_linked_user_email_settings():
    assert 'linked_user = User.query.filter_by(member_id=target_id, active=True)' in APP
    assert 'target_type="user",target_id=linked_user.id' in APP
