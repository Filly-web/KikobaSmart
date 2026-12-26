from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")


def test_event_notifications_are_queued_then_sent_after_business_commit():
    assert "immediate=False" in APP
    assert 'db.session.info.setdefault("kikoba_immediate_email_ids", []).append(delivery.id)' in APP
    assert "def deliver_immediate_kikoba_emails()" in APP
    assert "send_kikoba_delivery_ids(ids)" in APP
    # Important event paths invoke immediate delivery only after commit.
    for marker in [
        'flash("Contribution posted and allocated to the selected week(s).","success"); deliver_immediate_kikoba_emails();',
        'deliver_immediate_kikoba_emails(); flash("Contribution rejected',
        'deliver_immediate_kikoba_emails(); flash("Contribution approved',
        'deliver_immediate_kikoba_emails(); flash("Repayment allocated',
        'delivery_result=deliver_immediate_kikoba_emails(); flash("Announcement published',
    ]:
        assert marker in APP


def test_scheduled_reminders_remain_queued_for_cron_worker():
    assert '"Loan reminder",member_id=loan.member_id,target_url="/loans",email=True); queued+=1' in APP
    assert '"Overdue reminder",member_id=mid,target_url="/overdues",email=True); queued+=1' in APP
    assert '"Monthly statement",member_id=member.id,' in APP


def test_secure_post_worker_endpoint_and_cli_share_same_queue_processor():
    assert '@app.route("/internal/email-worker", methods=["POST"])' in APP
    assert 'os.getenv("KIKOBA_EMAIL_WORKER_TOKEN", "")' in APP
    assert 'secrets.compare_digest(supplied, "Bearer " + configured_token)' in APP
    assert "def process_kikoba_email_queue(limit=100):" in APP
    assert "return send_kikoba_delivery_ids(ids)" in APP
    assert 'result=process_kikoba_email_queue(100)' in APP
    assert '"status":"Sending"' in APP


def test_no_new_database_tables_or_migrations_added_for_worker_endpoint():
    assert "class KikobaEmailDelivery" in APP
    assert '"/internal/email-worker"' in APP
    assert "ALTER TABLE" not in APP[APP.index('def create_app()'):APP.index('def excel_send')]
