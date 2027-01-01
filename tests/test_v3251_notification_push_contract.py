from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = (ROOT / "app.py").read_text(encoding="utf-8")
EMAIL_MANAGEMENT = (ROOT / "templates" / "email_management.html").read_text(encoding="utf-8")
USERS = (ROOT / "templates" / "users.html").read_text(encoding="utf-8")


def test_reminder_worker_is_separate_and_authenticated():
    assert '@app.route("/internal/reminder-worker", methods=["POST"])' in APP
    assert 'KIKOBA_REMINDER_WORKER_TOKEN' in APP
    assert '"Reminder worker token is not configured"}, 503' in APP
    assert '"Unauthorized"}, 401' in APP
    assert 'generate_kikoba_reminders(source="cron-job.org")' in APP


def test_email_worker_and_cli_generation_are_preserved():
    assert '@app.route("/internal/email-worker", methods=["POST"])' in APP
    assert 'KIKOBA_EMAIL_WORKER_TOKEN' in APP
    assert '@app.cli.command("queue-kikoba-reminders")' in APP
    assert 'generate_kikoba_reminders(source="flask-cli")' in APP


def test_in_app_notifications_do_not_prove_email_delivery():
    assert 'KikobaEmailDelivery.status.in_(["Queued","Sending","Sent"])' in APP
    assert 'in_app=False' in APP
    assert '"Duplicate notification prevention"' in APP


def test_notification_categories_are_available_without_migration_of_preferences():
    categories = ["Overdue reminder", "Overdue contribution", "Loan repayment reminder",
                  "Loan repayment receipt", "Contribution", "Approval", "Monthly statement",
                  "Administrator report", "Announcement", "General"]
    for category in categories:
        assert category in EMAIL_MANAGEMENT
        assert category in APP or category in USERS


def test_generation_history_is_kikoba_scoped_and_visible_to_admins():
    assert '__tablename__ = "kikoba_notification_push_run"' in APP
    assert 'KikobaNotificationPushRun.__table__' in APP
    assert 'runs=KikobaNotificationPushRun.query' in APP
    assert "Automatic notification generation history" in (ROOT / "templates" / "email_logs.html").read_text(encoding="utf-8")
