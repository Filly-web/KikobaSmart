import os, secrets, csv, io, hashlib, re, json, smtplib, ssl, html, threading
from datetime import datetime, date, timedelta
from calendar import monthrange
from decimal import Decimal, ROUND_HALF_UP
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from flask_migrate import Migrate
from werkzeug.security import generate_password_hash, check_password_hash
from sqlalchemy import func, and_, or_, inspect, text
from openpyxl import Workbook, load_workbook
from reportlab.lib.pagesizes import A4
from email.message import EmailMessage
from reportlab.pdfgen import canvas
db = SQLAlchemy()
migrate = Migrate()
_REMINDER_GENERATION_LOCK = threading.Lock()
_REMINDER_ADVISORY_LOCK_KEY = 731925151
CUT_OFF = date(2026, 10, 31)
LOAN_SNAPSHOT_DATE = date(2026, 10, 30)
ROLES = ["Administrator", "Chairman", "Secretary", "Treasurer", "Accountant", "Member"]
CONTRIBUTION_APPROVAL_ROLES = {"Secretary", "Treasurer", "Accountant"}
CENT = Decimal("0.01")
def money(v):
    """Convert Excel/user-entered TZS values safely; blank, dash and comma formatting are supported."""
    if v is None:
        v = 0
    if isinstance(v, str):
        raw = v.strip()
        if raw in ("", "-"):
            v = 0
        else:
            raw = raw.replace(",", "").replace("TZS", "").replace("tzs", "").strip()
            if raw.startswith("(") and raw.endswith(")"):
                raw = "-" + raw[1:-1].strip()
            v = raw
    return Decimal(str(v)).quantize(CENT, rounding=ROUND_HALF_UP)
def fmt(v):
    return f"{money(v):,.2f}"
class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    full_name = db.Column(db.String(160), nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(30), nullable=False)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"))
    active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    def set_password(self, password): self.password_hash = generate_password_hash(password)
    def check_password(self, password): return check_password_hash(self.password_hash, password)
class Member(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    member_no = db.Column(db.String(30), unique=True, nullable=False)
    full_name = db.Column(db.String(160), nullable=False)
    phone = db.Column(db.String(40))
    email = db.Column(db.String(160))
    joined_on = db.Column(db.Date, default=CUT_OFF)
    active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
class ContributionPeriod(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    period = db.Column(db.String(7), unique=True, nullable=False)
    financial_year = db.Column(db.String(20), default="2026/2027")
    deadline_day = db.Column(db.Integer, default=30)
    minimum_amount = db.Column(db.Numeric(14,2), default=100000)
    share_pct = db.Column(db.Numeric(5,2), default=50)
    social_pct = db.Column(db.Numeric(5,2), default=50)
class Transaction(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    reference = db.Column(db.String(50), unique=True, nullable=False)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"))
    loan_id = db.Column(db.Integer, db.ForeignKey("loan.id"))
    period_id = db.Column(db.Integer, db.ForeignKey("contribution_period.id"))
    txn_type = db.Column(db.String(30), nullable=False)
    category = db.Column(db.String(40), nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    transaction_date = db.Column(db.Date, nullable=False)
    entry_date = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    description = db.Column(db.String(500))
    status = db.Column(db.String(20), default="Posted")
    reversed_by = db.Column(db.Integer, db.ForeignKey("transaction.id"))
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    member = db.relationship("Member", foreign_keys=[member_id])
    period = db.relationship("ContributionPeriod")
    def active(self): return self.status == "Posted"
class Loan(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    loan_no = db.Column(db.String(40), unique=True, nullable=False)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False)
    principal = db.Column(db.Numeric(14,2), nullable=False)
    rate = db.Column(db.Numeric(7,3), nullable=False)
    interest_total = db.Column(db.Numeric(14,2), nullable=False)
    installments = db.Column(db.Integer, nullable=False)
    first_due = db.Column(db.Date, nullable=False)
    disbursement_date = db.Column(db.Date, nullable=False)
    status = db.Column(db.String(20), default="Active")
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    member = db.relationship("Member")
    schedules = db.relationship("LoanInstallment", cascade="all, delete-orphan", order_by="LoanInstallment.installment_no")
class LoanApplication(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    application_no = db.Column(db.String(40), unique=True, nullable=False)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False)
    requested_amount = db.Column(db.Numeric(14,2), nullable=False)
    purpose = db.Column(db.String(1000), nullable=False)
    repayment_months = db.Column(db.Integer, nullable=False)
    preferred_network = db.Column(db.String(30), nullable=False)
    mobile_number = db.Column(db.String(40), nullable=False)
    preferred_first_due = db.Column(db.Date, nullable=False)
    status = db.Column(db.String(20), default="Pending", nullable=False)
    leader_notes = db.Column(db.String(1000))
    approved_amount = db.Column(db.Numeric(14,2))
    approved_rate = db.Column(db.Numeric(7,3))
    reviewed_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    submitted_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    reviewed_at = db.Column(db.DateTime)
    member = db.relationship("Member")

class KikobaRejectedLoanArchive(db.Model):
    """Kikoba-only immutable snapshot/audit record for safely purged rejected applications."""
    __tablename__ = "kikoba_rejected_loan_archive"
    id = db.Column(db.Integer, primary_key=True)
    original_application_id = db.Column(db.Integer, nullable=False, index=True)
    application_no = db.Column(db.String(40), nullable=False, index=True)
    member_id = db.Column(db.Integer, nullable=False, index=True)
    snapshot_json = db.Column(db.Text, nullable=False)
    archived_by_user_id = db.Column(db.Integer, nullable=False)
    archived_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    action = db.Column(db.String(30), nullable=False, default="PURGED_REJECTED_APPLICATION")

class LoanInstallment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    loan_id = db.Column(db.Integer, db.ForeignKey("loan.id"), nullable=False)
    installment_no = db.Column(db.Integer, nullable=False)
    due_date = db.Column(db.Date, nullable=False)
    principal_due = db.Column(db.Numeric(14,2), nullable=False)
    interest_due = db.Column(db.Numeric(14,2), nullable=False)
    principal_paid = db.Column(db.Numeric(14,2), default=0)
    interest_paid = db.Column(db.Numeric(14,2), default=0)
class LoanImportReview(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    workbook_hash = db.Column(db.String(64), nullable=False, index=True)
    filename = db.Column(db.String(255), nullable=False)
    findings = db.Column(db.Text, nullable=False)
    status = db.Column(db.String(20), default="Pending", nullable=False)
    prepared_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    reviewed_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    reviewed_at = db.Column(db.DateTime)

class OpeningBatch(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    batch_ref = db.Column(db.String(50), unique=True, nullable=False)
    opening_date = db.Column(db.Date, default=CUT_OFF)
    mpesa_opening = db.Column(db.Numeric(14,2), default=0)
    status = db.Column(db.String(20), default="Draft")
    prepared_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    approved_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    items = db.relationship("OpeningBalance", cascade="all, delete-orphan")
class OpeningBalance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    batch_id = db.Column(db.Integer, db.ForeignKey("opening_batch.id"), nullable=False)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False)
    share = db.Column(db.Numeric(14,2), default=0)
    social = db.Column(db.Numeric(14,2), default=0)
    penalty = db.Column(db.Numeric(14,2), default=0)
    loan_principal = db.Column(db.Numeric(14,2), default=0)
    loan_interest = db.Column(db.Numeric(14,2), default=0)
    adjustment = db.Column(db.Numeric(14,2), default=0)
    adjustment_description = db.Column(db.String(300))
    member = db.relationship("Member")
    __table_args__ = (db.UniqueConstraint("batch_id","member_id", name="uq_opening_member"),)
class MpesaReconciliation(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    recon_date = db.Column(db.Date, nullable=False)
    expected_balance = db.Column(db.Numeric(14,2), nullable=False)
    actual_balance = db.Column(db.Numeric(14,2), nullable=False)
    difference = db.Column(db.Numeric(14,2), nullable=False)
    explanation = db.Column(db.String(1000))
    status = db.Column(db.String(30), default="Unmatched")
    prepared_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    reviewed_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
class MkobaBalanceAdjustment(db.Model):
    """Transparent non-cash adjustment when verified cash is the controlling balance."""
    id = db.Column(db.Integer, primary_key=True)
    adjustment_date = db.Column(db.Date, nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    direction = db.Column(db.String(10), nullable=False)  # IN or OUT to M-Koba net position
    description = db.Column(db.String(500), nullable=False)
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class CashMovement(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    movement_date = db.Column(db.Date, nullable=False)
    category = db.Column(db.String(40), nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    direction = db.Column(db.String(10), nullable=False) # IN or OUT
    description = db.Column(db.String(500), nullable=False)
    status = db.Column(db.String(20), default="Posted")
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
class Setting(db.Model):
    key = db.Column(db.String(80), primary_key=True)
    value = db.Column(db.String(250), nullable=False)

class ContributionMinimumHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    effective_from = db.Column(db.Date, nullable=False, unique=True, index=True)
    minimum_share = db.Column(db.Numeric(14,2), nullable=False, default=50000)
    minimum_social = db.Column(db.Numeric(14,2), nullable=False, default=50000)
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

class MemberYearGoal(db.Model):
    """A member's voluntary annual SHARE + SOCIAL contribution target."""
    __tablename__ = "kikoba_member_year_goal"
    id = db.Column(db.Integer, primary_key=True)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id", ondelete="CASCADE"), nullable=False, index=True)
    year = db.Column(db.Integer, nullable=False, index=True)
    target_amount = db.Column(db.Numeric(14,2), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    member = db.relationship("Member")
    __table_args__ = (db.UniqueConstraint("member_id", "year", name="uq_member_year_goal"),)

class MonthlyContributionBatch(db.Model):
    """Idempotency register for uploaded monthly contribution workbooks."""
    __tablename__ = "kikoba_monthly_contribution_batch"
    id = db.Column(db.Integer, primary_key=True)
    batch_ref = db.Column(db.String(50), unique=True, nullable=False)
    period = db.Column(db.String(7), nullable=False, index=True)
    file_hash = db.Column(db.String(64), unique=True, nullable=False)
    row_count = db.Column(db.Integer, nullable=False, default=0)
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

class ContributionWeekAllocation(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    transaction_id = db.Column(db.Integer, db.ForeignKey("transaction.id", ondelete="CASCADE"), nullable=False, index=True)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False, index=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    category = db.Column(db.String(20), nullable=False)
    week_no = db.Column(db.Integer, nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    transaction = db.relationship("Transaction")
    member = db.relationship("Member")

class OpeningContributionAllocation(db.Model):
    """Month attribution of cumulative opening SHARE/SOCIAL balances; does not alter ledger cash."""
    __tablename__ = "kikoba_opening_contribution_allocation"
    id = db.Column(db.Integer, primary_key=True)
    opening_balance_id = db.Column(db.Integer, db.ForeignKey("opening_balance.id", ondelete="CASCADE"), nullable=False, index=True)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False, index=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    category = db.Column(db.String(20), nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    opening_balance = db.relationship("OpeningBalance")
    member = db.relationship("Member")

class PortalMessage(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sender_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    recipient_member_id = db.Column(db.Integer, db.ForeignKey("member.id"))
    subject = db.Column(db.String(180), nullable=False)
    body = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    sender = db.relationship("User")
    recipient_member = db.relationship("Member")


# Kikoba-only extension tables. Deliberately no foreign keys to existing/shared tables.
class KikobaPendingContribution(db.Model):
    __tablename__ = "kikoba_pending_contribution"
    id = db.Column(db.Integer, primary_key=True)
    member_id = db.Column(db.Integer, nullable=False, index=True)
    submitted_by_user_id = db.Column(db.Integer, nullable=False, index=True)
    category = db.Column(db.String(40), nullable=False)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    transaction_date = db.Column(db.Date, nullable=False)
    period = db.Column(db.String(7), nullable=False)
    description = db.Column(db.String(500))
    weeks_json = db.Column(db.Text, nullable=False, default="[]")
    reference = db.Column(db.String(80), nullable=False, unique=True)
    status = db.Column(db.String(20), nullable=False, default="Pending", index=True)
    reviewed_by_user_id = db.Column(db.Integer)
    reviewed_at = db.Column(db.DateTime)
    rejection_reason = db.Column(db.String(500))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    batch_ref = db.Column(db.String(80))

class KikobaNotification(db.Model):
    __tablename__ = "kikoba_notification"
    id = db.Column(db.Integer, primary_key=True)
    recipient_user_id = db.Column(db.Integer, index=True)
    recipient_member_id = db.Column(db.Integer, index=True)
    title = db.Column(db.String(180), nullable=False)
    body = db.Column(db.Text, nullable=False)
    category = db.Column(db.String(50), nullable=False, default="General")
    target_url = db.Column(db.String(500))
    is_read = db.Column(db.Boolean, nullable=False, default=False, index=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

class KikobaEmailDelivery(db.Model):
    __tablename__ = "kikoba_email_delivery"
    id = db.Column(db.Integer, primary_key=True)
    recipient_email = db.Column(db.String(320), nullable=False, index=True)
    subject = db.Column(db.String(250), nullable=False)
    body = db.Column(db.Text, nullable=False)
    category = db.Column(db.String(50), nullable=False, default="General")
    status = db.Column(db.String(20), nullable=False, default="Queued", index=True)
    attempts = db.Column(db.Integer, nullable=False, default=0)
    last_error = db.Column(db.Text)
    sent_at = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

class KikobaNotificationRecipient(db.Model):
    __tablename__ = "kikoba_notification_recipient"
    id = db.Column(db.Integer, primary_key=True)
    target_type = db.Column(db.String(12), nullable=False)  # member or user
    target_id = db.Column(db.Integer, nullable=False, index=True)
    email = db.Column(db.String(320), nullable=False)
    verified = db.Column(db.Boolean, nullable=False, default=False)
    enabled = db.Column(db.Boolean, nullable=False, default=True)
    categories_json = db.Column(db.Text, nullable=False, default='["all"]')
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    __table_args__ = (db.UniqueConstraint("target_type", "target_id", name="uq_kikoba_notification_recipient"),)

class KikobaNotificationPushRun(db.Model):
    __tablename__ = "kikoba_notification_push_run"
    id = db.Column(db.Integer, primary_key=True)
    source = db.Column(db.String(30), nullable=False, default="automatic")
    status = db.Column(db.String(20), nullable=False, default="Success")
    candidates_found = db.Column(db.Integer, nullable=False, default=0)
    notifications_created = db.Column(db.Integer, nullable=False, default=0)
    emails_queued = db.Column(db.Integer, nullable=False, default=0)
    skipped_recipients = db.Column(db.Integer, nullable=False, default=0)
    duplicate_suppressed = db.Column(db.Integer, nullable=False, default=0)
    details_json = db.Column(db.Text, nullable=False, default="[]")
    started_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    completed_at = db.Column(db.DateTime)

class KikobaWithdrawalRequest(db.Model):
    """Withdrawal request; ledger is affected only after authorised approval."""
    __tablename__ = "kikoba_withdrawal_request"
    id = db.Column(db.Integer, primary_key=True)
    reference = db.Column(db.String(50), unique=True, nullable=False, index=True)
    member_id = db.Column(db.Integer, db.ForeignKey("member.id"), nullable=False, index=True)
    amount = db.Column(db.Numeric(14,2), nullable=False)
    reason = db.Column(db.String(1000), nullable=False)
    initiated_by_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    approval_role = db.Column(db.String(30), nullable=False)
    status = db.Column(db.String(20), nullable=False, default="Pending", index=True)
    share_deduction = db.Column(db.Numeric(14,2))
    social_deduction = db.Column(db.Numeric(14,2))
    reviewed_by_user_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    reviewed_at = db.Column(db.DateTime)
    rejection_reason = db.Column(db.String(1000))
    transaction_id = db.Column(db.Integer, db.ForeignKey("transaction.id"))
    cash_movement_id = db.Column(db.Integer, db.ForeignKey("cash_movement.id"))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    member = db.relationship("Member")
    initiator = db.relationship("User", foreign_keys=[initiated_by_user_id])
    reviewer = db.relationship("User", foreign_keys=[reviewed_by_user_id])

class KikobaEmailTemplate(db.Model):
    __tablename__ = "kikoba_email_template"
    id = db.Column(db.Integer, primary_key=True)
    template_key = db.Column(db.String(80), unique=True, nullable=False)
    subject = db.Column(db.String(250), nullable=False)
    body = db.Column(db.Text, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)

DEFAULT_KIKOBA_EMAIL_TEMPLATES = {
    "contribution_confirmation": ("Contribution received - {member_name}", "Hello {member_name},\n\nYour {category} contribution of TZS {amount} was recorded on {date}. Reference: {reference}."),
    "contribution_approval_request": ("Contribution awaiting Chairman approval", "A {category} contribution of TZS {amount} for {member_name} was submitted by {submitter}. Please review it in Kikoba Smart."),
    "contribution_approved": ("Contribution approved - {member_name}", "Hello {member_name},\n\nYour {category} contribution of TZS {amount} dated {date} has been approved. Reference: {reference}."),
    "contribution_rejected": ("Contribution not approved", "Your submitted contribution of TZS {amount} was not approved. {reason}"),
    "loan_repayment_receipt": ("Loan repayment receipt - {member_name}", "Hello {member_name},\n\nYour loan repayment of TZS {amount} was recorded. Loan reference: {loan_reference}."),
    "loan_repayment_reminder": ("Loan repayment reminder - {member_name}", "Hello {member_name},\n\nYour loan instalment of TZS {amount} is {due_label}. Due date: {due_date}."),
    "overdue_contribution": ("Overdue contribution reminder - {member_name}", "Hello {member_name},\n\nOur records show an outstanding contribution. Please contact the administration for details."),
    "monthly_statement": ("Your monthly contribution statement - {member_name}", "Hello {member_name},\n\nYour contribution statement for {period} is ready. Sign in to Kikoba Smart to view it."),
    "administrator_report": ("Monthly group contribution report", "The consolidated contribution report for {period} is ready in Kikoba Smart."),
    "announcement": ("Kikoba Smart announcement", "{message}"),
}

def ensure_kikoba_email_templates():
    for key, (subject, body) in DEFAULT_KIKOBA_EMAIL_TEMPLATES.items():
        if not KikobaEmailTemplate.query.filter_by(template_key=key).first():
            db.session.add(KikobaEmailTemplate(template_key=key, subject=subject, body=body))
    db.session.flush()

def _notification_email(target_type, target_id):
    setting=KikobaNotificationRecipient.query.filter_by(target_type=target_type,target_id=target_id).first()
    # Prefer an eligible member-specific address. If it is missing, disabled or
    # unverified, fall back to the verified address on the linked active login.
    if setting and setting.enabled and setting.verified and setting.email:
        return setting, setting.email
    if target_type == "member":
        linked_users=User.query.filter_by(member_id=target_id, active=True).order_by(User.id).all()
        for linked_user in linked_users:
            linked_setting=KikobaNotificationRecipient.query.filter_by(target_type="user",target_id=linked_user.id).first()
            if linked_setting and linked_setting.enabled and linked_setting.verified and linked_setting.email:
                return linked_setting, linked_setting.email
    return None, None

def kikoba_notify(title, body, category="General", member_id=None, user_id=None, target_url=None, email=True, template_key=None, template_data=None, immediate=False, force_email=False, in_app=True):
    outcome={"notification_created":False,"email_queued":False,"skip_reason":None,"delivery_id":None}
    if in_app and (user_id or member_id):
        db.session.add(KikobaNotification(recipient_user_id=user_id, recipient_member_id=member_id,
            title=title, body=body, category=category, target_url=target_url))
        outcome["notification_created"]=True
    if not email:
        outcome["skip_reason"]="Email generation disabled for this notification"
        return outcome
    target_type, target_id = ("member", member_id) if member_id else (("user", user_id) if user_id else (None, None))
    if not target_type:
        outcome["skip_reason"]="No notification recipient was specified"
        return outcome
    setting, address = _notification_email(target_type, target_id)
    if not address:
        raw=KikobaNotificationRecipient.query.filter_by(target_type=target_type,target_id=target_id).first()
        if raw and not raw.email:
            reason="Missing email address"
        elif raw and not raw.verified:
            reason="Unverified email address"
        elif raw and not raw.enabled:
            reason="Email notifications disabled"
        else:
            reason="No verified and enabled email address is configured"
        outcome["skip_reason"]=reason
        return outcome
    if setting.categories_json:
        try: categories=json.loads(setting.categories_json)
        except Exception: categories=["all"]
        # Accept legacy category labels without rewriting users' saved preferences.
        aliases={"Loan reminder":"Loan repayment reminder", "Overdue loan reminder":"Overdue reminder", "Overdue contribution reminder":"Overdue contribution"}
        normalized={aliases.get(str(c),str(c)) for c in categories}
        if not force_email and "all" not in normalized and category not in normalized:
            outcome["skip_reason"]=f"Notification category excluded by recipient preferences: {category}"
            return outcome
    subject, email_body = title, body
    if template_key:
        tpl=KikobaEmailTemplate.query.filter_by(template_key=template_key).first()
        if tpl:
            class SafeValues(dict):
                def __missing__(self, key): return ""
            values=SafeValues(template_data or {})
            subject=tpl.subject.format_map(values)
            email_body=tpl.body.format_map(values)
    if target_url and os.getenv("APP_BASE_URL"):
        email_body += "\n\nOpen Kikoba Smart: " + os.getenv("APP_BASE_URL").rstrip("/") + target_url
    # Scheduled-notification idempotency only. Do not suppress immediate
    # transaction receipts, contribution confirmations or approval events.
    scheduled_categories={"Overdue reminder","Overdue contribution","Loan repayment reminder","Monthly statement","Administrator report"}
    if category in scheduled_categories:
        recent=KikobaEmailDelivery.query.filter_by(recipient_email=address,category=category,subject=subject).filter(
            KikobaEmailDelivery.status.in_(["Queued","Sending","Sent"]),
            KikobaEmailDelivery.created_at>=datetime.utcnow()-timedelta(hours=48)).first()
        if recent:
            outcome["skip_reason"]="Duplicate notification prevention"
            return outcome
    delivery = KikobaEmailDelivery(recipient_email=address, subject=subject, body=email_body, category=category)
    db.session.add(delivery); db.session.flush()
    outcome.update({"email_queued":True,"delivery_id":delivery.id})
    if immediate:
        db.session.info.setdefault("kikoba_immediate_email_ids", []).append(delivery.id)
    return outcome

def current_user():
    uid = session.get("user_id")
    return db.session.get(User, uid) if uid else None
def login_required(fn):
    @wraps(fn)
    def wrap(*a, **kw):
        if not current_user(): return redirect(url_for("login"))
        return fn(*a, **kw)
    return wrap
def roles_required(*roles):
    def deco(fn):
        @wraps(fn)
        def wrap(*a, **kw):
            u=current_user()
            if not u: return redirect(url_for("login"))
            if u.role not in roles: abort(403)
            return fn(*a, **kw)
        return wrap
    return deco
def txn_query(as_at=None, member_id=None):
    q=Transaction.query.filter_by(status="Posted")
    if as_at: q=q.filter(Transaction.transaction_date <= as_at)
    if member_id: q=q.filter_by(member_id=member_id)
    return q
def opening_position(member_id=None, snapshot=None):
    """Return balances from one applicable approved opening batch, never sum snapshots."""
    if not snapshot:
        return {k: Decimal("0") for k in ["share", "social", "penalty", "loan_principal", "loan_interest", "adjustment"]}
    q=OpeningBalance.query.filter_by(batch_id=snapshot.id)
    if member_id: q=q.filter(OpeningBalance.member_id==member_id)
    rows=q.all()
    return {k:sum((money(getattr(x,k)) for x in rows), Decimal("0")) for k in ["share","social","penalty","loan_principal","loan_interest","adjustment"]}
def totals(as_at=None, member_id=None):
    """Opening position plus transactions posted after that snapshot through as_at."""
    report_date = as_at or date.today()
    snapshot = mkoba_snapshot(report_date)
    op=opening_position(member_id, snapshot)
    data={k:op.get(k,Decimal("0")) for k in op}
    q = txn_query(report_date, member_id)
    # Opening balances already include all member balances through the snapshot date.
    # Only later transactions should move dashboard balances; otherwise history is
    # counted twice and the snapshot can mask the November activity.
    if snapshot:
        q = q.filter(Transaction.transaction_date > snapshot.opening_date)
    for t in q.all():
        if t.category=="SHARE": data["share"] += money(t.amount)
        elif t.category=="SOCIAL": data["social"] += money(t.amount)
        elif t.category=="PENALTY": data["social"] += money(t.amount); data["penalty"] += money(t.amount)
        elif t.category=="LOAN_DISBURSEMENT":
            data["loan_principal"] += money(t.amount)
            linked_loan=db.session.get(Loan,t.loan_id) if t.loan_id else None
            if linked_loan: data["loan_interest"] += money(linked_loan.interest_total)
        elif t.category=="LOAN_PRINCIPAL": data["loan_principal"] -= money(t.amount)
        elif t.category=="LOAN_INTEREST": data["loan_interest"] -= money(t.amount)
    return data
def loan_outstanding(loan):
    p=money(loan.principal); i=money(loan.interest_total)
    for inst in loan.schedules:
        p -= money(inst.principal_paid); i -= money(inst.interest_paid)
    return max(p,Decimal("0")), max(i,Decimal("0"))
def add_months(d, months):
    month_index=d.month-1+months
    year=d.year+month_index//12
    month=month_index%12+1
    return date(year,month,min(d.day,monthrange(year,month)[1]))
def build_schedule(loan):
    principal=money(loan.principal)
    interest=money(loan.interest_total)
    base=(principal/Decimal(loan.installments)).quantize(CENT, rounding=ROUND_HALF_UP)
    allocated=Decimal("0")
    for n in range(1,loan.installments+1):
        pr=base if n<loan.installments else principal-allocated
        allocated += pr
        due=add_months(loan.first_due,n-1)
        db.session.add(LoanInstallment(loan_id=loan.id, installment_no=n, due_date=due,
            principal_due=pr, interest_due=interest if n==1 else 0))
def apply_repayment(loan, amount, txn_date, reference, actor):
    amount=money(amount)
    remaining=amount
    if amount <= 0: raise ValueError("Repayment must be greater than zero.")
    p_out,i_out=loan_outstanding(loan)
    if amount > p_out+i_out: raise ValueError("Repayment exceeds outstanding loan balance.")
    for idx, inst in enumerate(loan.schedules, start=1):
        oi=money(inst.interest_due)-money(inst.interest_paid)
        op=money(inst.principal_due)-money(inst.principal_paid)
        x=min(remaining,oi)
        if x:
            inst.interest_paid=money(inst.interest_paid)+x
            db.session.add(Transaction(reference=f"{reference}-I-{idx:03d}",member_id=loan.member_id,loan_id=loan.id,
                txn_type="Receipt",category="LOAN_INTEREST",amount=x,transaction_date=txn_date,
                description=f"Loan interest received; instalment {idx}",created_by=actor))
            remaining-=x
        x=min(remaining,op)
        if x:
            inst.principal_paid=money(inst.principal_paid)+x
            db.session.add(Transaction(reference=f"{reference}-P-{idx:03d}",member_id=loan.member_id,loan_id=loan.id,
                txn_type="Receipt",category="LOAN_PRINCIPAL",amount=x,transaction_date=txn_date,
                description=f"Loan principal repaid; instalment {idx}",created_by=actor))
            remaining-=x
        if remaining<=0: break
    return amount
def contribution_minimums_for_period(period_start):
    """Weekly policy: SHARE TZS 20,000 and SOCIAL TZS 5,000.

    Applies consistently to all contribution-obligation periods from Nov-2026,
    including prior and current months. This changes assessed weekly obligations,
    not the amount of cash actually received and posted in historical transactions.
    Pre-Nov-2026 opening balances remain governed by the approved opening batch.
    """
    if period_start >= date(2026, 11, 1):
        return {"SHARE": Decimal("80000.00"), "SOCIAL": Decimal("20000.00")}
    history = (ContributionMinimumHistory.query
        .filter(ContributionMinimumHistory.effective_from <= period_start)
        .order_by(ContributionMinimumHistory.effective_from.desc()).first())
    if history:
        return {"SHARE": money(history.minimum_share), "SOCIAL": money(history.minimum_social)}
    share = Setting.query.filter_by(key="minimum_share").first()
    social = Setting.query.filter_by(key="minimum_social").first()
    return {"SHARE": money(share.value if share else "80000"),
            "SOCIAL": money(social.value if social else "20000")}

def overdue_obligations(as_at=None, member_id=None):
    """Return genuinely overdue loan instalments and four-week contribution obligations.

    An item is overdue only after its due date has passed. Partial payments reduce
    the outstanding item immediately. Contribution allocations attached to reversed
    transactions are ignored; legacy receipts without week allocations are assigned
    to their transaction calendar week.
    """
    as_at = as_at or date.today()
    result = []
    members_q = Member.query
    if member_id:
        members_q = members_q.filter_by(id=member_id)
    members = members_q.order_by(Member.member_no).all()

    # Loan instalments: only the unpaid portion of an instalment whose due date passed.
    loans_q = Loan.query
    if member_id:
        loans_q = loans_q.filter_by(member_id=member_id)
    for loan in loans_q.all():
        member = loan.member
        if not member:
            continue
        for inst in loan.schedules:
            if inst.due_date >= as_at:
                continue
            principal_due = max(Decimal("0"), money(inst.principal_due) - money(inst.principal_paid))
            interest_due = max(Decimal("0"), money(inst.interest_due) - money(inst.interest_paid))
            outstanding = principal_due + interest_due
            if outstanding <= 0:
                continue
            total_due = money(inst.principal_due) + money(inst.interest_due)
            paid = max(Decimal("0"), total_due - outstanding)
            result.append({
                "kind": "LOAN", "category": "Loan repayment", "member": member,
                "reference": loan.loan_no, "description": f"Instalment {inst.installment_no}",
                "due_date": inst.due_date, "amount_due": total_due, "amount_paid": paid,
                "outstanding": outstanding, "days_overdue": (as_at - inst.due_date).days,
            })

    # Monthly contribution compliance: assess each category independently against
    # its full monthly minimum. Payments may be made weekly, in instalments, or as
    # one lump sum. Excess remains in that month and is NOT carried to another month.
    # Posted transaction amounts are the source of truth; week-allocation rows are
    # only a display/allocation aid and must never double-count a receipt.
    contribution_start = date(2026, 11, 1)
    if as_at >= contribution_start and members:
        member_ids = [m.id for m in members]
        contribution_transactions = (Transaction.query
            .outerjoin(ContributionPeriod, Transaction.period_id == ContributionPeriod.id)
            .filter(
                Transaction.member_id.in_(member_ids),
                Transaction.category.in_(["SHARE", "SOCIAL"]),
                Transaction.status == "Posted",
                or_(
                    and_(ContributionPeriod.period >= contribution_start.strftime("%Y-%m"),
                         ContributionPeriod.period <= as_at.strftime("%Y-%m")),
                    and_(Transaction.period_id.is_(None),
                         Transaction.transaction_date >= contribution_start,
                         Transaction.transaction_date <= as_at),
                ),
            ).all())
        paid_by_month = {}
        for tx in contribution_transactions:
            # Allocation month is authoritative; payment date is only the
            # fallback for legacy transactions that have no allocated period.
            allocated_period = tx.period.period if tx.period else tx.transaction_date.strftime("%Y-%m")
            key = (tx.member_id, allocated_period, tx.category)
            paid_by_month[key] = paid_by_month.get(key, Decimal("0")) + money(tx.amount)

        # Opening balances reallocated by an administrator are also valid
        # contribution credits for the month to which they are attributed.
        # The previous overdue calculation omitted these rows, causing the
        # weekly status to show a credit while the overdue report still showed
        # the same obligation as unpaid. Keep them separate from transactions
        # so an opening allocation is never double-counted as cash received.
        opening_allocations = (OpeningContributionAllocation.query
            .filter(OpeningContributionAllocation.member_id.in_(member_ids),
                    OpeningContributionAllocation.period >= contribution_start.strftime("%Y-%m"),
                    OpeningContributionAllocation.period <= as_at.strftime("%Y-%m"),
                    OpeningContributionAllocation.category.in_(["SHARE", "SOCIAL"]))
            .all())
        for allocation in opening_allocations:
            key = (allocation.member_id, allocation.period, allocation.category)
            paid_by_month[key] = paid_by_month.get(key, Decimal("0")) + money(allocation.amount)

        month_cursor = contribution_start
        last_month = date(as_at.year, as_at.month, 1)
        while month_cursor <= last_month:
            period = month_cursor.strftime("%Y-%m")
            month_end = date(month_cursor.year, month_cursor.month,
                             monthrange(month_cursor.year, month_cursor.month)[1])
            minimums = contribution_minimums_for_period(month_cursor)
            for member in members:
                if member.joined_on and member.joined_on > month_end:
                    continue
                for category in ("SHARE", "SOCIAL"):
                    monthly_minimum = money(minimums[category])
                    if monthly_minimum <= 0 or month_end >= as_at:
                        continue
                    paid = paid_by_month.get((member.id, period, category), Decimal("0"))
                    outstanding = max(Decimal("0"), monthly_minimum - paid)
                    if outstanding <= 0:
                        continue
                    result.append({
                        "kind": category,
                        "category": f"{category} contribution",
                        "member": member,
                        "reference": period,
                        "description": f"Monthly {category.lower()} minimum · {period}",
                        "due_date": month_end,
                        "amount_due": monthly_minimum,
                        "amount_paid": min(monthly_minimum, paid),
                        "outstanding": outstanding,
                        "days_overdue": (as_at - month_end).days,
                    })
            month_cursor = add_months(month_cursor, 1).replace(day=1)

    result.sort(key=lambda row: (row["due_date"], row["member"].member_no, row["kind"]))
    return result


def overdue_member_summary(rows):
    grouped = {}
    for row in rows:
        member = row["member"]
        item = grouped.setdefault(member.id, {
            "member": member, "loan": Decimal("0"), "share": Decimal("0"),
            "social": Decimal("0"), "total": Decimal("0"), "count": 0,
            "oldest": row["due_date"], "max_days": 0,
        })
        item["total"] += row["outstanding"]
        item["count"] += 1
        item["oldest"] = min(item["oldest"], row["due_date"])
        item["max_days"] = max(item["max_days"], row["days_overdue"])
        if row["kind"] == "LOAN": item["loan"] += row["outstanding"]
        elif row["kind"] == "SHARE": item["share"] += row["outstanding"]
        elif row["kind"] == "SOCIAL": item["social"] += row["outstanding"]
    return sorted(grouped.values(), key=lambda x: (-x["total"], x["oldest"], x["member"].member_no))

def filter_overdue_rows(rows, kind="ALL", period=None, min_days=None, max_days=None):
    kind = (kind or "ALL").upper()
    if kind not in {"ALL", "LOAN", "SHARE", "SOCIAL"}:
        raise ValueError("Select a valid overdue type.")
    if period:
        date.fromisoformat(period + "-01")
    if min_days is not None and min_days < 0 or max_days is not None and max_days < 0:
        raise ValueError("Overdue duration filters cannot be negative.")
    if min_days is not None and max_days is not None and min_days > max_days:
        raise ValueError("Minimum overdue days cannot exceed maximum overdue days.")
    filtered = rows
    if kind != "ALL": filtered = [x for x in filtered if x["kind"] == kind]
    if period: filtered = [x for x in filtered if x["due_date"].strftime("%Y-%m") == period]
    if min_days is not None: filtered = [x for x in filtered if x["days_overdue"] >= min_days]
    if max_days is not None: filtered = [x for x in filtered if x["days_overdue"] <= max_days]
    return filtered

def mkoba_snapshot(as_at):
    """Return the latest approved M-Koba cash snapshot on/before the report date."""
    return (OpeningBatch.query.filter_by(status="Approved")
        .filter(OpeningBatch.opening_date<=as_at)
        .order_by(OpeningBatch.opening_date.desc(),OpeningBatch.created_at.desc()).first())

def _cash_direction_for_transaction(t):
    """Return the M-Koba cash direction for a posted transaction."""
    if t.category in {"SHARE", "SOCIAL", "PENALTY", "LOAN_INTEREST", "LOAN_PRINCIPAL"}:
        direction = "IN"
    elif t.category == "LOAN_DISBURSEMENT":
        direction = "OUT"
    else:
        return None
    if t.status == "Reversal":
        direction = "OUT" if direction == "IN" else "IN"
    return direction

def mkoba_opening_cash(snapshot):
    """Calculate 31-Oct opening wallet cash from opening contributions and all historic loan cash flows.

    The opening member balance sheet stores cumulative SHARE and SOCIAL collected through
    the cut-off. Historical loan transactions carry their original disbursement and paid
    principal/interest cash movements. Unpaid penalties and outstanding loan balances are
    not cash and are therefore excluded.
    """
    if not snapshot:
        return Decimal("0")
    contribution_cash = sum((money(item.share) + money(item.social) for item in snapshot.items), Decimal("0"))
    historic_loans = (Transaction.query
        .filter(Transaction.transaction_date <= snapshot.opening_date)
        .filter(Transaction.status.in_(["Posted", "Reversal"]))
        .filter(Transaction.loan_id.isnot(None))
        .filter(Transaction.category.in_(["LOAN_DISBURSEMENT", "LOAN_PRINCIPAL", "LOAN_INTEREST"]))
        .all())
    historic_in = Decimal("0")
    historic_out = Decimal("0")
    for txn in historic_loans:
        direction = _cash_direction_for_transaction(txn)
        if direction == "IN":
            historic_in += money(txn.amount)
        elif direction == "OUT":
            historic_out += money(txn.amount)
    return contribution_cash + historic_in - historic_out

def mkoba_cash_ledger(as_at):
    """Show opening contribution/loan history and every later cash movement in one ledger."""
    snapshot = mkoba_snapshot(as_at)
    entries = []
    if snapshot:
        # The opening contribution upload is a cumulative position, not individual
        # dated contribution transactions. Show it once as a cash-in opening entry.
        contribution_cash = sum((money(item.share) + money(item.social) for item in snapshot.items), Decimal("0"))
        if contribution_cash:
            entries.append({"date": snapshot.opening_date, "reference": "OPEN-CONTRIBUTIONS",
                "source": "Opening contribution balances", "category": "SHARE + SOCIAL",
                "description": "Cumulative SHARE and SOCIAL collected through 31 October 2026",
                "direction": "IN", "amount": contribution_cash, "status": "Opening"})
        # Historical loan disbursements and repayments are included in the calculated
        # opening wallet position, and also displayed here for a traceable cash history.
        historical = (Transaction.query
            .filter(Transaction.transaction_date <= snapshot.opening_date)
            .filter(Transaction.status.in_(["Posted", "Reversal"]))
            .filter(Transaction.loan_id.isnot(None))
            .filter(Transaction.category.in_(["LOAN_DISBURSEMENT", "LOAN_PRINCIPAL", "LOAN_INTEREST"]))
            .all())
        for t in historical:
            direction = _cash_direction_for_transaction(t)
            if direction:
                entries.append({"date": t.transaction_date, "reference": t.reference,
                    "source": "Historical loan opening", "category": t.category,
                    "description": t.description or t.category, "direction": direction,
                    "amount": money(t.amount), "status": t.status})
        movement_start = snapshot.opening_date
    else:
        movement_start = None

    tq = Transaction.query.filter(Transaction.transaction_date <= as_at).filter(Transaction.status.in_(["Posted", "Reversal"]))
    mq = CashMovement.query.filter_by(status="Posted").filter(CashMovement.movement_date <= as_at)
    if movement_start:
        tq = tq.filter(Transaction.transaction_date > movement_start)
        mq = mq.filter(CashMovement.movement_date > movement_start)
    for t in tq.all():
        direction = _cash_direction_for_transaction(t)
        if direction:
            entries.append({"date": t.transaction_date, "reference": t.reference, "source": "System transaction",
                "category": t.category, "description": t.description or t.category, "direction": direction,
                "amount": money(t.amount), "status": t.status})
    for m in mq.all():
        entries.append({"date": m.movement_date, "reference": f"CASH-{m.id}", "source": "Manual cash movement",
            "category": m.category, "description": m.description, "direction": m.direction,
            "amount": money(m.amount), "status": m.status})
    entries.sort(key=lambda x: (x["date"], x["reference"]))
    return entries

def mkoba_cashflow(as_at):
    """Expected M-Koba = opening contributions + historic loan cash flows + later cash IN - later cash OUT."""
    snapshot = mkoba_snapshot(as_at)
    opening = mkoba_opening_cash(snapshot)
    inflows = Decimal("0")
    outflows = Decimal("0")
    for entry in mkoba_cash_ledger(as_at):
        # Opening entries are already represented in the calculated opening balance.
        if snapshot and entry["date"] <= snapshot.opening_date:
            continue
        if entry["direction"] == "IN":
            inflows += entry["amount"]
        else:
            outflows += entry["amount"]
    return {"opening": opening, "inflows": inflows, "outflows": outflows,
            "closing": opening + inflows - outflows}

def _reversal_original_reference(txn):
    """Return the original reference recorded in a legacy reversal description."""
    match = re.match(r"^Reversal of\s+(.+?)\s*$", txn.description or "", re.I)
    return match.group(1) if match else None

def _reversal_already_reflected(txn):
    """Whether a reversal's effect is already represented by the original row status.

    Older reversal records can retain both an original row marked Reversed and a
    separate Reversal row. In that paired shape, subtracting the Reversal again
    double-counts the cancellation. If the original is still Posted, the separate
    reversal remains the only cancellation and must continue to count negatively.
    Unmatched legacy reversal rows retain the historic negative treatment.
    """
    if txn.status != "Reversal":
        return False
    original_ref = _reversal_original_reference(txn)
    if not original_ref:
        return False
    original = Transaction.query.filter_by(reference=original_ref).first()
    return bool(original and original.status == "Reversed")

def _effective_ledger_amount(txn):
    """Signed financial-ledger amount, avoiding paired/double-counted reversals."""
    if txn.status == "Posted":
        return money(txn.amount)
    if txn.status == "Reversal":
        return Decimal("0.00") if _reversal_already_reflected(txn) else -money(txn.amount)
    return Decimal("0.00")

def _transaction_installment_no(txn):
    """Resolve an installment from a repayment or its legacy reversal reference."""
    match = re.search(r"instalment\s+(\d+)", txn.description or "", re.I)
    if match:
        return int(match.group(1))
    match = re.search(r"-(?:I|P)-(\d{3})$", txn.reference or "", re.I)
    if match:
        return int(match.group(1))
    original_ref = _reversal_original_reference(txn) if txn.status == "Reversal" else None
    match = re.search(r"-(?:I|P)-(\d{3})$", original_ref or "", re.I)
    return int(match.group(1)) if match else None

def _net_posted_category(category, as_at, after_date=None, member_id=None):
    """Net posted categories without applying paired legacy reversals twice."""
    q = Transaction.query.filter(Transaction.category == category,
        Transaction.transaction_date <= as_at,
        Transaction.status.in_(["Posted", "Reversal"]))
    if after_date:
        q = q.filter(Transaction.transaction_date > after_date)
    if member_id:
        q = q.filter(Transaction.member_id == member_id)
    total = Decimal("0")
    for txn in q.all():
        total += _effective_ledger_amount(txn)
    return total

def mkoba_balance_components(as_at, member_id=None):
    """M-Koba net fund position: SHARE + SOCIAL - unpaid principal + interest collected.

    Only actual SHARE/SOCIAL contributions are included (not penalties). Loan
    interest is profit only when collected. Unpaid interest and penalties are
    excluded. Outstanding loans are principal only.
    """
    snapshot = mkoba_snapshot(as_at)
    opening = opening_position(member_id, snapshot)
    movement_start = snapshot.opening_date if snapshot else None
    # Opening SHARE/SOCIAL are cumulative through the approved snapshot. Apply
    # later posted entries and reversals without counting pre-snapshot history twice.
    share = opening.get("share", Decimal("0")) + _net_posted_category("SHARE", as_at, movement_start, member_id)
    social = opening.get("social", Decimal("0")) + _net_posted_category("SOCIAL", as_at, movement_start, member_id)
    # The approved 31 October opening sheet intentionally does not carry an
    # aggregate loan figure: each historic loan is imported individually. Those
    # imported disbursement/repayment transactions are dated on or before
    # 30 October, so they must be rolled forward to establish opening unpaid
    # principal. Previously this branch read OpeningBalance.loan_principal
    # (normally zero), which omitted the entire historic loan portfolio.
    if snapshot:
        historic_disbursement = Transaction.query.filter(
            Transaction.category == "LOAN_DISBURSEMENT",
            Transaction.transaction_date <= snapshot.opening_date,
            Transaction.status.in_(["Posted", "Reversal"])
        )
        if member_id:
            historic_disbursement = historic_disbursement.filter_by(member_id=member_id)
        has_historic_loan_register = historic_disbursement.first() is not None
        if has_historic_loan_register:
            principal = (
                _net_posted_category("LOAN_DISBURSEMENT", snapshot.opening_date, None, member_id)
                - _net_posted_category("LOAN_PRINCIPAL", snapshot.opening_date, None, member_id)
            )
        else:
            # Backward-compatible fallback for older approved snapshots that
            # stored an aggregate opening principal but have no loan ledger.
            principal = opening.get("loan_principal", Decimal("0"))
    else:
        principal = Decimal("0")
    # Add only loan movements after the approved opening date. This prevents
    # historical opening transactions from being counted a second time.
    principal += _net_posted_category("LOAN_DISBURSEMENT", as_at, movement_start, member_id)
    principal -= _net_posted_category("LOAN_PRINCIPAL", as_at, movement_start, member_id)
    principal = max(principal, Decimal("0"))
    realised_profit = _net_posted_category("LOAN_INTEREST", as_at, None, member_id)
    balance = share + social - principal + realised_profit
    return {"share": share, "social": social, "outstanding_principal": principal,
            "realised_profit": realised_profit, "balance": balance}

def expected_mkoba(as_at):
    """Expected M-Koba net-fund balance from the approved formula only.

    Formula: SHARE + SOCIAL - outstanding principal + collected interest.
    Balance alignment is a display/control choice and must not distort these
    underlying components or create a second financial movement.
    """
    return mkoba_balance_components(as_at)["balance"]

def mkoba_balance_basis():
    """Persisted authoritative balance basis: 'cash' or 'mkoba'."""
    setting = Setting.query.filter_by(key="mkoba_balance_basis").first()
    value = (setting.value if setting else "mkoba").strip().lower()
    return value if value in {"cash", "mkoba"} else "mkoba"

def selected_mkoba_balance(as_at):
    """Dashboard balance follows the selected basis and its normal future movements."""
    if mkoba_balance_basis() == "cash":
        return money(mkoba_cashflow(as_at)["closing"])
    return money(expected_mkoba(as_at))

# Backward-compatible internal alias for existing integrations.
def expected_mpesa(as_at):
    return expected_mkoba(as_at)

def contribution_weekly_paid(member, period, category, week_no):
    """Actual posted payments allocated to a member/category/week, including legacy receipts."""
    month_start = date.fromisoformat(period + "-01")
    month_end = date(month_start.year, month_start.month, monthrange(month_start.year, month_start.month)[1])
    allocations = (db.session.query(ContributionWeekAllocation)
        .join(Transaction, ContributionWeekAllocation.transaction_id == Transaction.id)
        .filter(ContributionWeekAllocation.member_id == member.id,
                ContributionWeekAllocation.period == period,
                ContributionWeekAllocation.category == category,
                ContributionWeekAllocation.week_no == week_no,
                Transaction.status == "Posted").all())
    paid = sum((money(a.amount) for a in allocations), Decimal("0"))
    allocated_ids = {a.transaction_id for a in allocations}
    legacy = Transaction.query.filter_by(member_id=member.id, category=category, status="Posted").filter(
        Transaction.transaction_date >= month_start, Transaction.transaction_date <= month_end).all()
    for tx in legacy:
        has_alloc = ContributionWeekAllocation.query.filter_by(transaction_id=tx.id).first()
        tx_week = min(4, ((tx.transaction_date.day - 1) // 7) + 1)
        if not has_alloc and tx_week == week_no:
            paid += money(tx.amount)
    opening_paid = (db.session.query(func.coalesce(func.sum(OpeningContributionAllocation.amount), 0))
        .filter(OpeningContributionAllocation.member_id == member.id,
                OpeningContributionAllocation.period == period,
                OpeningContributionAllocation.category == category).scalar())
    return paid + money(opening_paid or 0)


def create_app():
    app=Flask(__name__)
    app.config["SECRET_KEY"]=os.getenv("SECRET_KEY","dev-only-change-this-secret")
    dburl=os.getenv("DATABASE_URL","sqlite:///kikoba_dev.db")
    if dburl.startswith("postgres://"): dburl=dburl.replace("postgres://","postgresql+psycopg://",1)
    elif dburl.startswith("postgresql://") and "+psycopg" not in dburl: dburl=dburl.replace("postgresql://","postgresql+psycopg://",1)
    app.config["SQLALCHEMY_DATABASE_URI"]=dburl
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"]=False
    app.config["SQLALCHEMY_ENGINE_OPTIONS"]={"pool_pre_ping":True}
    db.init_app(app); migrate.init_app(app,db)

    def send_kikoba_delivery_ids(delivery_ids):
        """Atomically claim and send only the specified Kikoba email outbox rows."""
        status=kikoba_smtp_status()
        if not status["active"]:
            raise RuntimeError("Gmail SMTP configuration is incomplete: " + ", ".join(status["missing"]))
        host=os.getenv("SMTP_HOST"); port=int(os.getenv("SMTP_PORT","587"))
        username=os.getenv("SMTP_USERNAME"); password=os.getenv("SMTP_PASSWORD")
        sender=os.getenv("SMTP_FROM") or username
        results={"sent":0,"failed":0,"skipped":0}
        for delivery_id in dict.fromkeys(delivery_ids):
            # Conditional UPDATE is the claim: concurrent web requests/cron runs
            # cannot both take the same Queued row.
            claimed=KikobaEmailDelivery.query.filter_by(id=delivery_id,status="Queued").update(
                {"status":"Sending"}, synchronize_session=False)
            db.session.commit()
            if claimed != 1:
                results["skipped"] += 1
                continue
            item=db.session.get(KikobaEmailDelivery,delivery_id)
            try:
                msg=EmailMessage(); msg["Subject"]=item.subject; msg["From"]=sender
                msg["To"]=item.recipient_email; msg.set_content(item.body)
                # Member-facing overdue notices use a branded, responsive HTML layout
                # while retaining the plain-text alternative for accessibility.
                if item.category == "Overdue reminder":
                    safe_body = html.escape(item.body)
                    html_body = f"""<!doctype html><html><body style="margin:0;background:#eef3f2;font-family:Arial,sans-serif;color:#203044;padding:24px">
                    <div style="max-width:680px;margin:auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #dce7e4">
                    <div style="padding:24px 28px;background:linear-gradient(115deg,#142d4e 0%,#176b78 58%,#26936f 100%);color:#fff">
                    <div style="font-size:12px;letter-spacing:1.5px;font-weight:bold">VISIONARIES COOPERATIVE</div>
                    <h1 style="margin:10px 0 4px;font-size:23px">Loan repayment overdue notice</h1>
                    <div style="font-size:13px;color:#e2f4ee">KIKOBA SMART · Member repayment statement</div></div>
                    <div style="padding:26px 28px"><div style="background:#fff7e8;border-left:5px solid #e3a43b;border-radius:8px;padding:14px 16px;margin-bottom:18px;color:#684914;font-weight:bold">ACTION REQUIRED · Please review the overdue instalments below and arrange repayment.</div>
                    <div style="white-space:pre-wrap;line-height:1.65;font-size:14px">{safe_body}</div>
                    <div style="margin-top:24px;padding:15px;background:#edf7f3;border-radius:9px;color:#245b50;font-size:13px">If you have already paid, please share the payment details with the group Treasurer so the records can be verified and updated. If you are experiencing difficulty, contact the leadership team to discuss a repayment arrangement.</div>
                    </div><div style="padding:15px 28px;background:#f4f7f8;color:#64748b;font-size:11px">This is an automated account notification from KIKOBA SMART. Please do not ignore an outstanding balance.</div></div></body></html>"""
                    msg.add_alternative(html_body, subtype="html")
                if port == 465:
                    with smtplib.SMTP_SSL(host,port,timeout=30,context=ssl.create_default_context()) as server:
                        server.login(username,password); server.send_message(msg)
                else:
                    with smtplib.SMTP(host,port,timeout=30) as server:
                        server.ehlo(); server.starttls(context=ssl.create_default_context()); server.ehlo()
                        server.login(username,password); server.send_message(msg)
                item.status="Sent"; item.sent_at=datetime.utcnow(); item.attempts+=1; item.last_error=None
                results["sent"] += 1
            except Exception as exc:
                item.status="Failed"; item.attempts+=1; item.last_error=str(exc)[:2000]
                results["failed"] += 1
            db.session.commit()
        return results

    def deliver_immediate_kikoba_emails():
        """Send event-triggered messages after their business transaction commits."""
        ids=db.session.info.pop("kikoba_immediate_email_ids", [])
        if not ids:
            return {"sent":0,"failed":0,"skipped":0}
        try:
            return send_kikoba_delivery_ids(ids)
        except Exception:
            app.logger.exception("Immediate Kikoba email delivery could not start; messages remain queued for the worker")
            return {"sent":0,"failed":0,"skipped":len(ids)}

    def process_kikoba_email_queue(limit=100):
        ensure_kikoba_email_templates(); db.session.commit()
        ids=[row.id for row in KikobaEmailDelivery.query.filter_by(status="Queued")
             .order_by(KikobaEmailDelivery.created_at).limit(max(1,min(int(limit),100))).all()]
        return send_kikoba_delivery_ids(ids)

    @app.route("/internal/email-worker", methods=["POST"])
    def internal_email_worker():
        configured_token=os.getenv("KIKOBA_EMAIL_WORKER_TOKEN", "")
        supplied=request.headers.get("Authorization", "")
        if not configured_token:
            return {"status":"error","message":"Email worker token is not configured"}, 503
        if not secrets.compare_digest(supplied, "Bearer " + configured_token):
            return {"status":"error","message":"Unauthorized"}, 401
        try:
            result=process_kikoba_email_queue(100)
            return {"status":"success", **result}, 200
        except Exception:
            db.session.rollback()
            app.logger.exception("Kikoba queued email worker failed")
            return {"status":"error","message":"Email worker failed; inspect application logs"}, 500

    @app.route("/internal/reminder-worker", methods=["POST"])
    def internal_reminder_worker():
        configured_token=os.getenv("KIKOBA_REMINDER_WORKER_TOKEN", "")
        supplied=request.headers.get("Authorization", "")
        if not configured_token:
            return {"status":"error","message":"Reminder worker token is not configured"}, 503
        if not secrets.compare_digest(supplied, "Bearer " + configured_token):
            return {"status":"error","message":"Unauthorized"}, 401
        try:
            result=generate_kikoba_reminders(source="cron-job.org")
            if result.get("locked"):
                return {"status":"skipped","message":"Another reminder-generation run is in progress; this run made no changes",**result}, 409
            return {"status":"success",**result}, 200
        except Exception:
            db.session.rollback()
            app.logger.exception("Kikoba reminder generation worker failed")
            return {"status":"error","message":"Reminder generation failed; inspect application logs"}, 500

    @app.context_processor
    def inject():
        u=current_user()
        unread_count=0
        if u:
            unread_count=KikobaNotification.query.filter_by(is_read=False).filter(
                or_(KikobaNotification.recipient_user_id==u.id,
                    KikobaNotification.recipient_member_id==u.member_id if u.member_id else False)).count()
        return {"user":u,"fmt":fmt,"today":date.today(),"notification_unread_count":unread_count}
    @app.route("/")
    def home():
        if not current_user(): return redirect(url_for("login"))
        u=current_user()
        mid=u.member_id if u.role=="Member" else None
        as_at=request.args.get("as_at")
        try: d=date.fromisoformat(as_at) if as_at else date.today()
        except ValueError: d=date.today()
        # Leaders have distinct group and individual dashboard views. Members
        # always see only their own individual view.
        view = "individual" if u.role == "Member" else request.args.get("view", "individual")
        if view not in {"group", "individual"}: view = "group"
        selected_member_id = mid if mid else (request.args.get("member_id", type=int) if view == "individual" and request.args.get("member_id") else (u.member_id if view == "individual" else None))
        selected_member = Member.query.filter_by(id=selected_member_id).first() if selected_member_id else None
        member_options = Member.query.filter_by(active=True).order_by(Member.member_no).all() if u.role != "Member" else []
        # Use an impossible member id when an individual view has no linked/selected
        # member. This deliberately returns zero scoped figures rather than ever
        # falling back to group totals in a personal dashboard.
        if u.role == "Member":
            scope_member_id = mid if mid else -1
        elif view == "individual":
            scope_member_id = selected_member.id if selected_member else -1
        else:
            scope_member_id = None
        t=totals(d,scope_member_id)
        # V3.2.43: personal contributions and group M-KOBA are separate dashboard balances.
        personal_scope_id = u.member_id if u.member_id else -1
        personal_totals = totals(d, personal_scope_id)
        personal_contribution_balance = money(
            personal_totals.get("share", Decimal("0")) +
            personal_totals.get("social", Decimal("0"))
        )
        group_mkoba_balance = selected_mkoba_balance(d)
        loans=Loan.query.filter_by(member_id=scope_member_id).all() if scope_member_id is not None else Loan.query.all()
        mkoba_components=mkoba_balance_components(d, scope_member_id)
        principal=mkoba_components["outstanding_principal"]
        interest=sum((loan_outstanding(l)[1] for l in loans),Decimal("0"))
        interest_realised=mkoba_components["realised_profit"]
        cashflow=mkoba_cashflow(d) if scope_member_id is None else None
        balance_basis=mkoba_balance_basis() if scope_member_id is None else "individual"
        # The group cash-led control is an aggregate and must not be presented
        # as an individual member's wallet balance.
        cash=selected_mkoba_balance(d) if scope_member_id is None else mkoba_components["balance"]
        members=Member.query.filter_by(active=True).count() if scope_member_id is None else (1 if selected_member or u.role == "Member" else 0)
        overdue_rows=overdue_obligations(d, scope_member_id)
        overdue_summary=overdue_member_summary(overdue_rows)
        individual_weeks=[]
        individual_totals={"SHARE":Decimal("0"),"SOCIAL":Decimal("0")}
        if selected_member:
            report_period=d.strftime("%Y-%m")
            month_start=date(d.year,d.month,1)
            report_minimums=contribution_minimums_for_period(month_start) if month_start >= date(2026,11,1) else {"SHARE":Decimal("0"),"SOCIAL":Decimal("0")}
            for category in ("SHARE","SOCIAL"):
                weekly_base=(money(report_minimums[category])/Decimal("4")).quantize(CENT,rounding=ROUND_HALF_UP)
                rows=[]
                for week_no, due_day in enumerate((7,14,21,monthrange(d.year,d.month)[1]),1):
                    paid=contribution_weekly_paid(selected_member,report_period,category,week_no)
                    due=report_minimums[category]-weekly_base*Decimal("3") if week_no==4 else weekly_base
                    rows.append({"week":week_no,"paid":paid,"due":due,"due_date":date(d.year,d.month,min(due_day,monthrange(d.year,d.month)[1]))})
                    individual_totals[category]+=paid
                individual_weeks.append({"category":category,"weeks":rows,"total":sum((r["paid"] for r in rows),Decimal("0"))})
            individual_loans=Loan.query.filter_by(member_id=selected_member.id).all()
            individual_principal=sum((loan_outstanding(x)[0] for x in individual_loans),Decimal("0"))
            individual_interest=sum((loan_outstanding(x)[1] for x in individual_loans),Decimal("0"))
        else:
            individual_principal=individual_interest=Decimal("0")
        overdue_totals={"loan":sum((x["outstanding"] for x in overdue_rows if x["kind"]=="LOAN"),Decimal("0")),
            "share":sum((x["outstanding"] for x in overdue_rows if x["kind"]=="SHARE"),Decimal("0")),
            "social":sum((x["outstanding"] for x in overdue_rows if x["kind"]=="SOCIAL"),Decimal("0"))}
        overdue_totals["total"]=overdue_totals["loan"]+overdue_totals["share"]+overdue_totals["social"]
        goal_member = selected_member if u.role != "Member" else (db.session.get(Member, u.member_id) if u.member_id else None)
        goal_year = request.args.get("goal_year", type=int) or d.year
        if goal_year < 2020 or goal_year > 2100: goal_year = d.year
        year_goal = MemberYearGoal.query.filter_by(member_id=goal_member.id, year=goal_year).first() if goal_member else None
        year_goal_target = money(year_goal.target_amount) if year_goal else Decimal("0")
        year_start, year_end = date(goal_year,1,1), date(goal_year,12,31)
        goal_actual_end = min(date.today(), year_end)
        year_goal_actual = Decimal("0")
        if goal_member and year_start <= goal_actual_end:
            goal_txns = Transaction.query.filter(Transaction.member_id==goal_member.id,
                Transaction.status=="Posted", Transaction.category.in_(["SHARE","SOCIAL"]),
                Transaction.transaction_date>=year_start, Transaction.transaction_date<=goal_actual_end).all()
            year_goal_actual = sum((money(x.amount) for x in goal_txns), Decimal("0"))
        year_goal_remaining = max(Decimal("0"), year_goal_target-year_goal_actual)
        year_goal_percent = min(100, float((year_goal_actual/year_goal_target*100) if year_goal_target else 0))
        return render_template("dashboard.html",t=t,loans=loans,principal=principal,interest=interest,
            interest_realised=interest_realised,cash=cash,cashflow=cashflow,mkoba_components=mkoba_components,
            personal_contribution_balance=personal_contribution_balance,group_mkoba_balance=group_mkoba_balance,
            balance_basis=balance_basis,members=members,as_at=d,
            overdue_rows=overdue_rows,overdue_summary=overdue_summary,overdue_totals=overdue_totals,
            member_options=member_options,selected_member=selected_member,individual_weeks=individual_weeks,
            individual_totals=individual_totals,individual_principal=individual_principal,individual_interest=individual_interest,
            goal_member=goal_member,goal_year=goal_year,year_goal=year_goal,year_goal_target=year_goal_target,
            year_goal_actual=year_goal_actual,year_goal_remaining=year_goal_remaining,year_goal_percent=year_goal_percent,
            dashboard_view=view)
    @app.route("/login",methods=["GET","POST"])
    def login():
        if request.method=="POST":
            u=User.query.filter_by(username=request.form.get("username","").strip(),active=True).first()
            if u and u.check_password(request.form.get("password","")):
                session.clear(); session["user_id"]=u.id
                first_name=(u.full_name or u.username).strip().split()[0]
                flash(f"Mambo Vipi, {first_name}! Karibu Visionaries Kikoba 🎉", "success")
                return redirect(url_for("home"))
            flash("Invalid username or password.","danger")
        return render_template("login.html")
    @app.route("/logout")
    def logout(): session.clear(); return redirect(url_for("login"))
    @app.route("/my-year-goal", methods=["POST"])
    @login_required
    def save_my_year_goal():
        u=current_user()
        if u.role != "Member" or not u.member_id:
            abort(403)
        try:
            year=int(request.form.get("year", date.today().year))
            target=money(request.form.get("target_amount", "0"))
            if year < 2020 or year > 2100 or target <= 0 or target > Decimal("999999999999.99"):
                raise ValueError
        except Exception:
            flash("Enter a valid year and a positive annual contribution goal.", "danger")
            return redirect(url_for("home"))
        goal=MemberYearGoal.query.filter_by(member_id=u.member_id, year=year).first()
        if goal:
            goal.target_amount=target
        else:
            db.session.add(MemberYearGoal(member_id=u.member_id, year=year, target_amount=target))
        db.session.commit()
        flash(f"Your {year} contribution goal has been saved. Your progress will update automatically as SHARE and SOCIAL contributions are posted.", "success")
        return redirect(url_for("home", goal_year=year))

    @app.route("/members",methods=["GET","POST"])
    @roles_required("Administrator","Chairman","Secretary","Treasurer","Accountant")
    def members():
        if request.method=="POST":
            no=request.form.get("member_no","").strip(); name=request.form.get("full_name","").strip()
            if not no or not name:
                flash("Member number and full name are required.","danger")
            elif Member.query.filter_by(member_no=no).first():
                flash("That member number already exists.","danger")
            else:
                m=Member(member_no=no,full_name=name,phone=request.form.get("phone"),email=request.form.get("email"))
                db.session.add(m); db.session.flush()
                db.session.commit(); flash("Member created.","success")
            return redirect(url_for("members"))
        return render_template("members.html",members=Member.query.order_by(Member.member_no).all())
    @app.route("/members/template")
    @roles_required("Administrator")
    def member_template():
        wb=Workbook(); ws=wb.active; ws.title="Members"
        ws.append(["Member No","Full Name","Phone","Email","Joined On"])
        ws.append(["VK-001","Jane Doe","0712345678","jane@example.com",date.today().isoformat()])
        return excel_send(wb,"Visionaries_Member_Upload_Template.xlsx")
    @app.route("/members/upload",methods=["POST"])
    @roles_required("Administrator")
    def member_upload():
        f=request.files.get("file")
        if not f or not f.filename.lower().endswith(".xlsx"):
            flash("Upload an Excel .xlsx member file.","danger"); return redirect(url_for("members"))
        try:
            ws=load_workbook(f,read_only=True,data_only=True).active
            headers={str(c.value).strip().lower():i for i,c in enumerate(ws[1]) if c.value is not None}
            required=["member no","full name"]
            if any(x not in headers for x in required): raise ValueError("Template must contain Member No and Full Name columns.")
            added=0; skipped=[]
            for rownum,row in enumerate(ws.iter_rows(min_row=2,values_only=True),start=2):
                no=str(row[headers["member no"]] or "").strip(); name=str(row[headers["full name"]] or "").strip()
                if not no and not name: continue
                if not no or not name: skipped.append(f"Row {rownum}: missing member number or name"); continue
                if Member.query.filter_by(member_no=no).first(): skipped.append(f"Row {rownum}: duplicate member number {no}"); continue
                phone=str(row[headers["phone"]]).strip() if "phone" in headers and row[headers["phone"]] is not None else None
                email=str(row[headers["email"]]).strip() if "email" in headers and row[headers["email"]] is not None else None
                joined=CUT_OFF
                if "joined on" in headers and row[headers["joined on"]]:
                    v=row[headers["joined on"]]
                    joined=v.date() if isinstance(v,datetime) else (v if isinstance(v,date) else date.fromisoformat(str(v)[:10]))
                db.session.add(Member(member_no=no,full_name=name,phone=phone,email=email,joined_on=joined)); added+=1
            db.session.commit(); flash(f"Imported {added} member(s). Skipped: {len(skipped)}.","success" if added else "warning")
            for msg in skipped[:8]: flash(msg,"warning")
        except Exception as e:
            db.session.rollback(); flash(f"Member upload failed: {e}","danger")
        return redirect(url_for("members"))
    @app.route("/members/<int:member_id>/edit",methods=["POST"])
    @roles_required("Administrator")
    def edit_member(member_id):
        m=db.get_or_404(Member,member_id); old={"member_no":m.member_no,"full_name":m.full_name,"phone":m.phone,"email":m.email}
        no=request.form.get("member_no","").strip(); name=request.form.get("full_name","").strip()
        duplicate=Member.query.filter(Member.member_no==no,Member.id!=m.id).first()
        if not no or not name or duplicate: flash("Enter a name and unique member number.","danger")
        else:
            m.member_no=no; m.full_name=name; m.phone=request.form.get("phone"); m.email=request.form.get("email")
            db.session.commit(); flash("Member details updated.","success")
        return redirect(url_for("members"))
    @app.route("/members/<int:member_id>/status",methods=["POST"])
    @roles_required("Administrator")
    def member_status(member_id):
        m=db.get_or_404(Member,member_id); m.active=not m.active
        db.session.commit()
        flash("Member status updated.","success"); return redirect(url_for("members"))
    @app.route("/members/<int:member_id>/delete",methods=["POST"])
    @roles_required("Administrator")
    def delete_member(member_id):
        m=db.get_or_404(Member,member_id)
        has_tx=Transaction.query.filter_by(member_id=m.id).first()
        has_loan=Loan.query.filter_by(member_id=m.id).first()
        has_opening=OpeningBalance.query.filter_by(member_id=m.id).first()
        has_user=User.query.filter_by(member_id=m.id).first()
        if has_tx or has_loan or has_opening or has_user:
            flash("This member has financial records or a linked login. Deactivate the member instead; records are protected.","warning")
        else:
            db.session.delete(m); db.session.commit(); flash("Member deleted.","success")
        return redirect(url_for("members"))
    @app.route("/contributions/monthly-template.xlsx")
    @login_required
    def monthly_contribution_template():
        if current_user().role == "Member": abort(403)
        wb = Workbook(); ws = wb.active; ws.title = "Monthly Contributions"
        ws.append(["Member No", "SHARE Amount", "SOCIAL Amount", "SHARE Weeks Covered", "SOCIAL Weeks Covered", "Reference (optional)", "Description (optional)"])
        ws.append(["V001", 80000, 20000, "1,2,3,4", "1,2,3,4", "BANK-REF-001", "November monthly contribution"])
        ws.append(["V002", 80000, 0, "1,2,3,4", "", "", "SHARE contribution only"])
        ws.freeze_panes = "A2"
        for col, width in {"A":18,"B":20,"C":20,"D":24,"E":24,"F":28,"G":38}.items(): ws.column_dimensions[col].width=width
        out=io.BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name="SMART_KIKOBA_Monthly_Contribution_Upload_Template.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    @app.route("/contributions/monthly-upload",methods=["POST"])
    @login_required
    def monthly_contribution_upload():
        if current_user().role == "Member": abort(403)
        if current_user().role in CONTRIBUTION_APPROVAL_ROLES:
            flash("Batch uploads are disabled for roles requiring Chairman approval. Use Record contribution; each entry will remain pending until approved.","warning")
            return redirect(url_for("contributions"))
        uploaded=request.files.get("file")
        if not uploaded or not uploaded.filename:
            flash("Select the completed monthly contribution Excel workbook.","danger"); return redirect(url_for("contributions"))
        try:
            period=request.form.get("period","").strip()
            if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])",period): raise ValueError("Select a valid contribution month.")
            txn_date=date.fromisoformat(request.form.get("transaction_date", ""))
            if txn_date.strftime("%Y-%m") != period: raise ValueError("Transaction date must fall within the selected contribution month.")
            if txn_date < date(2026,11,1): raise ValueError("Monthly batch upload is available for November 2026 onward. Earlier records belong in the historical opening import.")
            snap=mkoba_snapshot(date.today())
            if snap and txn_date <= snap.opening_date: raise ValueError("The transaction date is on or before the approved opening snapshot; do not duplicate opening balances.")
            raw=uploaded.read()
            if not raw: raise ValueError("The uploaded workbook is empty.")
            wb=load_workbook(io.BytesIO(raw),data_only=True)
            ws=wb["Monthly Contributions"] if "Monthly Contributions" in wb.sheetnames else wb.active
            headers={str(c.value or "").strip():i for i,c in enumerate(ws[1])}
            required=["Member No","SHARE Amount","SOCIAL Amount"]
            missing=[h for h in required if h not in headers]
            if missing: raise ValueError("Missing required columns: " + ", ".join(missing))
            def cell(row,name,default=None):
                idx=headers.get(name)
                return row[idx] if idx is not None and idx<len(row) else default
            def parse_weeks(value, amount, label):
                if amount <= 0: return []
                if value is None or str(value).strip()=="": return [1,2,3,4]
                parts=re.split(r"[,; ]+",str(value).strip())
                try: weeks=sorted({int(x) for x in parts if x})
                except Exception: raise ValueError(f"{label}: weeks must be entered as 1,2,3,4.")
                if not weeks or any(x not in (1,2,3,4) for x in weeks): raise ValueError(f"{label}: select weeks 1 to 4 only.")
                return weeks
            prepared=[]; seen=set(); row_errors=[]
            for rowno,row in enumerate(ws.iter_rows(min_row=2,values_only=True),start=2):
                member_no=str(cell(row,"Member No","") or "").strip()
                if not member_no: continue
                if member_no in seen: row_errors.append(f"Row {rowno}: duplicate member number {member_no}."); continue
                seen.add(member_no)
                member=Member.query.filter_by(member_no=member_no,active=True).first()
                if not member: row_errors.append(f"Row {rowno}: active member {member_no} was not found."); continue
                try:
                    share=money(cell(row,"SHARE Amount",0)); social=money(cell(row,"SOCIAL Amount",0))
                    if share < 0 or social < 0 or (share == 0 and social == 0): raise ValueError("enter a positive SHARE or SOCIAL amount; negative/zero rows are not accepted")
                    share_weeks=parse_weeks(cell(row,"SHARE Weeks Covered"),share,f"Row {rowno} SHARE")
                    social_weeks=parse_weeks(cell(row,"SOCIAL Weeks Covered"),social,f"Row {rowno} SOCIAL")
                    ref=str(cell(row,"Reference (optional)","") or "").strip()
                    desc=str(cell(row,"Description (optional)","") or "").strip() or f"Monthly contribution {period}"
                    if len(ref)>25: raise ValueError("reference is too long (maximum 25 characters)")
                    prepared.append({"member":member,"share":share,"social":social,"share_weeks":share_weeks,"social_weeks":social_weeks,"ref":ref,"description":desc,"rowno":rowno})
                except Exception as exc: row_errors.append(f"Row {rowno} ({member_no}): {exc}")
            if row_errors: raise ValueError(" | ".join(row_errors[:12]))
            if not prepared: raise ValueError("No member contribution rows were found in the workbook.")
            canonical_rows = sorted(prepared, key=lambda x: x["member"].member_no)
            canonical = period + "|" + txn_date.isoformat() + "|" + "|".join(
                f"{x['member'].member_no}:{x['share']}:{x['social']}:{','.join(map(str,x['share_weeks']))}:{','.join(map(str,x['social_weeks']))}:{x['ref']}:{x['description']}"
                for x in canonical_rows)
            file_hash=hashlib.sha256(canonical.encode("utf-8")).hexdigest()
            if MonthlyContributionBatch.query.filter_by(file_hash=file_hash).first(): raise ValueError("This monthly contribution data has already been uploaded. It was not posted again.")
            batch_ref="MCB-"+period.replace("-","")+"-"+secrets.token_hex(4).upper()
            batch=MonthlyContributionBatch(batch_ref=batch_ref,period=period,file_hash=file_hash,row_count=len(prepared),created_by=current_user().id)
            db.session.add(batch); db.session.flush()
            created=0
            for item in prepared:
                for category,amount,weeks in (("SHARE",item["share"],item["share_weeks"]),("SOCIAL",item["social"],item["social_weeks"])):
                    if amount <= 0: continue
                    suffix=category
                    ref=(item["ref"]+"-"+str(item["member"].id)+"-"+suffix) if item["ref"] else f"{batch_ref}-{item['member'].id}-{suffix}"
                    if Transaction.query.filter_by(reference=ref).first(): raise ValueError(f"Reference {ref} already exists. No rows were posted.")
                    cp=ContributionPeriod.query.filter_by(period=period).first()
                    if not cp: cp=ContributionPeriod(period=period); db.session.add(cp); db.session.flush()
                    tx=Transaction(reference=ref,member_id=item["member"].id,period_id=cp.id,txn_type="Receipt",category=category,
                        amount=amount,transaction_date=txn_date,description=f"{item['description']} · batch {batch_ref}",created_by=current_user().id)
                    db.session.add(tx); db.session.flush(); created+=1
                    kikoba_notify("Contribution payment confirmed",f"Your {category} contribution of {fmt(amount)} TZS dated {txn_date.isoformat()} has been posted. Reference: {ref}.","Contribution",member_id=item["member"].id,target_url="/contributions/reports",email=True,immediate=True)
                    allocation=(amount/Decimal(len(weeks))).quantize(CENT,rounding=ROUND_HALF_UP); distributed=Decimal("0")
                    for idx,wk in enumerate(weeks):
                        part=amount-distributed if idx==len(weeks)-1 else allocation; distributed+=part
                        db.session.add(ContributionWeekAllocation(transaction_id=tx.id,member_id=item["member"].id,period=period,category=category,week_no=wk,amount=part))
            db.session.commit(); deliver_immediate_kikoba_emails()
            flash(f"Monthly contribution batch {batch_ref} posted successfully: {len(prepared)} members and {created} SHARE/SOCIAL transactions for {period}.","success")
        except Exception as exc:
            db.session.rollback(); flash(f"Monthly contribution upload failed. No rows were posted: {exc}","danger")
        return redirect(url_for("contributions"))

    @app.route("/contributions",methods=["GET","POST"])
    @login_required
    def contributions():
        if request.method=="POST" and current_user().role=="Member": abort(403)
        if request.method=="POST":
            d=date.fromisoformat(request.form["transaction_date"])
            if d<date(2026,10,1): flash("Use the historical Excel upload for dates before October 2026.","danger"); return redirect(url_for("contributions"))
            opening_snapshot=mkoba_snapshot(date.today())
            if opening_snapshot and d<=opening_snapshot.opening_date:
                flash("This contribution date is on or before the approved 31 October opening snapshot. Include it in the opening SHARE/SOCIAL balances instead of posting it again.","danger")
                return redirect(url_for("contributions"))
            amt=money(request.form["amount"])
            if amt<=0: flash("Amount must be positive.","danger"); return redirect(url_for("contributions"))
            cat=request.form["category"]
            if cat not in ["SHARE","SOCIAL","PENALTY"]: abort(400)
            # The payment date records when cash was received. The separately
            # selected contribution period determines the month credited for
            # contribution reports and weekly-obligation calculations.
            period=(request.form.get("period") or d.strftime("%Y-%m")).strip()
            try:
                period_start=datetime.strptime(period, "%Y-%m").date().replace(day=1)
                if period_start.strftime("%Y-%m") != period:
                    raise ValueError
            except ValueError:
                raise ValueError("Contribution period must be a valid month in YYYY-MM format.")
            ref="CON-"+secrets.token_hex(7).upper()
            member_id=int(request.form["member_id"])
            member=Member.query.filter_by(id=member_id,active=True).first()
            if not member: raise ValueError("Select an active member.")
            weeks=sorted({int(x) for x in request.form.getlist("weeks") if x in {"1","2","3","4"}})
            if cat in ["SHARE","SOCIAL"] and not weeks: raise ValueError("Select at least one of the four contribution weeks.")
            if cat in ["SHARE","SOCIAL"] and len(weeks)>4: raise ValueError("Select between one and four weeks.")
            if current_user().role in CONTRIBUTION_APPROVAL_ROLES:
                pending=KikobaPendingContribution(member_id=member_id,submitted_by_user_id=current_user().id,
                    category=cat,amount=amt,transaction_date=d,period=period,description=request.form.get("description"),
                    weeks_json=json.dumps(weeks),reference=ref)
                db.session.add(pending)
                for chair in User.query.filter_by(role="Chairman",active=True).all():
                    kikoba_notify("Contribution awaiting approval",f"{current_user().full_name} submitted {fmt(amt)} TZS ({cat}) for {member.full_name}. Approval is required before it enters the ledger.","Approval",user_id=chair.id,target_url=url_for("contribution_approvals"),email=True,immediate=True)
                db.session.commit(); deliver_immediate_kikoba_emails()
                flash("Contribution submitted for Chairman approval. It has not been posted to the financial ledger.","success")
                return redirect(url_for("contributions"))
            cp=ContributionPeriod.query.filter_by(period=period).first()
            if not cp: cp=ContributionPeriod(period=period); db.session.add(cp); db.session.flush()
            tx=Transaction(reference=ref,member_id=member_id,period_id=cp.id,txn_type="Receipt",
                category=cat,amount=amt,transaction_date=d,description=request.form.get("description"),created_by=current_user().id)
            db.session.add(tx); db.session.flush()
            if cat in ["SHARE","SOCIAL"]:
                allocation=(amt/Decimal(len(weeks))).quantize(CENT,rounding=ROUND_HALF_UP)
                distributed=Decimal("0")
                for idx,wk in enumerate(weeks):
                    part=amt-distributed if idx==len(weeks)-1 else allocation
                    distributed+=part
                    db.session.add(ContributionWeekAllocation(transaction_id=tx.id,member_id=member_id,period=period,category=cat,week_no=wk,amount=part))
            kikoba_notify("Contribution payment confirmed",f"Your {cat} contribution of {fmt(amt)} TZS dated {d.isoformat()} has been posted. Reference: {ref}.","Contribution",member_id=member_id,target_url=url_for("contribution_reports"),email=True,immediate=True)
            db.session.commit(); flash("Contribution posted and allocated to the selected week(s).","success"); deliver_immediate_kikoba_emails(); return redirect(url_for("contributions"))
        q=Transaction.query.filter(Transaction.category.in_(["SHARE","SOCIAL","PENALTY"])).order_by(Transaction.transaction_date.desc())
        if current_user().role=="Member": q=q.filter_by(member_id=current_user().member_id)
        pending_q=KikobaPendingContribution.query.order_by(KikobaPendingContribution.created_at.desc())
        if current_user().role in CONTRIBUTION_APPROVAL_ROLES:
            pending_q=pending_q.filter_by(submitted_by_user_id=current_user().id)
        elif current_user().role not in {"Chairman","Administrator"}:
            pending_q=pending_q.filter_by(submitted_by_user_id=current_user().id)
        return render_template("contributions.html",members=Member.query.filter_by(active=True).all(),rows=q.limit(200).all(),pending_rows=pending_q.limit(100).all(),pending_member_names={m.id:f"{m.member_no} · {m.full_name}" for m in Member.query.all()})
    @app.route("/contributions/approvals")
    @roles_required("Chairman")
    def contribution_approvals():
        rows=KikobaPendingContribution.query.order_by(KikobaPendingContribution.created_at.desc()).limit(500).all()
        return render_template("contribution_approvals.html",rows=rows,
            member_names={m.id:f"{m.member_no} · {m.full_name}" for m in Member.query.all()},
            user_names={u.id:u.full_name for u in User.query.all()})

    @app.route("/contributions/approvals/<int:pending_id>/<action>",methods=["POST"])
    @roles_required("Chairman")
    def review_contribution(pending_id,action):
        if action not in {"approve","reject"}: abort(404)
        item=db.get_or_404(KikobaPendingContribution,pending_id)
        if item.status!="Pending":
            flash("This contribution has already been reviewed.","warning"); return redirect(url_for("contribution_approvals"))
        if action=="reject":
            item.status="Rejected"; item.reviewed_by_user_id=current_user().id; item.reviewed_at=datetime.utcnow()
            item.rejection_reason=request.form.get("reason","").strip()[:500]
            kikoba_notify("Contribution not approved",f"Your submitted {item.category} contribution of {fmt(item.amount)} TZS was not approved. {item.rejection_reason}","Approval",user_id=item.submitted_by_user_id,email=True,immediate=True)
            db.session.commit(); deliver_immediate_kikoba_emails(); flash("Contribution rejected. No financial transaction was created.","success")
            return redirect(url_for("contribution_approvals"))
        member=db.session.get(Member,item.member_id)
        if not member or not member.active: abort(409,description="The linked member is no longer active; pending entry cannot be approved.")
        cp=ContributionPeriod.query.filter_by(period=item.period).first()
        if not cp: cp=ContributionPeriod(period=item.period); db.session.add(cp); db.session.flush()
        tx=Transaction(reference=item.reference,member_id=item.member_id,period_id=cp.id,txn_type="Receipt",category=item.category,
            amount=item.amount,transaction_date=item.transaction_date,description=item.description,created_by=item.submitted_by_user_id)
        db.session.add(tx); db.session.flush()
        weeks=json.loads(item.weeks_json or "[]")
        if item.category in ["SHARE","SOCIAL"] and weeks:
            allocation=(money(item.amount)/Decimal(len(weeks))).quantize(CENT,rounding=ROUND_HALF_UP); distributed=Decimal("0")
            for idx,wk in enumerate(weeks):
                part=money(item.amount)-distributed if idx==len(weeks)-1 else allocation; distributed+=part
                db.session.add(ContributionWeekAllocation(transaction_id=tx.id,member_id=item.member_id,period=item.period,category=item.category,week_no=int(wk),amount=part))
        item.status="Approved"; item.reviewed_by_user_id=current_user().id; item.reviewed_at=datetime.utcnow()
        kikoba_notify("Contribution approved",f"Your {item.category} contribution of {fmt(item.amount)} TZS dated {item.transaction_date.isoformat()} has been approved and posted. Reference: {item.reference}.","Contribution",member_id=item.member_id,target_url=url_for("contribution_reports"),email=True,immediate=True)
        kikoba_notify("Contribution approved",f"Your submitted contribution for {member.full_name} was approved by the Chairman.","Approval",user_id=item.submitted_by_user_id,email=True,immediate=True)
        db.session.commit(); deliver_immediate_kikoba_emails(); flash("Contribution approved and posted to the financial ledger.","success")
        return redirect(url_for("contribution_approvals"))

    @app.route("/withdrawals", methods=["GET", "POST"])
    @login_required
    def withdrawals():
        u = current_user()
        leader_roles = {"Administrator", "Chairman", "Secretary", "Treasurer"}
        if request.method == "POST":
            try:
                target_id = u.member_id if u.role == "Member" else request.form.get("member_id", type=int)
                if not target_id: raise ValueError("Select the member whose contributions will be withdrawn.")
                member = Member.query.filter_by(id=target_id, active=True).first()
                if not member: raise ValueError("Select an active member.")
                if u.role == "Member" and target_id != u.member_id: abort(403)
                if u.role not in leader_roles and u.role != "Member": abort(403)
                amount = money(request.form.get("amount")); reason = (request.form.get("reason") or "").strip()
                if amount <= 0: raise ValueError("Withdrawal amount must be greater than zero.")
                if not reason: raise ValueError("A reason for the withdrawal is required.")
                if len(reason) > 1000: raise ValueError("Withdrawal reason cannot exceed 1,000 characters.")
                balances = mkoba_balance_components(date.today(), member.id)
                available = max(money(balances["share"]), Decimal("0")) + max(money(balances["social"]), Decimal("0"))
                pending = money(db.session.query(func.coalesce(func.sum(KikobaWithdrawalRequest.amount), 0)).filter(
                    KikobaWithdrawalRequest.member_id == member.id, KikobaWithdrawalRequest.status == "Pending").scalar())
                if amount > available - pending:
                    raise ValueError(f"Requested amount exceeds available contributions after pending requests. Available: TZS {fmt(max(available-pending, Decimal('0')))}.")
                chairperson_member = User.query.filter_by(member_id=member.id, role="Chairman", active=True).first()
                approval_role = "Secretary" if chairperson_member else "Chairman"
                ref = "WDR-" + secrets.token_hex(6).upper()
                item = KikobaWithdrawalRequest(reference=ref, member_id=member.id, amount=amount, reason=reason,
                    initiated_by_user_id=u.id, approval_role=approval_role)
                db.session.add(item); db.session.flush()
                for leader in User.query.filter(User.role.in_(["Chairman","Secretary","Treasurer"]), User.active.is_(True), User.id != u.id, User.role != approval_role).all():
                    kikoba_notify("Withdrawal request submitted",
                        f"{u.full_name} submitted withdrawal {ref} for {member.full_name}: TZS {fmt(amount)}. Reason: {reason}. Approval required from {approval_role}.",
                        "Approval", user_id=leader.id, target_url=url_for("withdrawals"), email=True, immediate=True)
                for approver in User.query.filter_by(role=approval_role, active=True).all():
                    if approver.id != u.id:
                        kikoba_notify("Withdrawal awaiting your approval",
                            f"Withdrawal {ref} for {member.full_name}, amount TZS {fmt(amount)}. Initiated by {u.full_name}. Reason: {reason}.",
                            "Approval", user_id=approver.id, target_url=url_for("withdrawals"), email=True, immediate=True)
                db.session.commit(); deliver_immediate_kikoba_emails()
                flash(f"Withdrawal request {ref} submitted for {approval_role} approval. No balances have been changed.", "success")
            except ValueError as exc:
                db.session.rollback(); flash(str(exc), "danger")
            return redirect(url_for("withdrawals"))
        q = KikobaWithdrawalRequest.query.order_by(KikobaWithdrawalRequest.created_at.desc())
        if u.role == "Member": q = q.filter_by(member_id=u.member_id)
        rows = q.limit(500).all()
        pending_approvals = [x for x in rows if x.status == "Pending" and x.approval_role == u.role and x.initiated_by_user_id != u.id] if u.role in {"Chairman","Secretary"} else []
        member_balances = {}
        linked_member = db.session.get(Member, u.member_id) if u.role == "Member" and u.member_id else None
        selected_members = Member.query.filter_by(active=True).order_by(Member.full_name).all() if u.role != "Member" else ([linked_member] if linked_member and linked_member.active else [])
        for m in selected_members:
            if m:
                b = mkoba_balance_components(date.today(), m.id)
                member_balances[m.id] = {"share": max(money(b["share"]), Decimal("0")), "social": max(money(b["social"]), Decimal("0"))}
        return render_template("withdrawals.html", rows=rows, members=selected_members,
            pending_approvals=pending_approvals, member_balances=member_balances, fmt=fmt)

    @app.route("/withdrawals/<int:withdrawal_id>/<action>", methods=["POST"])
    @login_required
    def review_withdrawal(withdrawal_id, action):
        if action not in {"approve", "reject"}: abort(404)
        u = current_user(); item = db.get_or_404(KikobaWithdrawalRequest, withdrawal_id)
        if item.status != "Pending":
            flash("This withdrawal request has already been reviewed.", "warning"); return redirect(url_for("withdrawals"))
        if u.role != item.approval_role or u.id == item.initiated_by_user_id: abort(403)
        rejection_reason = (request.form.get("reason") or "").strip()
        if action == "reject":
            if not rejection_reason:
                flash("Enter a reason for rejecting the withdrawal.", "danger"); return redirect(url_for("withdrawals"))
            item.status="Rejected"; item.rejection_reason=rejection_reason[:1000]
            item.reviewed_by_user_id=u.id; item.reviewed_at=datetime.utcnow()
            kikoba_notify("Withdrawal request rejected", f"Withdrawal {item.reference} was rejected by {u.full_name}. Reason: {item.rejection_reason}",
                "Approval", user_id=item.initiated_by_user_id, target_url=url_for("withdrawals"), email=True, immediate=True)
            kikoba_notify("Withdrawal request rejected", f"Your withdrawal {item.reference} for TZS {fmt(item.amount)} was rejected. Reason: {item.rejection_reason}",
                "Approval", member_id=item.member_id, target_url=url_for("withdrawals"), email=True, immediate=True)
            db.session.commit(); deliver_immediate_kikoba_emails()
            flash("Withdrawal rejected. No financial balances were changed.", "success"); return redirect(url_for("withdrawals"))
        member=db.session.get(Member,item.member_id)
        if not member or not member.active: abort(409, description="The linked member is inactive; withdrawal cannot be approved.")
        balances=mkoba_balance_components(date.today(),member.id)
        share_available=max(money(balances["share"]),Decimal("0")); social_available=max(money(balances["social"]),Decimal("0"))
        other_pending=money(db.session.query(func.coalesce(func.sum(KikobaWithdrawalRequest.amount),0)).filter(
            KikobaWithdrawalRequest.member_id==member.id, KikobaWithdrawalRequest.status=="Pending", KikobaWithdrawalRequest.id!=item.id).scalar())
        total_available=share_available+social_available-other_pending
        if money(item.amount)>total_available:
            flash(f"Cannot approve: available contributions after other pending requests are TZS {fmt(max(total_available,Decimal('0')))}.","danger")
            return redirect(url_for("withdrawals"))
        share_take=min(share_available,money(item.amount)); social_take=money(item.amount)-share_take
        if social_take>social_available:
            flash("Insufficient available shares and social contributions. No entries were posted.","danger"); return redirect(url_for("withdrawals"))
        created=[]
        for suffix, category, deduction, label in [("S","SHARE",share_take,"shares"),("C","SOCIAL",social_take,"social")]:
            if deduction:
                tx=Transaction(reference=f"{item.reference}-{suffix}",member_id=member.id,txn_type="Withdrawal",category=category,
                    amount=-deduction,transaction_date=date.today(),description=f"Approved withdrawal {item.reference}; {label} deduction. Reason: {item.reason}",created_by=u.id)
                db.session.add(tx); db.session.flush(); created.append(tx)
        cash=CashMovement(movement_date=date.today(),category="Withdrawal",amount=money(item.amount),direction="OUT",
            description=f"Approved withdrawal {item.reference} for {member.full_name}; shares {fmt(share_take)}, social {fmt(social_take)}.",created_by=u.id)
        db.session.add(cash); db.session.flush()
        item.status="Approved"; item.share_deduction=share_take; item.social_deduction=social_take
        item.reviewed_by_user_id=u.id; item.reviewed_at=datetime.utcnow(); item.transaction_id=created[0].id if created else None; item.cash_movement_id=cash.id
        kikoba_notify("Withdrawal approved", f"Withdrawal {item.reference} for TZS {fmt(item.amount)} approved. Shares deducted: TZS {fmt(share_take)}; social deducted: TZS {fmt(social_take)}.",
            "Approval", user_id=item.initiated_by_user_id, target_url=url_for("withdrawals"), email=True, immediate=True)
        kikoba_notify("Withdrawal approved", f"Your withdrawal {item.reference} approved. Total: TZS {fmt(item.amount)}; shares: {fmt(share_take)}; social: {fmt(social_take)}.",
            "Approval", member_id=item.member_id, target_url=url_for("withdrawals"), email=True, immediate=True)
        db.session.commit(); deliver_immediate_kikoba_emails()
        flash(f"Withdrawal approved and posted. Shares: TZS {fmt(share_take)}; social: TZS {fmt(social_take)}. M-Koba cash movement recorded.","success")
        return redirect(url_for("withdrawals"))

    @app.route("/notifications", endpoint="notifications")
    @login_required
    def notification_centre():
        u=current_user(); q=KikobaNotification.query.filter(or_(KikobaNotification.recipient_user_id==u.id,
            KikobaNotification.recipient_member_id==u.member_id if u.member_id else False))
        rows=q.order_by(KikobaNotification.created_at.desc()).limit(300).all()
        return render_template("notifications.html",rows=rows)

    @app.route("/notifications/<int:notification_id>/read",methods=["POST"])
    @login_required
    def notification_read(notification_id):
        u=current_user(); item=db.get_or_404(KikobaNotification,notification_id)
        if item.recipient_user_id!=u.id and (not u.member_id or item.recipient_member_id!=u.member_id): abort(403)
        item.is_read=True; db.session.commit()
        return redirect(item.target_url or url_for("notifications"))

    @app.route("/notifications/email-logs")
    @roles_required("Administrator","Chairman")
    def notification_email_logs():
        rows=KikobaEmailDelivery.query.order_by(KikobaEmailDelivery.created_at.desc()).limit(500).all()
        runs=KikobaNotificationPushRun.query.order_by(KikobaNotificationPushRun.started_at.desc()).limit(100).all()
        delivery_counts={status:KikobaEmailDelivery.query.filter_by(status=status).count() for status in ["Queued","Sending","Sent","Failed"]}
        recipient_counts={"unverified":KikobaNotificationRecipient.query.filter_by(verified=False).count(),
            "disabled":KikobaNotificationRecipient.query.filter_by(enabled=False).count(),
            "missing":KikobaNotificationRecipient.query.filter(or_(KikobaNotificationRecipient.email.is_(None),KikobaNotificationRecipient.email=="")).count()}
        return render_template("email_logs.html",rows=rows,runs=runs,smtp_status=kikoba_smtp_status(),
            delivery_counts=delivery_counts,recipient_counts=recipient_counts)

    @app.route("/notifications/email-logs/<int:delivery_id>/retry",methods=["POST"])
    @roles_required("Administrator","Chairman")
    def retry_email(delivery_id):
        item=db.get_or_404(KikobaEmailDelivery,delivery_id)
        if item.status not in {"Failed","Queued"}: abort(409)
        item.status="Queued"; item.last_error=None; delivery_id=item.id; db.session.commit()
        result=send_kikoba_delivery_ids([delivery_id])
        flash("Email retry processed immediately. Check its delivery status in the log.","success" if result["sent"] else "warning")
        return redirect(url_for("notification_email_logs"))

    @app.route("/notifications/email-management",methods=["GET","POST"])
    @roles_required("Administrator")
    def notification_email_management():
        if request.method == "POST":
            target_type=request.form.get("target_type", "member")
            target_id=request.form.get("target_id", type=int)
            email=request.form.get("email", "").strip()
            if target_type not in {"member", "user"} or not target_id or "@" not in email:
                flash("Select a valid member/user and enter a valid email address.", "danger")
            elif (target_type == "member" and not db.session.get(Member,target_id)) or (target_type == "user" and not db.session.get(User,target_id)):
                flash("The selected account could not be found.", "danger")
            else:
                item=KikobaNotificationRecipient.query.filter_by(target_type=target_type,target_id=target_id).first()
                if not item:
                    item=KikobaNotificationRecipient(target_type=target_type,target_id=target_id,email=email)
                    db.session.add(item)
                item.email=email
                item.verified=(request.form.get("verified") == "on")
                item.enabled=(request.form.get("enabled") == "on")
                cats=request.form.getlist("categories")
                item.categories_json=json.dumps(cats)
                db.session.commit()
                flash("Notification email settings saved by Administrator.", "success")
            return redirect(url_for("notification_email_management"))
        recipients=KikobaNotificationRecipient.query.order_by(KikobaNotificationRecipient.target_type,KikobaNotificationRecipient.target_id).all()
        return render_template("email_management.html", recipients=recipients, members=Member.query.order_by(Member.full_name).all(), users=User.query.order_by(User.full_name).all())

    @app.route("/notifications/email-templates")
    @roles_required("Administrator")
    def notification_email_templates():
        # Standard templates are generated by the application, not drafted by admins.
        ensure_kikoba_email_templates(); db.session.commit()
        return render_template("email_templates.html",rows=KikobaEmailTemplate.query.order_by(KikobaEmailTemplate.template_key).all())

    def generate_kikoba_reminders(source="automatic"):
        """Generate Kikoba notifications and email outbox rows independently and idempotently."""
        if not _REMINDER_GENERATION_LOCK.acquire(blocking=False):
            return {"locked":True,"candidates_found":0,"notifications_created":0,"emails_queued":0,
                    "emails_sent":0,"emails_failed":0,"skipped_recipients":0,"duplicate_suppressed":0,"details":[]}
        run=None
        try:
            # PostgreSQL advisory transaction lock also protects across Render instances.
            if db.engine.dialect.name == "postgresql":
                got_lock=db.session.execute(text("SELECT pg_try_advisory_xact_lock(:key)"),{"key":_REMINDER_ADVISORY_LOCK_KEY}).scalar()
                if not got_lock:
                    db.session.rollback()
                    return {"locked":True,"candidates_found":0,"notifications_created":0,"emails_queued":0,
                            "emails_sent":0,"emails_failed":0,"skipped_recipients":0,"duplicate_suppressed":0,"details":[]}
            run=KikobaNotificationPushRun(source=source,status="Running")
            db.session.add(run); db.session.flush()
            today=date.today()
            stats={"locked":False,"candidates_found":0,"notifications_created":0,"emails_queued":0,
                   "emails_sent":0,"emails_failed":0,"skipped_recipients":0,"duplicate_suppressed":0,"details":[]}
            def record(title, member, category, result):
                if result.get("notification_created"): stats["notifications_created"]+=1
                if result.get("email_queued"): stats["emails_queued"]+=1
                elif result.get("skip_reason"):
                    reason=result["skip_reason"]
                    if reason=="Duplicate notification prevention": stats["duplicate_suppressed"]+=1
                    else: stats["skipped_recipients"]+=1
                    stats["details"].append({"recipient":member.full_name if member else title,"category":category,"reason":reason})
            def email_exists_recently(member_id, user_id, category, subject):
                target_type,target_id=("member",member_id) if member_id else ("user",user_id)
                setting,address=_notification_email(target_type,target_id)
                if not address: return False
                return KikobaEmailDelivery.query.filter_by(recipient_email=address,category=category,subject=subject).filter(
                    KikobaEmailDelivery.status.in_(["Queued","Sending","Sent"]),
                    KikobaEmailDelivery.created_at>=datetime.utcnow()-timedelta(hours=48)).first() is not None

            # Upcoming loan instalments: due in 3 days, 1 day, or today.
            due_dates=[today+timedelta(days=3),today+timedelta(days=1),today]
            due_rows=LoanInstallment.query.filter(LoanInstallment.due_date.in_(due_dates)).all()
            for inst in due_rows:
                loan=db.session.get(Loan,inst.loan_id)
                if not loan or loan.status in {"Closed","Fully Paid","Cancelled"}: continue
                principal=max(Decimal("0"),money(inst.principal_due)-money(inst.principal_paid))
                interest=max(Decimal("0"),money(inst.interest_due)-money(inst.interest_paid))
                if principal+interest<=0: continue
                stats["candidates_found"]+=1
                days=(inst.due_date-today).days
                label="due today" if days==0 else f"due in {days} day(s)"
                title=f"Loan repayment reminder — {label}"
                body=f"Your instalment {inst.installment_no} for loan {loan.loan_no} is {label} ({inst.due_date.isoformat()}). Principal due: {fmt(principal)} TZS; interest due: {fmt(interest)} TZS."
                already=KikobaNotification.query.filter_by(recipient_member_id=loan.member_id,title=title).filter(
                    KikobaNotification.created_at>=datetime.combine(today,datetime.min.time())).first()
                member=db.session.get(Member,loan.member_id)
                if already:
                    if email_exists_recently(loan.member_id,None,"Loan repayment reminder",title):
                        stats["duplicate_suppressed"]+=1
                        continue
                    result=kikoba_notify(title,body,"Loan repayment reminder",member_id=loan.member_id,target_url="/loans",email=True,in_app=False)
                else:
                    result=kikoba_notify(title,body,"Loan repayment reminder",member_id=loan.member_id,target_url="/loans",email=True)
                record(title,member,"Loan repayment reminder",result)

            # Detailed overdue loan statement. In-app reminder dedupe and email
            # 48-hour suppression are separate: only a real queued/sent email
            # suppresses another email; Failed or excluded emails remain eligible.
            overdue=LoanInstallment.query.filter(LoanInstallment.due_date<today).order_by(LoanInstallment.due_date,LoanInstallment.installment_no).all()
            by_member={}
            for inst in overdue:
                p=max(Decimal("0"),money(inst.principal_due)-money(inst.principal_paid))
                i=max(Decimal("0"),money(inst.interest_due)-money(inst.interest_paid))
                if p+i<=0: continue
                loan=db.session.get(Loan,inst.loan_id)
                if loan and loan.status not in {"Closed","Fully Paid","Cancelled"}:
                    by_member.setdefault(loan.member_id,[]).append((loan,inst,p,i,p+i))
            stats["candidates_found"]+=len(by_member)
            for mid,items in by_member.items():
                title="Overdue loan repayment statement"
                member=items[0][0].member
                existing_notice=KikobaNotification.query.filter_by(recipient_member_id=mid,title=title).order_by(KikobaNotification.created_at.desc()).first()
                if not existing_notice or (datetime.utcnow()-existing_notice.created_at).total_seconds()>=48*60*60:
                    total_p=sum((x[2] for x in items),Decimal("0")); total_i=sum((x[3] for x in items),Decimal("0")); total=total_p+total_i
                    oldest=max((today-x[1].due_date).days for x in items)
                    lines=[f"Dear {member.full_name if member else 'Member'},","","Our records indicate that one or more loan instalments remain unpaid after their due dates. This is a detailed statement of the outstanding amounts currently recorded in KIKOBA SMART.","",f"MEMBER: {member.full_name if member else 'Member'}",f"LOAN ACCOUNTS WITH OVERDUE INSTALMENTS: {len(set(x[0].loan_no for x in items))}",f"OVERDUE INSTALMENTS: {len(items)}",f"OLDEST OVERDUE: {oldest} day(s)","","OVERDUE INSTALMENT DETAILS","----------------------------------------------------------------"]
                    for loan,inst,p,i,out in items:
                        lines.extend([f"Loan reference: {loan.loan_no}",f"Instalment: {inst.installment_no} of {loan.installments}",f"Due date: {inst.due_date.strftime('%d %B %Y')}",f"Days overdue: {(today-inst.due_date).days}",f"Principal originally due: TZS {fmt(inst.principal_due)}",f"Principal paid: TZS {fmt(inst.principal_paid)}",f"Principal outstanding: TZS {fmt(p)}",f"Interest originally due: TZS {fmt(inst.interest_due)}",f"Interest paid: TZS {fmt(inst.interest_paid)}",f"Interest outstanding: TZS {fmt(i)}",f"INSTALMENT OUTSTANDING: TZS {fmt(out)}","----------------------------------------------------------------"])
                    lines.extend(["","TOTAL OVERDUE SUMMARY",f"Outstanding principal: TZS {fmt(total_p)}",f"Outstanding interest: TZS {fmt(total_i)}",f"TOTAL AMOUNT OVERDUE: TZS {fmt(total)}","","Please arrange payment. If you have already paid, provide the payment date, amount and transaction reference to the Treasurer for verification. Contact group leadership if you need to discuss a repayment arrangement.","","This notice is repeated every two days while an overdue balance remains.","","Regards,","VISIONARIES COOPERATIVE – KIKOBA SMART"])
                    result=kikoba_notify(title,"\n".join(lines),"Overdue reminder",member_id=mid,target_url="/overdues",email=True)
                    record(title,member,"Overdue reminder",result)
                else:
                    stats["duplicate_suppressed"]+=1
                    # An existing in-app notice does not suppress an email retry.
                    setting,address=_notification_email("member",mid)
                    if address:
                        email_recent=KikobaEmailDelivery.query.filter_by(recipient_email=address,category="Overdue reminder",subject=title).filter(
                            KikobaEmailDelivery.status.in_(["Queued","Sending","Sent"]),
                            KikobaEmailDelivery.created_at>=datetime.utcnow()-timedelta(hours=48)).first()
                        if not email_recent:
                            total_p=sum((x[2] for x in items),Decimal("0")); total_i=sum((x[3] for x in items),Decimal("0")); total=total_p+total_i
                            body=f"Dear {member.full_name if member else 'Member'},\n\nYour overdue loan instalments remain outstanding. Total principal: TZS {fmt(total_p)}; interest: TZS {fmt(total_i)}; total overdue: TZS {fmt(total)}. Please contact group leadership."
                            result=kikoba_notify(title,body,"Overdue reminder",member_id=mid,target_url="/overdues",email=True,in_app=False)
                            record(title,member,"Overdue reminder",result)
                        else:
                            stats["duplicate_suppressed"]+=1
                    else:
                        result=kikoba_notify(title,"", "Overdue reminder",member_id=mid,email=True,in_app=False)
                        record(title,member,"Overdue reminder",result)

            # Contribution arrears
            overdue_rows=overdue_obligations(today)
            overdue_by_member={}
            for row in overdue_rows:
                if row["kind"] in {"SHARE","SOCIAL"}:
                    overdue_by_member.setdefault(row["member"].id,[]).append(row)
            stats["candidates_found"]+=len(overdue_by_member)
            for mid,items in overdue_by_member.items():
                title="Overdue contribution reminder"
                existing=KikobaNotification.query.filter_by(recipient_member_id=mid,title=title).filter(
                    KikobaNotification.created_at>=datetime.combine(today,datetime.min.time())).first()
                total=sum((x["outstanding"] for x in items),Decimal("0")); member=items[0]["member"]
                body=f"Your outstanding SHARE/SOCIAL contribution obligations total {fmt(total)} TZS. Please make payment or contact the group leadership."
                if existing:
                    if email_exists_recently(mid,None,"Overdue contribution",title):
                        stats["duplicate_suppressed"]+=1; continue
                    result=kikoba_notify(title,body,"Overdue contribution",member_id=mid,target_url="/overdues",email=True,in_app=False)
                else:
                    result=kikoba_notify(title,body,"Overdue contribution",member_id=mid,target_url="/overdues",email=True)
                record(title,member,"Overdue contribution",result)

            # Monthly statements and administrator report on day one.
            if today.day==1:
                previous=today.replace(day=1)-timedelta(days=1); first=previous.replace(day=1)
                for member in Member.query.filter_by(active=True).all():
                    title=f"Monthly contribution statement — {previous.strftime('%B %Y')}"
                    existing=KikobaNotification.query.filter_by(recipient_member_id=member.id,title=title).first()
                    body=f"Your contribution statement for {previous.strftime('%B %Y')} is available in the portal. Sign in to view or print your PDF statement."
                    if existing and email_exists_recently(member.id,None,"Monthly statement",title):
                        stats["duplicate_suppressed"]+=1; continue
                    result=kikoba_notify(title,body,"Monthly statement",member_id=member.id,target_url=f"/contributions/reports/export.pdf?start={first.isoformat()}&end={previous.isoformat()}",email=True,in_app=not bool(existing))
                    record(title,member,"Monthly statement",result)
                admin_title=f"Consolidated contribution report — {previous.strftime('%B %Y')}"
                admin_body=f"The consolidated group contribution report for {previous.strftime('%B %Y')} is ready. Sign in to the Kikoba Smart administrator portal to review and export the report."
                for admin_user in User.query.filter(User.role.in_(["Administrator","Chairman"]),User.active.is_(True)).all():
                    existing=KikobaNotification.query.filter_by(recipient_user_id=admin_user.id,title=admin_title).first()
                    if existing and email_exists_recently(None,admin_user.id,"Administrator report",admin_title):
                        stats["duplicate_suppressed"]+=1; continue
                    result=kikoba_notify(admin_title,admin_body,"Administrator report",user_id=admin_user.id,target_url="/contributions/reports?report_type=group",email=True,in_app=not bool(existing))
                    record(admin_title,None,"Administrator report",result)
            run.candidates_found=stats["candidates_found"]
            run.notifications_created=stats["notifications_created"]
            run.emails_queued=stats["emails_queued"]
            run.skipped_recipients=stats["skipped_recipients"]
            run.duplicate_suppressed=stats["duplicate_suppressed"]
            run.details_json=json.dumps(stats["details"])
            run.status="Success"; run.completed_at=datetime.utcnow()
            db.session.commit()
            stats["reminder_candidates_processed"]=stats["candidates_found"]
            return stats
        except Exception as exc:
            db.session.rollback()
            try:
                failed_run=KikobaNotificationPushRun(source=source,status="Failed",details_json=json.dumps([{"error":str(exc)[:1000]}]),completed_at=datetime.utcnow())
                db.session.add(failed_run); db.session.commit()
            except Exception:
                db.session.rollback()
            raise
        finally:
            _REMINDER_GENERATION_LOCK.release()

    @app.cli.command("queue-kikoba-reminders")
    def queue_kikoba_reminders():
        result=generate_kikoba_reminders(source="flask-cli")
        if result.get("locked"):
            print("Reminder generation skipped: another run is already in progress.")
        else:
            print(json.dumps({k:v for k,v in result.items() if k!="details"},sort_keys=True))
            if result.get("details"):
                print("Recipient exclusions: " + json.dumps(result["details"]))

    def kikoba_smtp_status():
        """Report presence of SMTP settings without exposing credential values."""
        username=os.getenv("SMTP_USERNAME")
        required={"SMTP_HOST":os.getenv("SMTP_HOST"),"SMTP_USERNAME":username,
            "SMTP_PASSWORD":os.getenv("SMTP_PASSWORD"),"SMTP_FROM":os.getenv("SMTP_FROM") or username}
        missing=[key for key,value in required.items() if not value]
        return {"active":not missing,"missing":missing}

    @app.cli.command("check-kikoba-email-config")
    def check_kikoba_email_config():
        status=kikoba_smtp_status()
        if status["active"]:
            print("Gmail SMTP configuration: CONFIGURED (credentials are present; authentication not yet tested).")
        else:
            print("Gmail SMTP configuration: INCOMPLETE. Missing: " + ", ".join(status["missing"]))
        queued=KikobaEmailDelivery.query.filter_by(status="Queued").count()
        failed=KikobaEmailDelivery.query.filter_by(status="Failed").count()
        unverified=KikobaNotificationRecipient.query.filter_by(verified=False).count()
        disabled=KikobaNotificationRecipient.query.filter_by(enabled=False).count()
        print(f"Email queue: {queued} queued, {failed} failed. Recipient settings: {unverified} unverified, {disabled} disabled.")

    @app.cli.command("test-kikoba-email")
    def test_kikoba_email():
        """Authenticate with Gmail and send a real test email to SMTP_FROM/SMTP_USERNAME."""
        status=kikoba_smtp_status()
        if not status["active"]:
            raise RuntimeError("Gmail SMTP configuration is incomplete: " + ", ".join(status["missing"]))
        host=os.getenv("SMTP_HOST"); port=int(os.getenv("SMTP_PORT","587")); username=os.getenv("SMTP_USERNAME")
        password=os.getenv("SMTP_PASSWORD"); sender=os.getenv("SMTP_FROM") or username
        msg=EmailMessage(); msg["Subject"]="Kikoba Smart SMTP delivery test"; msg["From"]=sender; msg["To"]=sender
        msg.set_content("This is a test email from Kikoba Smart. Gmail SMTP authentication and message submission succeeded.")
        if port == 465:
            with smtplib.SMTP_SSL(host,port,timeout=30,context=ssl.create_default_context()) as server:
                server.login(username,password); server.send_message(msg)
        else:
            with smtplib.SMTP(host,port,timeout=30) as server:
                server.ehlo(); server.starttls(context=ssl.create_default_context()); server.ehlo()
                server.login(username,password); server.send_message(msg)
        print(f"SMTP authentication and test-message submission succeeded for {sender}.")

    @app.cli.command("send-kikoba-emails")
    def send_kikoba_emails():
        result=process_kikoba_email_queue(100)
        print(f"Email worker result: {result['sent']} sent, {result['failed']} failed, {result['skipped']} skipped.")

    @app.route("/loans",methods=["GET","POST"])
    @login_required
    def loans():
        # Members have view-only access. Loan issuance is restricted to group leaders.
        loan_leader_roles = ["Administrator", "Chairman", "Secretary", "Treasurer"]
        if request.method == "POST" and current_user().role not in loan_leader_roles:
            abort(403)
        if request.method=="POST":
            d=date.fromisoformat(request.form["disbursement_date"]); first=date.fromisoformat(request.form["first_due"])
            if d<date(2026,11,1): flash("For opening loans dated on or before 30 October 2026, use the Outstanding Loans upload. New loans can be posted from 1 November 2026 onward.","danger"); return redirect(url_for("loans"))
            p=money(request.form["principal"]); rate=money(request.form["rate"]); n=int(request.form["installments"])
            if p<=0 or n<1 or n>60 or rate<0: flash("Check principal, rate and installment count.","danger"); return redirect(url_for("loans"))
            interest=money(p*rate/Decimal("100"))
            loan=Loan(loan_no="LN-"+secrets.token_hex(5).upper(),member_id=int(request.form["member_id"]),principal=p,
                rate=rate,interest_total=interest,installments=n,first_due=first,disbursement_date=d,created_by=current_user().id)
            db.session.add(loan); db.session.flush(); build_schedule(loan)
            db.session.add(Transaction(reference=loan.loan_no+"-OUT",member_id=loan.member_id,loan_id=loan.id,txn_type="Disbursement",
                category="LOAN_DISBURSEMENT",amount=p,transaction_date=d,description="Loan disbursement",created_by=current_user().id))
            db.session.commit(); flash("Loan and repayment schedule created.","success"); return redirect(url_for("loans"))
        loan_search=request.args.get("search","").strip()
        loan_query=Loan.query.join(Member).order_by(Loan.disbursement_date.desc())
        if current_user().role=="Member":
            loan_query=loan_query.filter(Loan.member_id==current_user().member_id)
        if loan_search:
            pattern=f"%{loan_search}%"
            loan_query=loan_query.filter(or_(Loan.loan_no.ilike(pattern),
                Member.full_name.ilike(pattern),Member.member_no.ilike(pattern)))
        ls=loan_query.all()
        return render_template("loans.html",members=Member.query.filter_by(active=True).all(),
            loans=ls,loan_search=loan_search)
    @app.route("/loans/<int:loan_id>/receipt.pdf")
    @login_required
    def loan_receipt(loan_id):
        loan=db.get_or_404(Loan,loan_id); u=current_user()
        if u.role=="Member" and u.member_id!=loan.member_id: abort(403)
        if u.role not in ["Administrator","Chairman","Secretary","Treasurer","Accountant","Member"]: abort(403)
        buff=io.BytesIO(); pdf=canvas.Canvas(buff,pagesize=A4); width,height=A4; y=height-55
        pdf.setTitle(f"Loan Receipt {loan.loan_no}")
        pdf.setFont("Helvetica-Bold",17); pdf.drawString(48,y,"VISIONARIES SMART KIKOBA"); y-=28
        pdf.setFont("Helvetica-Bold",13); pdf.drawString(48,y,"LOAN RECEIPT & REPAYMENT PLAN"); y-=30
        pdf.setFont("Helvetica",10)
        details=[("Loan reference",loan.loan_no),("Member",f"{loan.member.member_no} - {loan.member.full_name}"),("Disbursement date",loan.disbursement_date.strftime("%d %b %Y")),("Principal (TZS)",fmt(loan.principal)),("Flat interest rate",f"{loan.rate}%"),("Total interest (TZS)",fmt(loan.interest_total)),("Total repayable (TZS)",fmt(money(loan.principal)+money(loan.interest_total))),("Repayment instalments",str(loan.installments)),("First due date",loan.first_due.strftime("%d %b %Y"))]
        for label,value in details:
            pdf.setFont("Helvetica-Bold",10); pdf.drawString(48,y,label+":")
            pdf.setFont("Helvetica",10); pdf.drawString(205,y,str(value)); y-=19
        y-=10; pdf.setFont("Helvetica-Bold",10)
        for x,label in [(48,"No."),(90,"Due date"),(190,"Principal (TZS)"),(310,"Interest (TZS)"),(430,"Total (TZS)")]: pdf.drawString(x,y,label)
        y-=8; pdf.line(48,y,545,y); y-=17; pdf.setFont("Helvetica",9)
        for inst in loan.schedules:
            if y<65: pdf.showPage(); y=height-55; pdf.setFont("Helvetica",9)
            total=money(inst.principal_due)+money(inst.interest_due)
            for x,value in [(48,str(inst.installment_no)),(90,inst.due_date.strftime("%d %b %Y")),(190,fmt(inst.principal_due)),(310,fmt(inst.interest_due)),(430,fmt(total))]: pdf.drawString(x,y,value)
            y-=17
        p_out,i_out=loan_outstanding(loan); y-=15; pdf.setFont("Helvetica-Bold",10)
        pdf.drawString(48,y,f"Outstanding principal: TZS {fmt(p_out)}"); y-=18
        pdf.drawString(48,y,f"Outstanding interest: TZS {fmt(i_out)}"); y-=28
        pdf.setFont("Helvetica-Oblique",8); pdf.drawString(48,y,"This receipt is system-generated. Retain it as evidence of the loan and agreed repayment schedule.")
        pdf.save(); buff.seek(0)
        return send_file(buff,mimetype="application/pdf",as_attachment=True,download_name=f"{loan.loan_no}_Loan_Receipt.pdf")
    @app.route("/loans/<int:loan_id>/repay",methods=["POST"])
    @roles_required("Administrator","Chairman","Secretary","Treasurer")
    def repay(loan_id):
        loan=db.get_or_404(Loan,loan_id)
        try:
            d=date.fromisoformat(request.form["transaction_date"])
            if d<date(2026,11,1): raise ValueError("For repayments dated on or before 30 October 2026, include the cumulative amount in the Outstanding Loans opening upload. New repayments can be posted from 1 November 2026 onward.")
            ref="REP-"+secrets.token_hex(6).upper()
            paid=apply_repayment(loan,request.form["amount"],d,ref,current_user().id)
            p_out,i_out=loan_outstanding(loan)
            loan.status="Closed" if p_out+i_out==0 else "Active"
            kikoba_notify("Loan repayment receipt",f"A repayment of {fmt(paid)} TZS for loan {loan.loan_no} was received on {d.isoformat()}. Outstanding principal: {fmt(p_out)} TZS; interest: {fmt(i_out)} TZS.","Loan repayment",member_id=loan.member_id,target_url=url_for("loan_receipt",loan_id=loan.id),email=True,immediate=True)
            db.session.commit(); deliver_immediate_kikoba_emails(); flash("Repayment allocated to earliest outstanding instalment: interest first, then principal. Email delivery attempted immediately.","success")
        except Exception as e:
            db.session.rollback(); flash(str(e),"danger")
        return redirect(url_for("loans"))
    @app.route("/loan-applications", methods=["GET", "POST"])
    @login_required
    def loan_applications():
        u=current_user()
        if u.role=="Member":
            if not u.member_id: abort(403)
            if request.method=="POST":
                try:
                    amount=money(request.form.get("requested_amount"))
                    months=int(request.form.get("repayment_months", "0"))
                    network=request.form.get("preferred_network", "").strip()
                    phone=request.form.get("mobile_number", "").strip()
                    purpose=request.form.get("purpose", "").strip()
                    due=date.fromisoformat(request.form.get("preferred_first_due", ""))
                    if amount<=0 or months<1 or months>60 or not purpose or not phone or not network:
                        raise ValueError("Complete all fields and enter a positive amount and repayment period between 1 and 60 months.")
                    if LoanApplication.query.filter_by(member_id=u.member_id,status="Pending").first():
                        raise ValueError("You already have a pending loan application. Wait for the leader's decision before submitting another.")
                    appn=LoanApplication(application_no="APP-"+secrets.token_hex(5).upper(),member_id=u.member_id,
                        requested_amount=amount,purpose=purpose,repayment_months=months,preferred_network=network,
                        mobile_number=phone,preferred_first_due=due,submitted_by=u.id)
                    db.session.add(appn); db.session.flush()
                    db.session.commit()
                    flash("Loan application submitted successfully. A group leader will review it.","success")
                except Exception as e:
                    db.session.rollback(); flash(str(e),"danger")
                return redirect(url_for("loan_applications"))
            applications=LoanApplication.query.filter_by(member_id=u.member_id).order_by(LoanApplication.created_at.desc()).all()
            return render_template("loan_applications.html",applications=applications,review_mode=False)
        if u.role not in ["Administrator","Chairman","Secretary","Treasurer"]: abort(403)
        applications=LoanApplication.query.order_by(LoanApplication.created_at.desc()).all()
        return render_template("loan_applications.html",applications=applications,review_mode=True)

    @app.route("/admin/rejected-loan-applications", methods=["GET", "POST"])
    @roles_required("Administrator")
    def admin_rejected_loan_cleanup():
        """Preview and purge only rejected applications with no detectable financial dependencies."""
        def inspect_candidates():
            candidates = LoanApplication.query.filter_by(status="Rejected").order_by(LoanApplication.created_at.asc()).all()
            eligible, blocked = [], []
            inspector = inspect(db.engine)
            schema = inspector.default_schema_name
            # Fail closed if any other table has a foreign key into loan_application.
            external_refs = []
            for table in inspector.get_table_names(schema=schema):
                if table in {"loan_application", "kikoba_rejected_loan_archive"}:
                    continue
                for fk in inspector.get_foreign_keys(table, schema=schema):
                    if fk.get("referred_table") == "loan_application" and fk.get("referred_schema") in (None, schema):
                        external_refs.append(table)
            for a in candidates:
                reasons = []
                if external_refs:
                    reasons.append("Referenced by another table: " + ", ".join(sorted(set(external_refs))))
                if Loan.query.filter_by(member_id=a.member_id).first():
                    reasons.append("Member has an existing loan; application-to-loan linkage cannot be safely ruled out")
                if Transaction.query.filter(Transaction.description.ilike("%" + a.application_no + "%")).first():
                    reasons.append("A financial transaction references this application number")
                if a.approved_amount is not None or a.status != "Rejected":
                    reasons.append("Application is not an unapproved rejected record")
                (blocked if reasons else eligible).append((a, reasons))
            return eligible, blocked

        eligible, blocked = inspect_candidates()
        if request.method == "POST":
            if request.form.get("action") != "purge":
                flash("Select the confirmed cleanup action.", "warning")
                return redirect(url_for("admin_rejected_loan_cleanup"))
            if request.form.get("confirm_text", "").strip() != "DELETE REJECTED APPLICATIONS":
                flash("Confirmation text did not match. No records were changed.", "danger")
                return redirect(url_for("admin_rejected_loan_cleanup"))
            try:
                # Recompute eligibility inside the transaction; never trust the earlier preview.
                eligible, blocked = inspect_candidates()
                for a, _ in eligible:
                    snapshot = {"application_no": a.application_no, "member_id": a.member_id,
                        "requested_amount": str(a.requested_amount), "purpose": a.purpose,
                        "repayment_months": a.repayment_months, "preferred_network": a.preferred_network,
                        "mobile_number": a.mobile_number, "preferred_first_due": a.preferred_first_due.isoformat(),
                        "status": a.status, "leader_notes": a.leader_notes,
                        "approved_amount": str(a.approved_amount) if a.approved_amount is not None else None,
                        "approved_rate": str(a.approved_rate) if a.approved_rate is not None else None,
                        "reviewed_by": a.reviewed_by, "submitted_by": a.submitted_by,
                        "created_at": a.created_at.isoformat() if a.created_at else None,
                        "reviewed_at": a.reviewed_at.isoformat() if a.reviewed_at else None}
                    db.session.add(KikobaRejectedLoanArchive(original_application_id=a.id,
                        application_no=a.application_no, member_id=a.member_id,
                        snapshot_json=json.dumps(snapshot, ensure_ascii=False),
                        archived_by_user_id=current_user().id))
                    db.session.delete(a)
                db.session.commit()
                flash(f"Safely removed {len(eligible)} rejected application(s). Audit snapshots were retained in the Kikoba archive. {len(blocked)} record(s) were blocked.", "success")
            except Exception as e:
                db.session.rollback()
                flash(f"Cleanup was rolled back; no partial deletion was committed. {e}", "danger")
            return redirect(url_for("admin_rejected_loan_cleanup"))
        return render_template("admin_rejected_loan_cleanup.html", eligible=eligible, blocked=blocked)

    @app.route("/loan-applications/<int:application_id>/decision", methods=["POST"])
    @roles_required("Administrator","Chairman","Secretary","Treasurer")
    def loan_application_decision(application_id):
        a=db.get_or_404(LoanApplication,application_id)
        if a.status!="Pending":
            flash("This application has already been reviewed.","warning"); return redirect(url_for("loan_applications"))
        decision=request.form.get("decision")
        notes=request.form.get("leader_notes", "").strip()
        try:
            if decision=="reject":
                if not notes: raise ValueError("Provide a reason when rejecting an application.")
                a.status="Rejected"; a.leader_notes=notes; a.reviewed_by=current_user().id; a.reviewed_at=datetime.utcnow()
                db.session.commit(); flash("Loan application rejected. The member can see the decision and reason.","success")
            elif decision=="approve":
                amount=money(request.form.get("approved_amount") or a.requested_amount)
                rate=money(request.form.get("approved_rate") or "10")
                first=date.fromisoformat(request.form.get("first_due") or a.preferred_first_due.isoformat())
                months=int(request.form.get("repayment_months") or a.repayment_months)
                if amount<=0 or rate<0 or months<1 or months>60: raise ValueError("Check approved amount, interest rate and repayment months.")
                disb=date.today()
                if first < disb: raise ValueError("The first repayment due date must be on or after the approval/disbursement date.")
                loan=Loan(loan_no="LN-"+secrets.token_hex(5).upper(),member_id=a.member_id,principal=amount,rate=rate,
                    interest_total=money(amount*rate/Decimal("100")),installments=months,first_due=first,
                    disbursement_date=disb,created_by=current_user().id)
                db.session.add(loan); db.session.flush(); build_schedule(loan)
                db.session.add(Transaction(reference=loan.loan_no+"-OUT",member_id=loan.member_id,loan_id=loan.id,
                    txn_type="Disbursement",category="LOAN_DISBURSEMENT",amount=amount,transaction_date=disb,
                    description=f"Loan disbursement from approved application {a.application_no}; mobile network {a.preferred_network}",created_by=current_user().id))
                a.status="Approved"; a.approved_amount=amount; a.approved_rate=rate; a.leader_notes=notes
                a.reviewed_by=current_user().id; a.reviewed_at=datetime.utcnow()
                db.session.commit(); flash(f"Application approved and loan {loan.loan_no} created in Loan Tracking.","success")
            else: raise ValueError("Select Approve or Reject.")
        except Exception as e:
            db.session.rollback(); flash(str(e),"danger")
        return redirect(url_for("loan_applications"))

    @app.route("/contributions/reallocate", methods=["GET", "POST"])
    @roles_required("Administrator")
    def contribution_reallocation():
        if request.method == "POST":
            try:
                source_type = (request.form.get("source_type") or "receipt").strip()
                member_id = int(request.form.get("member_id"))
                category = (request.form.get("category") or "").upper()
                source_period = request.form.get("source_period", "").strip()
                target_period = request.form.get("target_period", "").strip()
                amount = money(request.form.get("amount"))
                if category not in {"SHARE", "SOCIAL"} or amount <= 0 or source_period == target_period:
                    raise ValueError("Select SHARE or SOCIAL, enter a positive amount and choose different months.")
                for period_value in (source_period, target_period):
                    date.fromisoformat(period_value + "-01")
                if source_type == "opening":
                    approved_batches = OpeningBatch.query.filter_by(status="Approved").all()
                    balances = (OpeningBalance.query.join(OpeningBatch, OpeningBalance.batch_id == OpeningBatch.id)
                        .filter(OpeningBalance.member_id == member_id, OpeningBatch.status == "Approved").all())
                    balance_total = sum((money(getattr(b, "share" if category == "SHARE" else "social")) for b in balances), Decimal("0"))
                    current = (db.session.query(func.coalesce(func.sum(OpeningContributionAllocation.amount), 0))
                        .filter(OpeningContributionAllocation.member_id == member_id,
                                OpeningContributionAllocation.category == category,
                                OpeningContributionAllocation.period == source_period).scalar())
                    # First-time opening attribution defaults to October 2026; initialize once from the approved opening balance.
                    if not OpeningContributionAllocation.query.filter_by(member_id=member_id, category=category).first():
                        if source_period != "2026-10":
                            raise ValueError("Opening SHARE/SOCIAL balances are initially attributed to October 2026. Reallocate from October first.")
                        remaining = balance_total
                        for b in balances:
                            val = money(getattr(b, "share" if category == "SHARE" else "social"))
                            if val:
                                db.session.add(OpeningContributionAllocation(opening_balance_id=b.id, member_id=member_id, period="2026-10", category=category, amount=val, created_by=current_user().id))
                        db.session.flush()
                        current = balance_total
                    if money(current or 0) < amount:
                        raise ValueError(f"Only TZS {fmt(current or 0)} is available in the selected opening month.")
                    source_rows = (OpeningContributionAllocation.query.filter_by(member_id=member_id, category=category, period=source_period)
                        .order_by(OpeningContributionAllocation.id.asc()).all())
                    left = amount
                    for row in source_rows:
                        take = min(money(row.amount), left)
                        if not take: continue
                        row.amount = money(row.amount) - take
                        dest = OpeningContributionAllocation.query.filter_by(opening_balance_id=row.opening_balance_id, member_id=member_id, category=category, period=target_period).first()
                        if dest: dest.amount = money(dest.amount) + take
                        else: db.session.add(OpeningContributionAllocation(opening_balance_id=row.opening_balance_id, member_id=member_id, category=category, period=target_period, amount=take, created_by=current_user().id))
                        left -= take
                        if left <= 0: break
                    if left > 0: raise ValueError("Unable to allocate the full opening amount; no changes were saved.")
                else:
                    source_date = date.fromisoformat(source_period + "-01")
                    source_end = date(source_date.year, source_date.month, monthrange(source_date.year, source_date.month)[1])
                    receipts = (Transaction.query.filter_by(member_id=member_id, category=category, status="Posted")
                        .filter(Transaction.period_id.isnot(None)).all())
                    receipts = [tx for tx in receipts if tx.period and tx.period.period == source_period]
                    available = sum((money(tx.amount) for tx in receipts), Decimal("0"))
                    if available < amount:
                        raise ValueError(f"Only TZS {fmt(available)} is available in posted receipts for {source_period}.")
                    # Move whole receipts only: never split a posted transaction or change its accounting date.
                    left = amount
                    for tx in receipts:
                        if money(tx.amount) > left:
                            continue
                        dest_period = ContributionPeriod.query.filter_by(period=target_period).first()
                        if not dest_period:
                            dest_period = ContributionPeriod(period=target_period, financial_year=f"{target_period[:4]}/{int(target_period[:4])+1}")
                            db.session.add(dest_period); db.session.flush()
                        tx.period_id = dest_period.id
                        for alloc in ContributionWeekAllocation.query.filter_by(transaction_id=tx.id).all(): alloc.period = target_period
                        left -= money(tx.amount)
                        if left == 0: break
                    if left > 0:
                        raise ValueError("The requested amount cannot be moved exactly using whole posted receipts. Select an amount equal to one or more complete receipts.")
                db.session.commit()
                flash(f"Successfully reallocated TZS {fmt(amount)} {category} from {source_period} to {target_period}.", "success")
            except Exception as e:
                db.session.rollback(); flash(f"Reallocation not completed: {e}", "danger")
            return redirect(url_for("contribution_reallocation"))
        members = Member.query.order_by(Member.member_no).all()
        history = (OpeningContributionAllocation.query.order_by(OpeningContributionAllocation.created_at.desc()).limit(100).all())
        return render_template("contribution_reallocation.html", members=members, history=history)

    @app.route("/opening",methods=["GET","POST"])
    @roles_required("Administrator","Chairman","Accountant")
    def opening():
        if request.method=="POST":
            action=request.form.get("action")
            if action=="manual":
                opening_date=date.fromisoformat(request.form.get("opening_date") or "2026-10-31")
                if opening_date != date(2026,10,31):
                    flash("This version uses 31 October 2026 as the opening balance date.","danger")
                    return redirect(url_for("opening"))
                batch=OpeningBatch(batch_ref="OPEN-"+secrets.token_hex(5).upper(),opening_date=opening_date,mpesa_opening=Decimal("0"),prepared_by=current_user().id)
                db.session.add(batch); db.session.flush()
                for m in Member.query.filter_by(active=True).all():
                    vals={k:money(request.form.get(f"{k}_{m.id}",0)) for k in ["share","social","penalty","loan_principal","loan_interest","adjustment"]}
                    if vals["loan_principal"] or vals["loan_interest"]:
                        flash("Do not enter aggregate loan balances in the 31 October opening sheet. Upload each loan separately so its instalments can be tracked individually.","danger")
                        db.session.rollback(); return redirect(url_for("opening"))
                    if any(vals.values()):
                        db.session.add(OpeningBalance(batch_id=batch.id,member_id=m.id,**vals,adjustment_description=request.form.get(f"desc_{m.id}")))
                db.session.commit(); flash("Opening balance batch saved as Draft. Chairman approval is required.","success")
            elif action=="approve":
                b=db.get_or_404(OpeningBatch,int(request.form["batch_id"]))
                if b.status!="Draft": flash("Only draft opening batches can be approved.","warning")
                else:
                    b.status="Approved"; b.approved_by=current_user().id
                    db.session.commit(); flash("Opening balances approved and locked.","success")
            return redirect(url_for("opening"))
        batches=OpeningBatch.query.order_by(OpeningBatch.created_at.desc()).all()
        batch_cash={b.id: mkoba_opening_cash(b) if b.status=="Approved" else None for b in batches}
        return render_template("opening.html",members=Member.query.filter_by(active=True).all(),
            batches=batches,batch_cash=batch_cash)
    @app.route("/opening/template")
    @roles_required("Administrator","Chairman","Accountant")
    def opening_template():
        wb=Workbook(); ws=wb.active; ws.title="Opening Balances"
        ws.append(["Member No","Member Name","SHARE","SOCIAL","Unpaid Penalty","Loan Principal","Loan Interest","Other Adjustment","Adjustment Description"])
        for m in Member.query.filter_by(active=True).all(): ws.append([m.member_no,m.full_name,0,0,0,0,0,0,""])
        return excel_send(wb,"Visionaries_Opening_Balances_Template.xlsx")
    @app.route("/opening/upload",methods=["POST"])
    @roles_required("Administrator","Accountant")
    def opening_upload():
        f=request.files.get("file")
        if not f: flash("Select an Excel file.","danger"); return redirect(url_for("opening"))
        try:
            wb=load_workbook(f,data_only=True); ws=wb.active
            heads=[str(c.value or "").strip() for c in ws[1]]
            idx={h:i for i,h in enumerate(heads)}
            required=["Member No","SHARE","SOCIAL","Unpaid Penalty","Loan Principal","Loan Interest","Other Adjustment"]
            if any(x not in idx for x in required): raise ValueError("Template columns do not match.")
            opening_date=date.fromisoformat(request.form.get("opening_date") or "2026-10-31")
            if opening_date != date(2026,10,31): raise ValueError("This release is configured for the opening balance date 31 October 2026.")
            batch=OpeningBatch(batch_ref="OPEN-"+secrets.token_hex(5).upper(),opening_date=opening_date,mpesa_opening=Decimal("0"),prepared_by=current_user().id)
            db.session.add(batch); db.session.flush()
            for row in ws.iter_rows(min_row=2,values_only=True):
                if not row[idx["Member No"]]: continue
                m=Member.query.filter_by(member_no=str(row[idx["Member No"]]).strip()).first()
                if not m: raise ValueError(f"Unknown member: {row[idx['Member No']]}")
                vals={"share":money(row[idx["SHARE"]]),"social":money(row[idx["SOCIAL"]]),"penalty":money(row[idx["Unpaid Penalty"]]),
                    "loan_principal":money(row[idx["Loan Principal"]]),"loan_interest":money(row[idx["Loan Interest"]]),
                    "adjustment":money(row[idx["Other Adjustment"]])}
                if vals["loan_principal"] or vals["loan_interest"]:
                    raise ValueError("Set Loan Principal and Loan Interest to zero here. Upload each loan separately using Outstanding Loans as at 30 October 2026.")
                db.session.add(OpeningBalance(batch_id=batch.id,member_id=m.id,**vals,
                    adjustment_description=str(row[idx["Adjustment Description"]] or "") if "Adjustment Description" in idx else ""))
            db.session.commit()
            flash("Opening balance upload saved as Draft. Review and obtain Chairman approval.","success")
        except Exception as e:
            db.session.rollback(); flash(f"Upload rejected: {e}","danger")
        return redirect(url_for("opening"))
    @app.route("/loans/opening-template")
    @roles_required("Administrator","Chairman","Accountant")
    def loan_opening_template():
        wb=Workbook(); ws=wb.active; ws.title="Loan Register"
        ws.append(["Loan No","Member No","Original Loan Date","Original Loan Amount","Flat Interest Rate %","Total Interest Charged (optional)","Total Instalments","Instalments Paid as at 30-Oct-2026","Total Amount Paid as at 30-Oct-2026","Interest Collected as at 30-Oct-2026","Principal Repaid as at 30-Oct-2026","First Instalment Due Date","Loan Status (Active/Closed)","M-Koba Reference (optional)"])
        ws.append(["OPEN-LN-001","REPLACE-WITH-MEMBER-NO","2026-05-15",500000,10,50000,6,2,216666.66,50000,166666.66,"2026-06-15","Active","MK-EXAMPLE-001"])
        ws.append(["OPEN-LN-002","REPLACE-WITH-MEMBER-NO","2026-01-10",300000,10,30000,6,6,330000,30000,300000,"2026-02-10","Closed","MK-EXAMPLE-002"])
        ws.append([])
        ws.append(["IMPORTANT: Import ALL loans: active, partially paid and fully paid/closed. One row per loan. Total interest is calculated as original principal x flat rate % unless Total Interest Charged is entered. Enter actual interest collected and principal repaid separately; their sum should equal Total Amount Paid. If both split amounts are blank, the system allocates total paid interest-first. Repayment History is OPTIONAL. If supplied, it is matched to the cumulative Loan Register totals; differences become Administrator findings. If the history is incomplete or totals differ, after approval the system posts only the cumulative totals as at 30 October 2026 (not the detailed rows), preventing double counting. A Closed loan with a remaining balance is also an Administrator finding."])
        hist=wb.create_sheet("Repayment History")
        hist.append(["Loan No","Repayment Date","M-Koba Receipt/Transaction ID","Total Amount","Interest Component (optional)","Principal Component (optional)"])
        hist.append(["OPEN-LN-001","2026-07-15","MK-EXAMPLE-001A",108333.33,50000,58333.33])
        hist.append(["OPEN-LN-001","2026-08-15","MK-EXAMPLE-001B",108333.33,0,108333.33])
        hist.append(["OPEN-LN-002","2026-07-10","MK-EXAMPLE-002",330000,30000,300000])
        hist.freeze_panes="A2"; hist.auto_filter.ref="A1:F4"
        for col,width in {"A":20,"B":18,"C":34,"D":20,"E":22,"F":22}.items(): hist.column_dimensions[col].width=width
        ws.freeze_panes="A2"; ws.auto_filter.ref="A1:N3"
        for col,width in {"A":20,"B":22,"C":18,"D":22,"E":18,"F":28,"G":18,"H":25,"I":26,"J":28,"K":27,"L":22,"M":24,"N":28}.items(): ws.column_dimensions[col].width=width
        return excel_send(wb,"Visionaries_All_Loans_as_at_30_October_2026.xlsx")

    @app.route("/loans/opening-upload",methods=["POST"])
    @roles_required("Administrator","Accountant")
    def loan_opening_upload():
        f=request.files.get("file")
        if not f:
            flash("Select the historical loan register Excel workbook.","danger"); return redirect(url_for("opening"))
        try:
            workbook_bytes=f.read()
            workbook_hash=hashlib.sha256(workbook_bytes).hexdigest()
            approved_review=LoanImportReview.query.filter_by(workbook_hash=workbook_hash,status="Approved").order_by(LoanImportReview.created_at.desc()).first()
            soft_findings=[]
            wb=load_workbook(io.BytesIO(workbook_bytes),data_only=True)
            sheet_name="Loan Register" if "Loan Register" in wb.sheetnames else ("Outstanding Loans" if "Outstanding Loans" in wb.sheetnames else None)
            if not sheet_name: raise ValueError("Workbook must contain a Loan Register sheet. Download the latest all-loans template.")
            ws=wb[sheet_name]
            headers=[str(c.value or "").strip() for c in ws[1]]; ix={h:i for i,h in enumerate(headers)}
            # Accept the previous V1.3 header for backward compatibility.
            if "Total Amount Paid as at 30-Oct-2026" not in ix and "Amount Paid as at 30-Oct-2026" in ix:
                ix["Total Amount Paid as at 30-Oct-2026"] = ix["Amount Paid as at 30-Oct-2026"]
            required=["Loan No","Member No","Original Loan Date","Original Loan Amount","Flat Interest Rate %","Total Instalments","Instalments Paid as at 30-Oct-2026","Total Amount Paid as at 30-Oct-2026","First Instalment Due Date"]
            missing=[h for h in required if h not in ix]
            if missing: raise ValueError("Missing columns: "+", ".join(missing)+". Download the latest all-loans template.")
            def xdate(value,label):
                if isinstance(value,datetime): return value.date()
                if isinstance(value,date): return value
                try: return date.fromisoformat(str(value)[:10])
                except Exception: raise ValueError(f"Invalid {label}: {value}")
            # Validate every row before adding any database objects. This prevents autoflush
            # from flushing a partially built import while later rows are still being checked.
            prepared=[]; seen=set(); actor=current_user().id
            for rowno,row in enumerate(ws.iter_rows(min_row=2,values_only=True),start=2):
                if not row or not row[ix["Loan No"]]: continue
                no=str(row[ix["Loan No"]]).strip()
                if no in seen or Loan.query.filter_by(loan_no=no).first(): raise ValueError(f"Row {rowno}: duplicate loan number: {no}")
                if len(no)>40: raise ValueError(f"Row {rowno}: loan number must not exceed 40 characters.")
                seen.add(no)
                member_no=str(row[ix["Member No"]] or "").strip(); member=Member.query.filter_by(member_no=member_no).first()
                if not member: raise ValueError(f"Row {rowno}: unknown member number for loan {no}: {member_no}")
                disb=xdate(row[ix["Original Loan Date"]],"original loan date")
                first=xdate(row[ix["First Instalment Due Date"]],"first instalment due date")
                if disb>LOAN_SNAPSHOT_DATE: raise ValueError(f"{no}: original loan date must be on or before 30 October 2026.")
                if first<=disb: raise ValueError(f"{no}: first instalment due date must be after original loan date.")
                principal=money(row[ix["Original Loan Amount"]]); rate=money(row[ix["Flat Interest Rate %"]])
                n=int(row[ix["Total Instalments"]] or 0); paid_n=int(row[ix["Instalments Paid as at 30-Oct-2026"]] or 0)
                total_paid=money(row[ix["Total Amount Paid as at 30-Oct-2026"]])
                interest_col=ix.get("Total Interest Charged (optional)")
                raw_interest=row[interest_col] if interest_col is not None and interest_col<len(row) else None
                interest=money(raw_interest) if raw_interest not in (None,"") else money(principal*rate/Decimal("100"))
                total=principal+interest
                if interest<0: raise ValueError(f"{no}: total interest charged cannot be negative.")
                if principal<=0 or rate<0 or n<1 or n>60 or paid_n<0 or paid_n>n: raise ValueError(f"{no}: invalid principal, rate or instalment count.")
                if total_paid<0 or total_paid>total: raise ValueError(f"{no}: total paid must be between zero and total repayable ({fmt(total)}).")
                i_col=ix.get("Interest Collected as at 30-Oct-2026"); p_col=ix.get("Principal Repaid as at 30-Oct-2026")
                raw_i=row[i_col] if i_col is not None and i_col<len(row) else None
                raw_p=row[p_col] if p_col is not None and p_col<len(row) else None
                if raw_i not in (None,"") or raw_p not in (None,""):
                    if raw_i in (None,"") or raw_p in (None,""): raise ValueError(f"{no}: enter both Interest Collected and Principal Repaid, or leave both blank.")
                    interest_paid=money(raw_i); principal_paid=money(raw_p)
                    if interest_paid<0 or interest_paid>interest or principal_paid<0 or principal_paid>principal: raise ValueError(f"{no}: interest/principal paid exceeds the amount charged/disbursed.")
                    if interest_paid+principal_paid!=total_paid: raise ValueError(f"{no}: interest collected plus principal repaid must equal total amount paid.")
                else:
                    interest_paid=min(total_paid,interest); principal_paid=total_paid-interest_paid
                # The instalment count is checked against the schedule for active loans.
                # A fully settled loan may have been closed early, so its entered status
                # overrides the scheduled-count comparison (but not the balance checks).
                status_col=ix.get("Loan Status (Active/Closed)"); status=str(row[status_col] or "").strip().lower() if status_col is not None and status_col<len(row) else ""
                if status not in ("","active","closed"): raise ValueError(f"{no}: loan status must be Active or Closed.")
                base=(principal/Decimal(n)).quantize(CENT,rounding=ROUND_HALF_UP)
                principal_schedule=[base for _ in range(n-1)]+[principal-base*(n-1)]
                cumulative_due=[]; running=Decimal("0")
                for idx_due,principal_due in enumerate(principal_schedule):
                    running += principal_due + (interest if idx_due==0 else Decimal("0"))
                    cumulative_due.append(running)
                previous_due=cumulative_due[paid_n-1] if paid_n>0 else Decimal("0")
                next_due=cumulative_due[paid_n] if paid_n<n else total
                if paid_n and total_paid+CENT < previous_due:
                    soft_findings.append(f"{no}: paid amount TZS {fmt(total_paid)} is below the scheduled total for {paid_n} fully-paid instalments (TZS {fmt(previous_due)}). This may indicate an incorrect instalment count.")
                if paid_n<n and total_paid > previous_due and total_paid < next_due:
                    soft_findings.append(f"{no}: partial instalment detected. TZS {fmt(total_paid-previous_due)} has been paid towards instalment {paid_n+1}, whose scheduled cumulative amount is TZS {fmt(next_due-previous_due)}. This is allowed but requires Administrator approval.")
                if paid_n<n and total_paid >= next_due+CENT:
                    soft_findings.append(f"{no}: paid amount TZS {fmt(total_paid)} appears to cover more than {paid_n} instalments. Review the number of fully paid instalments.")
                if status=="closed" and (principal_paid!=principal or interest_paid!=interest):
                    soft_findings.append(f"{no}: marked Closed but recorded repayments leave principal/interest outstanding (principal TZS {fmt(principal-principal_paid)}, interest TZS {fmt(interest-interest_paid)}).")
                if principal_paid<principal and paid_n==n:
                    soft_findings.append(f"{no}: all {n} instalments are marked fully paid while principal remains outstanding (TZS {fmt(principal-principal_paid)}).")
                mp_col=ix.get("M-Koba Reference (optional)"); mp_ref=str(row[mp_col] or "").strip() if mp_col is not None and mp_col<len(row) else ""
                token=hashlib.sha1(no.encode("utf-8")).hexdigest()[:10].upper()
                refs=[f"OP-{token}-OUT",f"OP-{token}-I",f"OP-{token}-P"]
                if Transaction.query.filter(Transaction.reference.in_(refs)).first(): raise ValueError(f"{no}: opening transaction reference already exists. Check whether this loan was previously imported.")
                prepared.append(dict(no=no,member=member,disb=disb,first=first,principal=principal,rate=rate,n=n,paid_n=paid_n,
                    interest=interest,total_paid=total_paid,interest_paid=interest_paid,principal_paid=principal_paid,split_supplied=(raw_i not in (None,"") or raw_p not in (None,"")),status=status,mp_ref=mp_ref,token=token))
            if not prepared: raise ValueError("No loan rows were found in the worksheet.")
            # Optional detailed repayment rows retain actual receipt dates and M-Koba references.
            history_by_loan={}
            history_usable={}
            if "Repayment History" in wb.sheetnames:
                hs=wb["Repayment History"]
                hh=[str(c.value or "").strip() for c in hs[1]]; hi={h:i for i,h in enumerate(hh)}
                hrequired=["Loan No","Repayment Date","M-Koba Receipt/Transaction ID","Total Amount","Interest Component (optional)","Principal Component (optional)"]
                hmissing=[h for h in hrequired if h not in hi]
                if hmissing: raise ValueError("Repayment History sheet is missing columns: "+", ".join(hmissing))
                loan_map={x["no"]:x for x in prepared}
                for hrowno,hrow in enumerate(hs.iter_rows(min_row=2,values_only=True),start=2):
                    if not hrow or not hrow[hi["Loan No"]]: continue
                    hno=str(hrow[hi["Loan No"]]).strip()
                    if hno not in loan_map: raise ValueError(f"Repayment History row {hrowno}: loan {hno} is not in the Loan Register sheet.")
                    x=loan_map[hno]; hd=xdate(hrow[hi["Repayment Date"]],"repayment date")
                    if hd<x["disb"] or hd>LOAN_SNAPSHOT_DATE: raise ValueError(f"{hno}: historical repayment date must be between the loan date and 30 October 2026.")
                    htotal=money(hrow[hi["Total Amount"]])
                    raw_hi=hrow[hi["Interest Component (optional)"]]; raw_hp=hrow[hi["Principal Component (optional)"]]
                    if (raw_hi in (None,"") and raw_hp not in (None,"")) or (raw_hp in (None,"") and raw_hi not in (None,"")):
                        raise ValueError(f"Repayment History row {hrowno}: enter both split components or leave both blank for automatic interest-first allocation.")
                    hi_amt=money(raw_hi) if raw_hi not in (None,"") else None
                    hp_amt=money(raw_hp) if raw_hp not in (None,"") else None
                    if htotal<=0 or (hi_amt is not None and (hi_amt<0 or hp_amt<0 or hi_amt+hp_amt!=htotal)):
                        raise ValueError(f"Repayment History row {hrowno}: total must equal interest plus principal and be greater than zero.")
                    href=str(hrow[hi["M-Koba Receipt/Transaction ID"]] or "").strip()
                    history_by_loan.setdefault(hno,[]).append(dict(date=hd,total=htotal,interest=hi_amt,principal=hp_amt,mp_ref=href,row=hrowno))
            # Repayment History is optional. Any mismatch is a review finding; if approved,
            # the importer posts the Loan Register cumulative split only, not the mismatched
            # detail rows, so the same historical cash is never counted twice.
            for x in prepared:
                hrows=sorted(history_by_loan.get(x["no"],[]),key=lambda r:(r["date"],r["row"]))
                history_usable[x["no"]]=False
                if not hrows:
                    continue
                ht_sum=sum((r["total"] for r in hrows),Decimal("0"))
                if ht_sum!=x["total_paid"]:
                    soft_findings.append(f"{x['no']}: Repayment History totals TZS {fmt(ht_sum)} but Loan Register Total Amount Paid is TZS {fmt(x['total_paid'])}; difference TZS {fmt(abs(ht_sum-x['total_paid']))}. Administrator approval is required. If approved, only cumulative Loan Register totals will be posted at 30 October 2026; detailed rows will not be posted.")
                    continue
                explicit=[r for r in hrows if r["interest"] is not None]
                blank=[r for r in hrows if r["interest"] is None]
                explicit_i=sum((r["interest"] for r in explicit),Decimal("0")); explicit_p=sum((r["principal"] for r in explicit),Decimal("0"))
                target_i=x["interest_paid"]; target_p=x["principal_paid"]
                if not x["split_supplied"] and not blank:
                    target_i=explicit_i; target_p=explicit_p
                remain_i=target_i-explicit_i; remain_p=target_p-explicit_p
                if remain_i<0 or remain_p<0:
                    soft_findings.append(f"{x['no']}: detailed repayment interest/principal split exceeds the Loan Register cumulative split. Administrator approval is required. If approved, only cumulative Loan Register totals will be posted.")
                    continue
                allocation_error=False
                for pay in blank:
                    pay_i=min(pay["total"],remain_i); pay_p=pay["total"]-pay_i
                    if pay_p>remain_p:
                        allocation_error=True
                        break
                    pay["interest"]=pay_i; pay["principal"]=pay_p
                    remain_i-=pay_i; remain_p-=pay_p
                if allocation_error or remain_i!=0 or remain_p!=0:
                    soft_findings.append(f"{x['no']}: Repayment History interest/principal split does not reconcile to the Loan Register. Administrator approval is required. If approved, only cumulative Loan Register totals will be posted.")
                    continue
                if not x["split_supplied"] and not blank:
                    x["interest_paid"]=target_i; x["principal_paid"]=target_p
                history_usable[x["no"]]=True
            # Soft inconsistencies are findings, not automatic rejections. Hold the entire
            # workbook until an Administrator reviews and approves these findings.
            if soft_findings and not approved_review:
                existing=LoanImportReview.query.filter_by(workbook_hash=workbook_hash,status="Pending").first()
                if not existing:
                    review=LoanImportReview(workbook_hash=workbook_hash,filename=(f.filename or "historical-loans.xlsx")[:255],
                        findings="\n".join(soft_findings),status="Pending",prepared_by=actor)
                    db.session.add(review); db.session.commit()
                flash(f"Loan import held for Administrator review. {len(soft_findings)} finding(s) were identified; no loans were posted. Open Administration → Loan Import Reviews.","warning")
                return redirect(url_for("opening"))
            # Check every generated reference before any insert, including detailed receipts.
            expected_refs=[]
            for x in prepared:
                expected_refs.append(f"OP-{x['token']}-OUT")
                hrows=sorted(history_by_loan.get(x["no"],[]),key=lambda r:(r["date"],r["row"])) if history_usable.get(x["no"],False) else []
                if hrows:
                    for payment_no,pay in enumerate(hrows,start=1):
                        if pay["interest"]>0: expected_refs.append(f"OP-{x['token']}-R{payment_no:03d}-I")
                        if pay["principal"]>0: expected_refs.append(f"OP-{x['token']}-R{payment_no:03d}-P")
                else:
                    if x["interest_paid"]>0: expected_refs.append(f"OP-{x['token']}-I")
                    if x["principal_paid"]>0: expected_refs.append(f"OP-{x['token']}-P")
            if len(expected_refs)!=len(set(expected_refs)): raise ValueError("The workbook generated duplicate internal transaction references. Check duplicate loan numbers and repayment rows.")
            for offset in range(0,len(expected_refs),400):
                chunk=expected_refs[offset:offset+400]
                if Transaction.query.filter(Transaction.reference.in_(chunk)).first(): raise ValueError("One or more generated opening transaction references already exist. Check whether these loans were previously imported.")
            # Post only after all rows have passed validation. A single commit makes the import atomic.
            for x in prepared:
                loan=Loan(loan_no=x["no"],member_id=x["member"].id,principal=x["principal"],rate=x["rate"],interest_total=x["interest"],
                    installments=x["n"],first_due=x["first"],disbursement_date=x["disb"],created_by=actor)
                db.session.add(loan); db.session.flush(); build_schedule(loan)
                db.session.add(Transaction(reference=f"OP-{x['token']}-OUT",member_id=x["member"].id,loan_id=loan.id,txn_type="Disbursement",
                    category="LOAN_DISBURSEMENT",amount=x["principal"],transaction_date=x["disb"],description="Historical loan register: original disbursement",created_by=actor))
                # Post detailed receipts on their actual dates when supplied. Otherwise
                # post one cumulative snapshot receipt per component at 30 October 2026.
                hrows=sorted(history_by_loan.get(x["no"],[]),key=lambda r:(r["date"],r["row"])) if history_usable.get(x["no"],False) else []
                if hrows:
                    for payment_no,pay in enumerate(hrows,start=1):
                        mp_note=f"; M-Koba receipt: {pay['mp_ref']}" if pay["mp_ref"] else ""
                        if pay["interest"]>0:
                            loan.schedules[0].interest_paid=money(loan.schedules[0].interest_paid)+pay["interest"]
                            db.session.add(Transaction(reference=f"OP-{x['token']}-R{payment_no:03d}-I",member_id=x["member"].id,loan_id=loan.id,txn_type="Receipt",
                                category="LOAN_INTEREST",amount=pay["interest"],transaction_date=pay["date"],
                                description="Historical loan interest received"+mp_note,created_by=actor))
                        remaining=pay["principal"]
                        for inst in loan.schedules:
                            capacity=money(inst.principal_due)-money(inst.principal_paid)
                            part=min(remaining,capacity)
                            if part>0:
                                inst.principal_paid=money(inst.principal_paid)+part; remaining-=part
                            if remaining<=0: break
                        if pay["principal"]>0:
                            db.session.add(Transaction(reference=f"OP-{x['token']}-R{payment_no:03d}-P",member_id=x["member"].id,loan_id=loan.id,txn_type="Receipt",
                                category="LOAN_PRINCIPAL",amount=pay["principal"],transaction_date=pay["date"],
                                description="Historical loan principal recovered"+mp_note,created_by=actor))
                else:
                    mp_note=f"; M-Koba reference: {x['mp_ref']}" if x["mp_ref"] else ""
                    if x["interest_paid"]>0:
                        inst=loan.schedules[0]; inst.interest_paid=x["interest_paid"]
                        db.session.add(Transaction(reference=f"OP-{x['token']}-I",member_id=x["member"].id,loan_id=loan.id,txn_type="Receipt",
                            category="LOAN_INTEREST",amount=x["interest_paid"],transaction_date=LOAN_SNAPSHOT_DATE,
                            description="Historical interest collected up to 30 October 2026"+mp_note,created_by=actor))
                    remaining=x["principal_paid"]
                    for inst in loan.schedules:
                        part=min(remaining,money(inst.principal_due))
                        if part>0:
                            inst.principal_paid=part; remaining-=part
                        if remaining<=0: break
                    if x["principal_paid"]>0:
                        db.session.add(Transaction(reference=f"OP-{x['token']}-P",member_id=x["member"].id,loan_id=loan.id,txn_type="Receipt",
                            category="LOAN_PRINCIPAL",amount=x["principal_paid"],transaction_date=LOAN_SNAPSHOT_DATE,
                            description="Historical principal repaid up to 30 October 2026"+mp_note,created_by=actor))
                p_out,i_out=loan_outstanding(loan)
                loan.status="Closed" if p_out+i_out==0 else "Active"
            if approved_review:
                approved_review.status="Consumed"; approved_review.reviewed_at=datetime.utcnow()
            db.session.commit()
            closed=sum(1 for x in prepared if x["principal_paid"]==x["principal"] and x["interest_paid"]==x["interest"])
            interest_total=sum((x["interest_paid"] for x in prepared),Decimal("0"))
            detailed_count=sum(len(history_by_loan.get(x["no"],[])) for x in prepared if history_usable.get(x["no"],False))
            flash(f"Historical loan register imported: {len(prepared)} loans ({closed} fully paid/closed); interest collected recorded: TZS {fmt(interest_total)}. {detailed_count} dated repayment entries were matched to their M-Koba references. Where history was missing or did not reconcile, cumulative Loan Register totals were posted once at 30 October 2026. The upload was posted as one atomic batch.","success")
        except Exception as e:
            db.session.rollback(); flash(f"Historical loan import rejected; no loans were posted. {e}","danger")
        return redirect(url_for("opening"))

    @app.route("/loans/opening-reviews")
    @roles_required("Administrator")
    def loan_opening_reviews():
        reviews=LoanImportReview.query.order_by(LoanImportReview.created_at.desc()).all()
        return render_template("loan_import_reviews.html",reviews=reviews)

    @app.route("/loans/opening-reviews/<int:review_id>/approve",methods=["POST"])
    @roles_required("Administrator")
    def approve_loan_opening_review(review_id):
        review=db.get_or_404(LoanImportReview,review_id)
        if review.status!="Pending":
            flash("Only pending loan import reviews can be approved.","warning")
        else:
            review.status="Approved"; review.reviewed_by=current_user().id; review.reviewed_at=datetime.utcnow()
            db.session.commit()
            flash("Exceptions approved. Now re-upload the exact same Excel workbook to post the loans. The workbook must not be edited after approval.","success")
        return redirect(url_for("loan_opening_reviews"))

    @app.route("/historical/template")
    @roles_required("Administrator","Chairman","Accountant")
    def historical_template():
        wb=Workbook(); ws=wb.active; ws.title="Contributions"
        ws.append(["Reference","Transaction Date","Member No","Category","Amount","Description"])
        ws.append(["HIST-CON-001","2026-11-05","REPLACE-WITH-MEMBER-NO","SHARE",100000,"November contribution"])
        loans=wb.create_sheet("Loans")
        loans.append(["Loan No","Member No","Disbursement Date","Principal","Flat Interest Rate %","Installments","First Due Date"])
        loans.append(["HIST-LN-001","REPLACE-WITH-MEMBER-NO","2026-11-10",500000,10,5,"2026-12-10"])
        reps=wb.create_sheet("Repayments")
        reps.append(["Reference","Loan No","Repayment Date","Amount","Description"])
        reps.append(["HIST-REP-001","HIST-LN-001","2026-12-10",110000,"First instalment"])
        return excel_send(wb,"Visionaries_Historical_Transactions_Template.xlsx")
    @app.route("/historical/upload",methods=["GET","POST"])
    @roles_required("Administrator","Chairman","Accountant")
    def historical_upload():
        if request.method=="GET": return redirect(url_for("opening"))
        f=request.files.get("file")
        if not f: flash("Select the historical Excel workbook.","danger"); return redirect(url_for("opening"))
        try:
            wb=load_workbook(f,data_only=True)
            if not all(x in wb.sheetnames for x in ["Contributions","Loans","Repayments"]):
                raise ValueError("Workbook must contain Contributions, Loans and Repayments sheets. Download the supplied template.")
            opening=OpeningBatch.query.filter_by(status="Approved").order_by(OpeningBatch.opening_date.desc()).first()
            if not opening: raise ValueError("Approve the 31 October 2026 opening balance before uploading historical transactions.")
            lower=opening.opening_date + timedelta(days=1); upper=date.today(); actor=current_user().id
            counts={"contributions":0,"loans":0,"repayments":0}
            seen_refs=set(); seen_loans=set()
            # Validate headers before posting anything; all changes are one database transaction.
            def rows_for(sheet, required):
                sh=wb[sheet]; headers=[str(c.value or "").strip() for c in sh[1]]; ix={h:i for i,h in enumerate(headers)}
                missing=[h for h in required if h not in ix]
                if missing: raise ValueError(f"{sheet}: missing columns: {', '.join(missing)}")
                return sh,ix
            sh,ix=rows_for("Contributions",["Reference","Transaction Date","Member No","Category","Amount"])
            for row in sh.iter_rows(min_row=2,values_only=True):
                if not row or not row[ix["Reference"]]: continue
                ref=str(row[ix["Reference"]]).strip(); d=date.fromisoformat(str(row[ix["Transaction Date"]])[:10])
                if not lower<=d<=upper: raise ValueError(f"{ref}: date must be between the day after the approved opening date and today.")
                if ref in seen_refs or Transaction.query.filter_by(reference=ref).first(): raise ValueError(f"Duplicate transaction reference: {ref}")
                seen_refs.add(ref)
                m=Member.query.filter_by(member_no=str(row[ix["Member No"]]).strip()).first()
                if not m: raise ValueError(f"Unknown member number in {ref}: {row[ix['Member No']]}")
                cat=str(row[ix["Category"]]).strip().upper(); amt=money(row[ix["Amount"]])
                if cat not in ["SHARE","SOCIAL","PENALTY"] or amt<=0: raise ValueError(f"{ref}: invalid category or amount.")
                period=d.strftime("%Y-%m"); cp=ContributionPeriod.query.filter_by(period=period).first()
                if not cp: cp=ContributionPeriod(period=period); db.session.add(cp); db.session.flush()
                db.session.add(Transaction(reference=ref,member_id=m.id,period_id=cp.id,txn_type="Receipt",category=cat,amount=amt,transaction_date=d,description=str(row[ix["Description"]] or "Historical contribution") if "Description" in ix else "Historical contribution",created_by=actor))
                counts["contributions"]+=1
            sh,ix=rows_for("Loans",["Loan No","Member No","Disbursement Date","Principal","Flat Interest Rate %","Installments","First Due Date"])
            for row in sh.iter_rows(min_row=2,values_only=True):
                if not row or not row[ix["Loan No"]]: continue
                no=str(row[ix["Loan No"]]).strip(); d=date.fromisoformat(str(row[ix["Disbursement Date"]])[:10]); first=date.fromisoformat(str(row[ix["First Due Date"]])[:10])
                if not lower<=d<=upper: raise ValueError(f"{no}: disbursement date must be between the day after the approved opening date and today.")
                if Loan.query.filter_by(loan_no=no).first(): raise ValueError(f"Duplicate loan number: {no}")
                if Transaction.query.filter_by(reference=no+"-OUT").first(): raise ValueError(f"Loan disbursement reference already exists: {no}-OUT")
                m=Member.query.filter_by(member_no=str(row[ix["Member No"]]).strip()).first()
                if not m: raise ValueError(f"Unknown member for loan {no}.")
                principal=money(row[ix["Principal"]]); rate=money(row[ix["Flat Interest Rate %"]]); n=int(row[ix["Installments"]])
                if principal<=0 or rate<0 or n<1 or n>60: raise ValueError(f"{no}: invalid principal, interest rate or installment count.")
                loan=Loan(loan_no=no,member_id=m.id,principal=principal,rate=rate,interest_total=money(principal*rate/Decimal('100')),installments=n,first_due=first,disbursement_date=d,created_by=actor)
                db.session.add(loan); db.session.flush(); build_schedule(loan)
                db.session.add(Transaction(reference=no+"-OUT",member_id=m.id,loan_id=loan.id,txn_type="Disbursement",category="LOAN_DISBURSEMENT",amount=principal,transaction_date=d,description="Historical loan disbursement",created_by=actor))
                counts["loans"]+=1
            sh,ix=rows_for("Repayments",["Reference","Loan No","Repayment Date","Amount"])
            for row in sh.iter_rows(min_row=2,values_only=True):
                if not row or not row[ix["Reference"]]: continue
                ref=str(row[ix["Reference"]]).strip(); d=date.fromisoformat(str(row[ix["Repayment Date"]])[:10]); no=str(row[ix["Loan No"]]).strip()
                if not lower<=d<=upper: raise ValueError(f"{ref}: repayment date must be between the day after the approved opening date and today.")
                if ref in seen_refs or Transaction.query.filter_by(reference=ref).first() or Transaction.query.filter(Transaction.reference.in_([ref+"-I",ref+"-P"])).first(): raise ValueError(f"Duplicate repayment reference: {ref}")
                seen_refs.add(ref)
                loan=Loan.query.filter_by(loan_no=no).first()
                if not loan: raise ValueError(f"Unknown loan number for repayment {ref}: {no}. Add the loan on the Loans sheet first.")
                apply_repayment(loan,money(row[ix["Amount"]]),d,ref,actor); counts["repayments"]+=1
            db.session.commit()
            flash(f"Historical upload completed: {counts['contributions']} contributions, {counts['loans']} loans and {counts['repayments']} repayments.","success")
        except Exception as e:
            db.session.rollback(); flash(f"Upload rejected; no rows were posted. {e}","danger")
        return redirect(url_for("opening"))

    @app.route("/reconciliation",methods=["GET","POST"])
    @roles_required("Administrator","Chairman","Accountant")
    def reconciliation():
        if request.method=="POST":
            d=date.fromisoformat(request.form["recon_date"]); exp=money(expected_mkoba(d)); actual=money(request.form["actual_balance"])
            diff=actual-exp
            r=MpesaReconciliation(recon_date=d,expected_balance=exp,actual_balance=actual,difference=diff,
                explanation=request.form.get("explanation"),status="Matched" if diff==0 else "Unmatched",prepared_by=current_user().id)
            db.session.add(r); db.session.flush()
            db.session.commit(); flash("Reconciliation saved. Differences are not automatically adjusted.","success")
            return redirect(url_for("reconciliation"))
        return render_template("reconciliation.html",rows=MpesaReconciliation.query.order_by(MpesaReconciliation.recon_date.desc()).all(),
            expected=expected_mkoba(date.today()),cashflow=mkoba_cashflow(date.today()))
    @app.route("/reconciliation/<int:rid>/approve",methods=["POST"])
    @roles_required("Administrator","Chairman")
    def recon_approve(rid):
        r=db.get_or_404(MpesaReconciliation,rid)
        r.status="Approved"; r.reviewed_by=current_user().id
        db.session.commit(); flash("Reconciliation reviewed. Any difference remains recorded.","success")
        return redirect(url_for("reconciliation"))
    @app.route("/cash-movements/align-mkoba", methods=["POST"])
    @roles_required("Administrator", "Chairman")
    def align_cash_ledger_to_mkoba():
        """Select the ongoing authoritative balance basis; do not alter source ledgers."""
        as_at = date.today()
        basis = (request.form.get("basis") or "mkoba").strip().lower()
        reason = (request.form.get("reason") or "Balance basis selection").strip() or "Balance basis selection"
        if basis not in {"cash", "mkoba"}:
            abort(400)
        cash_balance = money(mkoba_cashflow(as_at)["closing"])
        formula_balance = money(expected_mkoba(as_at))
        setting = Setting.query.filter_by(key="mkoba_balance_basis").first()
        if setting is None:
            setting = Setting(key="mkoba_balance_basis", value=basis)
            db.session.add(setting)
        else:
            setting.value = basis
        # When M-Koba is authoritative, create a transparent cash-ledger alignment
        # entry so the cash ledger starts from the selected formula balance. When
        # cash is authoritative, no artificial M-Koba adjustment is posted: the
        # dashboard reads the cash ledger directly.
        if basis == "mkoba":
            difference = (formula_balance - cash_balance).quantize(CENT)
            if difference:
                db.session.add(CashMovement(
                    movement_date=as_at, category="Balance alignment", amount=abs(difference),
                    direction="IN" if difference > 0 else "OUT",
                    description=f"M-Koba-led balance selection. {reason}. Cash before: {fmt(cash_balance)}; formula M-Koba balance: {fmt(formula_balance)}.",
                    created_by=current_user().id))
        db.session.commit()
        selected_value = cash_balance if basis == "cash" else formula_balance
        flash(f"{basis.upper()} is now the controlling M-Koba dashboard balance: TZS {fmt(selected_value)}. Future posted IN/OUT movements will update the selected balance normally.", "success")
        return redirect(url_for("cash_movements"))

    @app.route("/cash-movements",methods=["GET","POST"])
    @roles_required("Administrator","Chairman","Accountant")
    def cash_movements():
        if request.method=="POST":
            category=request.form.get("category","").strip()
            direction=request.form.get("direction","").strip().upper()
            allowed={"Expense":"OUT","Withdrawal":"OUT","Other payment":"OUT",
                     "Other receipt":"IN","Other adjustment":"IN"}
            if category not in allowed or direction not in ["IN","OUT"]:
                flash("Select a valid other receipt/payment category and cash direction.","danger")
                return redirect(url_for("cash_movements"))
            if allowed[category]!=direction:
                flash("The selected category and cash direction do not agree.","danger")
                return redirect(url_for("cash_movements"))
            movement_date=date.fromisoformat(request.form["movement_date"])
            snapshot=mkoba_snapshot(date.today())
            if snapshot and movement_date<=snapshot.opening_date:
                flash(f"This date is on or before the approved opening snapshot ({snapshot.opening_date:%d %b %Y}). Include it in the opening M-Koba balance instead of posting it again.","danger")
                return redirect(url_for("cash_movements"))
            m=CashMovement(movement_date=movement_date,category=category,
                amount=money(request.form["amount"]),direction=direction,description=request.form["description"],
                created_by=current_user().id)
            if m.amount<=0: flash("Amount must be positive.","danger")
            else:
                db.session.add(m); db.session.commit()
                flash("M-Koba cash movement recorded.","success")
            return redirect(url_for("cash_movements"))
        as_at=date.today()
        cashflow = mkoba_cashflow(as_at)
        formula_balance = expected_mkoba(as_at)
        basis = mkoba_balance_basis()
        return render_template("cash_movements.html",rows=CashMovement.query.order_by(CashMovement.movement_date.desc()).all(),
            ledger=mkoba_cash_ledger(as_at),cashflow=cashflow,
            calculated_mkoba=formula_balance, balance_basis=basis,
            selected_balance= cashflow["closing"] if basis == "cash" else formula_balance,
            alignment_difference=money(formula_balance)-money(cashflow["closing"]))
    @app.route("/reports")
    @login_required
    def reports():
        u=current_user(); mid=u.member_id if u.role=="Member" else request.args.get("member_id",type=int)
        if u.role=="Member" and not mid: abort(403)
        try: d=date.fromisoformat(request.args.get("as_at","")) if request.args.get("as_at") else date.today()
        except ValueError: d=date.today()
        t=totals(d,mid)
        loans=Loan.query.filter_by(member_id=mid).all() if mid else Loan.query.all()
        if u.role=="Member": loans=[l for l in loans if l.member_id==u.member_id]
        rows=txn_query(d,mid).order_by(Transaction.transaction_date.desc()).all()
        return render_template("reports.html",t=t,loans=loans,rows=rows,members=Member.query.all(),selected=mid,as_at=d)
    @app.route("/reports/export.xlsx")
    @login_required
    def export_report():
        u=current_user(); mid=u.member_id if u.role=="Member" else request.args.get("member_id",type=int)
        try: d=date.fromisoformat(request.args.get("as_at","")) if request.args.get("as_at") else date.today()
        except ValueError: abort(400)
        if u.role=="Member" and not mid: abort(403)
        wb=Workbook(); ws=wb.active; ws.title="Financial Position"
        ws.append(["VISIONARIES SMART KIKOBA","Member / Group Financial Report"])
        ws.append(["As at",d.isoformat()])
        if mid:
            m=db.get_or_404(Member,mid); ws.append(["Member No",m.member_no]); ws.append(["Member Name",m.full_name])
        t=totals(d,mid); ws.append([]); ws.append(["Category","Amount (TZS)"])
        for k,v in t.items(): ws.append([k.replace("_"," ").title(),float(v)])
        tx=wb.create_sheet("Contribution Transactions"); tx.append(["Reference","Date","Member No","Member","Category","Amount (TZS)","Status","Description"])
        q=Transaction.query.filter(Transaction.status=="Posted",Transaction.transaction_date<=d)
        if mid: q=q.filter(Transaction.member_id==mid)
        for x in q.order_by(Transaction.transaction_date,Transaction.id).all():
            tx.append([x.reference,x.transaction_date.isoformat(),x.member.member_no if x.member else "",x.member.full_name if x.member else "",x.category,float(x.amount),x.status,x.description or ""])
        loanws=wb.create_sheet("Loan Position"); loanws.append(["Loan No","Member No","Member","Principal","Interest","Principal Outstanding","Interest Outstanding","Status"])
        lq=Loan.query
        if mid: lq=lq.filter_by(member_id=mid)
        for loan in lq.order_by(Loan.disbursement_date).all():
            po,io=loan_outstanding(loan)
            loanws.append([loan.loan_no,loan.member.member_no,loan.member.full_name,float(loan.principal),float(loan.interest_total),float(po),float(io),loan.status])
        opening=wb.create_sheet("Opening Balances"); opening.append(["Member No","Member","SHARE","SOCIAL","PENALTY","Loan Principal","Loan Interest"])
        snap=mkoba_snapshot(d)
        if snap:
            oq=OpeningBalance.query.filter_by(batch_id=snap.id)
            if mid: oq=oq.filter_by(member_id=mid)
            for ob in oq.all(): opening.append([ob.member.member_no,ob.member.full_name,float(ob.share),float(ob.social),float(ob.penalty),float(ob.loan_principal),float(ob.loan_interest)])
        for sh in wb.worksheets:
            sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions
            for col in sh.columns:
                letter=col[0].column_letter
                sh.column_dimensions[letter].width=min(max(max((len(str(c.value or "")) for c in col),default=10)+2,14),42)
        suffix=("Member_"+str(mid)+"_" if mid else "Group_")
        return excel_send(wb,f"Kikoba_{suffix}Financial_Report_{d.isoformat()}.xlsx")

    @app.route("/contributions/reports")
    @login_required
    def contribution_reports():
        u=current_user()
        if u.role=="Member" and not u.member_id: abort(403)
        report_type=request.args.get("report_type", "individual" if request.args.get("member_id") else "group")
        if report_type not in {"group", "individual"}: abort(400)
        selected_member_id=request.args.get("member_id", type=int)
        if u.role=="Member":
            report_type="individual"; selected_member_id=u.member_id
        return render_template("contribution_reports.html",members=Member.query.filter_by(active=True).order_by(Member.member_no).all(),
            report_type=report_type, selected_member_id=selected_member_id)

    def contribution_report_rows(start=None, end=None, member_id=None):
        """Return posted contributions scoped by their allocated contribution month.

        The receipt's transaction_date remains the actual payment date.  For
        reporting, period_id/ContributionPeriod.period is authoritative because
        it records the month to which the receipt was allocated.  Old records
        without a period retain the legacy payment-date behavior.
        """
        q=(Transaction.query
            .outerjoin(ContributionPeriod, Transaction.period_id==ContributionPeriod.id)
            .filter(Transaction.status=="Posted",
                    Transaction.category.in_(["SHARE","SOCIAL","PENALTY"])))
        if start:
            first_period=start.strftime("%Y-%m")
            q=q.filter(or_(ContributionPeriod.period>=first_period,
                           and_(Transaction.period_id.is_(None),Transaction.transaction_date>=start)))
        if end:
            last_period=end.strftime("%Y-%m")
            q=q.filter(or_(ContributionPeriod.period<=last_period,
                           and_(Transaction.period_id.is_(None),Transaction.transaction_date<=end)))
        if member_id: q=q.filter(Transaction.member_id==member_id)
        return q.order_by(ContributionPeriod.period,Transaction.transaction_date,Transaction.id).all()

    @app.route("/contributions/reports/export.xlsx")
    @login_required
    def contribution_report_xlsx():
        u=current_user(); start_s=request.args.get("start"); end_s=request.args.get("end")
        if u.role=="Member" and not u.member_id: abort(403)
        try:
            start=date.fromisoformat(start_s) if start_s else None
            end=date.fromisoformat(end_s) if end_s else None
            if start and end and start>end: raise ValueError("Start date must not be after end date.")
        except ValueError as e: abort(400,description=str(e))
        report_type="individual" if u.role=="Member" else request.args.get("report_type", "individual" if request.args.get("member_id") else "group")
        if report_type not in {"group", "individual"}: abort(400)
        mid=u.member_id if u.role=="Member" else (request.args.get("member_id",type=int) if report_type=="individual" else None)
        if report_type=="individual" and not mid: abort(400, description="Select a member for an individual report.")
        rows=contribution_report_rows(start,end,mid)
        wb=Workbook(); ws=wb.active; ws.title="Contribution Summary"
        ws.append(["VISIONARIES SMART KIKOBA","Contribution Report"])
        ws.append(["Period",f"{start or 'All dates'} to {end or 'Today'}"])
        ws.append(["Member No","Member Name","SHARE (TZS)","SOCIAL (TZS)","PENALTY (TZS)","TOTAL (TZS)"])
        sums={}
        if mid:
            member=db.get_or_404(Member,mid); sums[(member.member_no,member.full_name)]={"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")}
        else:
            for member in Member.query.order_by(Member.member_no).all(): sums[(member.member_no,member.full_name)]={"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")}
        for x in rows:
            key=(x.member.member_no if x.member else "",x.member.full_name if x.member else "Unassigned")
            sums.setdefault(key,{"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")})
            sums[key][x.category]+=money(x.amount)
        if start is None:
            snapshot=mkoba_snapshot(end or date.today())
            if snapshot:
                opening_q=OpeningBalance.query.filter_by(batch_id=snapshot.id)
                if mid: opening_q=opening_q.filter_by(member_id=mid)
                for ob in opening_q.all():
                    key=(ob.member.member_no,ob.member.full_name)
                    sums.setdefault(key,{"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")})
                    sums[key]["SHARE"]+=money(ob.share); sums[key]["SOCIAL"]+=money(ob.social)
        for (no,name),v in sorted(sums.items()):
            ws.append([no,name,float(v["SHARE"]),float(v["SOCIAL"]),float(v["PENALTY"]),float(sum(v.values()))])
        ws.append(["MEMBER TOTAL" if mid else "GROUP TOTAL","",sum(float(v["SHARE"]) for v in sums.values()),sum(float(v["SOCIAL"]) for v in sums.values()),sum(float(v["PENALTY"]) for v in sums.values()),sum(float(sum(v.values())) for v in sums.values())])
        detail=wb.create_sheet("Transaction Details")
        detail.append(["Payment Date","Allocated Month","Member No","Member Name","Category","Amount (TZS)","Reference","Description"])
        for x in rows: detail.append([x.transaction_date.isoformat(),x.period.period if x.period else x.transaction_date.strftime("%Y-%m"),x.member.member_no if x.member else "",x.member.full_name if x.member else "",x.category,float(x.amount),x.reference,x.description or ""])
        if start is None:
            opening_sheet=wb.create_sheet("Opening Contributions")
            opening_sheet.append(["Opening Date","Member No","Member Name","SHARE (TZS)","SOCIAL (TZS)"])
            snapshot=mkoba_snapshot(end or date.today())
            if snapshot:
                opening_q=OpeningBalance.query.filter_by(batch_id=snapshot.id)
                if mid: opening_q=opening_q.filter_by(member_id=mid)
                for ob in opening_q.all(): opening_sheet.append([snapshot.opening_date.isoformat(),ob.member.member_no,ob.member.full_name,float(ob.share),float(ob.social)])
        for sheet in wb.worksheets:
            sheet.freeze_panes="A4"; sheet.auto_filter.ref=sheet.dimensions
            for col in sheet.columns:
                letter=col[0].column_letter
                sheet.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,14),42)
        label=(start.isoformat() if start else "ALL")+"_to_"+(end.isoformat() if end else "TODAY")
        return excel_send(wb,f"Visionaries_Contribution_Report_{label}.xlsx")

    @app.route("/contributions/reports/export.pdf")
    @login_required
    def contribution_report_pdf():
        u=current_user()
        try:
            start=date.fromisoformat(request.args["start"]) if request.args.get("start") else None
            end=date.fromisoformat(request.args["end"]) if request.args.get("end") else None
            if start and end and start>end: raise ValueError()
        except ValueError: abort(400)
        report_type="individual" if u.role=="Member" else request.args.get("report_type", "individual" if request.args.get("member_id") else "group")
        if report_type not in {"group", "individual"}: abort(400)
        mid=u.member_id if u.role=="Member" else (request.args.get("member_id",type=int) if report_type=="individual" else None)
        if u.role=="Member" and not mid: abort(403)
        if report_type=="individual" and not mid: abort(400, description="Select a member for an individual report.")
        rows=contribution_report_rows(start,end,mid)
        buff=io.BytesIO(); pdf=canvas.Canvas(buff,pagesize=A4); width,height=A4
        y=height-48; pdf.setFont("Helvetica-Bold",15); pdf.drawString(40,y,"VISIONARIES SMART KIKOBA")
        y-=22; pdf.setFont("Helvetica-Bold",11); pdf.drawString(40,y,"INDIVIDUAL CONTRIBUTION REPORT" if mid else "FULL GROUP CONTRIBUTION REPORT")
        y-=18; pdf.setFont("Helvetica",9); pdf.drawString(40,y,f"Period: {start or 'All dates'} to {end or date.today()}")
        y-=28; pdf.setFont("Helvetica-Bold",8)
        headers=[("Member",40),("SHARE",290),("SOCIAL",365),("PENALTY",440),("TOTAL",515)]
        for label,x in headers: pdf.drawString(x,y,label)
        y-=10; pdf.line(40,y,555,y); y-=15; pdf.setFont("Helvetica",8)
        sums={}
        if mid:
            member=db.get_or_404(Member,mid); sums[f"{member.member_no} {member.full_name}"]={"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")}
        else:
            for member in Member.query.order_by(Member.member_no).all(): sums[f"{member.member_no} {member.full_name}"]={"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")}
        for x in rows:
            key=(x.member.member_no+" "+x.member.full_name) if x.member else "Unassigned"
            sums.setdefault(key,{"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")})[x.category]+=money(x.amount)
        if start is None:
            snapshot=mkoba_snapshot(end or date.today())
            if snapshot:
                opening_q=OpeningBalance.query.filter_by(batch_id=snapshot.id)
                if mid: opening_q=opening_q.filter_by(member_id=mid)
                for ob in opening_q.all():
                    key=f"{ob.member.member_no} {ob.member.full_name}"
                    sums.setdefault(key,{"SHARE":Decimal("0"),"SOCIAL":Decimal("0"),"PENALTY":Decimal("0")})
                    sums[key]["SHARE"]+=money(ob.share); sums[key]["SOCIAL"]+=money(ob.social)
        for name,v in sums.items():
            if y<55: pdf.showPage(); y=height-50; pdf.setFont("Helvetica",8)
            pdf.drawString(40,y,name[:40])
            for cat,xpos in [("SHARE",290),("SOCIAL",365),("PENALTY",440)]: pdf.drawRightString(xpos+35,y,fmt(v[cat]))
            pdf.drawRightString(555,y,fmt(sum(v.values()))); y-=15
        if mid:
            if y < 100: pdf.showPage(); y=height-50
            y-=18; pdf.setFont("Helvetica-Bold",10); pdf.drawString(40,y,"INDIVIDUAL CONTRIBUTION TRANSACTIONS")
            y-=18; pdf.setFont("Helvetica-Bold",8)
            for heading,xpos in [("Date",40),("Category",112),("Amount (TZS)",205),("Reference",305),("Description",420)]: pdf.drawString(xpos,y,heading)
            y-=10; pdf.line(40,y,555,y); y-=14; pdf.setFont("Helvetica",7)
            for tx in rows:
                if y < 55:
                    pdf.showPage(); y=height-50; pdf.setFont("Helvetica-Bold",8)
                    for heading,xpos in [("Date",40),("Category",112),("Amount (TZS)",205),("Reference",305),("Description",420)]: pdf.drawString(xpos,y,heading)
                    y-=10; pdf.line(40,y,555,y); y-=14; pdf.setFont("Helvetica",7)
                pdf.drawString(40,y,tx.transaction_date.strftime("%d/%m/%Y"))
                pdf.drawString(112,y,(tx.category or "")[:14])
                pdf.drawRightString(280,y,fmt(tx.amount))
                pdf.drawString(305,y,(tx.reference or "")[:20])
                pdf.drawString(420,y,(tx.description or "")[:32])
                y-=13
        pdf.save(); buff.seek(0)
        label=(start.isoformat() if start else "ALL")+"_to_"+(end.isoformat() if end else "TODAY")
        return send_file(buff,mimetype="application/pdf",as_attachment=True,download_name=f"Visionaries_Contribution_Report_{label}.pdf")

    @app.route("/users",methods=["GET","POST"])
    @roles_required("Administrator")
    def users():
        if request.method=="POST":
            action=request.form.get("action", "create")
            if action == "update_email":
                target=db.get_or_404(User,request.form.get("user_id",type=int))
                email=request.form.get("email", "").strip()
                if email and ("@" not in email or len(email)>320):
                    flash("Enter a valid email address (or leave it blank to remove the address).", "danger")
                else:
                    item=KikobaNotificationRecipient.query.filter_by(target_type="user",target_id=target.id).first()
                    if not email:
                        if item: db.session.delete(item)
                    else:
                        if not item:
                            item=KikobaNotificationRecipient(target_type="user",target_id=target.id,email=email)
                            db.session.add(item)
                        item.email=email
                        item.verified=(request.form.get("verified")=="on")
                        item.enabled=(request.form.get("enabled")=="on")
                        cats=request.form.getlist("categories")
                        item.categories_json=json.dumps(cats)
                    db.session.commit()
                    flash("User email and notification preferences updated.", "success")
                return redirect(url_for("users"))
            username=request.form["username"].strip()
            role=request.form.get("role", "")
            password=request.form.get("password", "")
            email=request.form.get("email", "").strip()
            if User.query.filter_by(username=username).first(): flash("Username already exists.","danger")
            elif role not in ROLES or not username or not request.form.get("full_name", "").strip() or not password:
                flash("Complete all required user details and select a valid role.","danger")
            elif role=="Member" and not request.form.get("member_id",type=int):
                flash("A Member login must be linked to a registered member.","danger")
            elif email and ("@" not in email or len(email)>320):
                flash("Enter a valid email address.","danger")
            else:
                u=User(username=username,full_name=request.form["full_name"].strip(),role=role,
                    member_id=request.form.get("member_id",type=int) or None)
                u.set_password(password); db.session.add(u); db.session.flush()
                if email:
                    db.session.add(KikobaNotificationRecipient(target_type="user",target_id=u.id,email=email,
                        verified=False,enabled=True,categories_json='["all"]'))
                db.session.commit(); flash("User created.","success")
            return redirect(url_for("users"))
        user_email_settings={x.target_id:x for x in KikobaNotificationRecipient.query.filter_by(target_type="user").all()}
        user_email_categories={}
        for uid, setting in user_email_settings.items():
            try: user_email_categories[uid]=json.loads(setting.categories_json or '[]')
            except Exception: user_email_categories[uid]=["all"]
        return render_template("users.html",users=User.query.order_by(User.full_name).all(),members=Member.query.all(),
            roles=ROLES,user_email_settings=user_email_settings,user_email_categories=user_email_categories,
            notification_categories=['Overdue reminder','Overdue contribution','Loan repayment reminder','Loan repayment receipt','Contribution','Approval','Monthly statement','Administrator report','Announcement','General'])
    @app.route("/users/<int:user_id>/delete", methods=["POST"])
    @roles_required("Administrator")
    def delete_user(user_id):
        target=db.get_or_404(User,user_id)
        if target.id==current_user().id:
            flash("You cannot delete the account currently in use. Create another administrator first.","danger")
            return redirect(url_for("users"))
        if target.role=="Administrator" and User.query.filter_by(role="Administrator",active=True).count()<=1:
            flash("The last active administrator cannot be deleted.","danger")
            return redirect(url_for("users"))
        try:
            # Preserve all financial records while removing the account and its personal linkage.
            Transaction.query.filter_by(created_by=target.id).update({Transaction.created_by:None},synchronize_session=False)
            Loan.query.filter_by(created_by=target.id).update({Loan.created_by:None},synchronize_session=False)
            OpeningBatch.query.filter_by(prepared_by=target.id).update({OpeningBatch.prepared_by:None},synchronize_session=False)
            OpeningBatch.query.filter_by(approved_by=target.id).update({OpeningBatch.approved_by:None},synchronize_session=False)
            MpesaReconciliation.query.filter_by(prepared_by=target.id).update({MpesaReconciliation.prepared_by:None},synchronize_session=False)
            MpesaReconciliation.query.filter_by(reviewed_by=target.id).update({MpesaReconciliation.reviewed_by:None},synchronize_session=False)
            CashMovement.query.filter_by(created_by=target.id).update({CashMovement.created_by:None},synchronize_session=False)
            LoanImportReview.query.filter_by(prepared_by=target.id).update({LoanImportReview.prepared_by:None},synchronize_session=False)
            LoanImportReview.query.filter_by(reviewed_by=target.id).update({LoanImportReview.reviewed_by:None},synchronize_session=False)
            LoanApplication.query.filter_by(submitted_by=target.id).update({LoanApplication.submitted_by:None},synchronize_session=False)
            LoanApplication.query.filter_by(reviewed_by=target.id).update({LoanApplication.reviewed_by:None},synchronize_session=False)
            PortalMessage.query.filter_by(sender_user_id=target.id).delete(synchronize_session=False)
            db.session.delete(target); db.session.commit()
            flash("User account permanently deleted. Financial records were retained; creator/reviewer links for this account were cleared.","success")
        except Exception as e:
            db.session.rollback(); flash(f"User deletion failed; no changes were committed: {e}","danger")
        return redirect(url_for("users"))

    @app.route("/contributions/weekly-status")
    @login_required
    def contribution_weekly_status():
        u=current_user(); period=request.args.get("period") or date.today().strftime("%Y-%m")
        try: date.fromisoformat(period+"-01")
        except ValueError: abort(400)
        members=[Member.query.filter_by(id=u.member_id).first()] if u.role=="Member" and u.member_id else Member.query.filter_by(active=True).order_by(Member.member_no).all()
        if u.role=="Member" and not u.member_id: abort(403)
        month_start=date.fromisoformat(period+"-01")
        contribution_start=date(2026,11,1)
        november_transition = month_start == date(2026,11,1)
        contribution_active = month_start >= contribution_start
        contribution_enforced = month_start >= contribution_start
        minimums=contribution_minimums_for_period(month_start) if contribution_active else {"SHARE":Decimal("0"),"SOCIAL":Decimal("0")}
        month_end=date(month_start.year,month_start.month,monthrange(month_start.year,month_start.month)[1])
        # November fixed weekly targets are enforceable: SHARE 20,000 and SOCIAL 5,000.
        month_closed=contribution_enforced and date.today()>month_end
        data=[]
        for m in members:
            for cat in ["SHARE","SOCIAL"]:
                week_rows=[]
                # Sum posted receipts for this member/category/month once. The
                # monthly amount is spread evenly over four display weeks so a
                # lump-sum or excess payment clears the month's weekly schedule.
                month_receipts = (Transaction.query
                    .outerjoin(ContributionPeriod, Transaction.period_id == ContributionPeriod.id)
                    .filter(
                        Transaction.member_id == m.id,
                        Transaction.category == cat,
                        Transaction.status == "Posted",
                        or_(
                            ContributionPeriod.period == period,
                            and_(Transaction.period_id.is_(None),
                                 Transaction.transaction_date >= month_start,
                                 Transaction.transaction_date <= month_end),
                        ),
                    ).all())
                monthly_paid = sum((money(tx.amount) for tx in month_receipts), Decimal("0"))
                opening_alloc_query = OpeningContributionAllocation.query.filter_by(
                    member_id=m.id, category=cat, period=period)
                opening_alloc_rows = opening_alloc_query.all()
                opening_paid = sum((money(a.amount) for a in opening_alloc_rows), Decimal("0"))
                # Until an administrator reallocates it, the cumulative opening balance
                # is attributed to October 2026 (not treated as a November receipt).
                if period == "2026-10" and not OpeningContributionAllocation.query.filter_by(member_id=m.id, category=cat).first():
                    opening_rows = (OpeningBalance.query.join(OpeningBatch, OpeningBalance.batch_id == OpeningBatch.id)
                        .filter(OpeningBalance.member_id == m.id, OpeningBatch.status == "Approved").all())
                    field = "share" if cat == "SHARE" else "social"
                    opening_paid = sum((money(getattr(ob, field)) for ob in opening_rows), Decimal("0"))
                monthly_paid += opening_paid
                weekly_paid = (monthly_paid / Decimal("4")).quantize(CENT, rounding=ROUND_HALF_UP)
                weekly_base=(minimums[cat]/Decimal("4")).quantize(CENT, rounding=ROUND_HALF_UP)
                for wk in range(1,5):
                    due=(minimums[cat]-(weekly_base*Decimal("3")) if wk==4 else weekly_base) if contribution_active else Decimal("0")
                    due_day=[7,14,21,month_end.day][wk-1]
                    due_date=date(month_start.year,month_start.month,min(due_day,month_end.day))
                    paid=weekly_paid
                    if m.joined_on and due_date < m.joined_on:
                        due=Decimal("0"); paid=Decimal("0")
                    outstanding=max(Decimal("0"),due-paid)
                    week_rows.append({"week":wk,"paid":paid,"due":due,"outstanding":outstanding,
                        "due_date":due_date,"overdue":contribution_enforced and date.today()>due_date and outstanding>0})
                total_paid=monthly_paid
                outstanding=max(Decimal("0"), minimums[cat]-monthly_paid) if contribution_active else Decimal("0")
                data.append({"member":m,"category":cat,"weeks":week_rows,"required":minimums[cat],"paid":total_paid,"outstanding":outstanding})
        if db.session.new: db.session.commit()
        return render_template("weekly_status.html",period=period,data=data,month_closed=month_closed,contribution_active=contribution_active,november_transition=november_transition,contribution_enforced=contribution_enforced)

    @app.route("/overdues")
    @login_required
    def overdues():
        u=current_user()
        if u.role=="Member":
            if not u.member_id: abort(403)
            mid=u.member_id
        else:
            mid=request.args.get("member_id",type=int)
        try:
            as_at=date.fromisoformat(request.args.get("as_at", "")) if request.args.get("as_at") else date.today()
        except ValueError:
            abort(400)
        rows=overdue_obligations(as_at,mid)
        kind=request.args.get("kind", "ALL").upper()
        period=request.args.get("period", "").strip()
        try:
            min_days=int(request.args["min_days"]) if request.args.get("min_days") else None
            max_days=int(request.args["max_days"]) if request.args.get("max_days") else None
            rows=filter_overdue_rows(rows,kind,period,min_days,max_days)
        except ValueError as e:
            abort(400,description=str(e))
        summary=overdue_member_summary(rows)
        totals={"loan":sum((x["outstanding"] for x in rows if x["kind"]=="LOAN"),Decimal("0")),
            "share":sum((x["outstanding"] for x in rows if x["kind"]=="SHARE"),Decimal("0")),
            "social":sum((x["outstanding"] for x in rows if x["kind"]=="SOCIAL"),Decimal("0"))}
        totals["total"]=totals["loan"]+totals["share"]+totals["social"]
        return render_template("overdues.html",rows=rows,summary=summary,totals=totals,as_at=as_at,kind=kind,period=period,
            min_days=min_days,max_days=max_days,members=Member.query.filter_by(active=True).order_by(Member.member_no).all(),selected_member=mid)

    @app.route("/overdues/repush-loan-reminders", methods=["POST"])
    @roles_required("Administrator")
    def repush_loan_overdue_reminders():
        """Manually resend the detailed overdue-loan statement, bypassing the 48-hour schedule."""
        today=date.today()
        selected_member=request.form.get("member_id", type=int)
        overdue=LoanInstallment.query.filter(LoanInstallment.due_date<today).order_by(LoanInstallment.due_date,LoanInstallment.installment_no).all()
        by_member={}
        for inst in overdue:
            principal_out=max(Decimal("0"),money(inst.principal_due)-money(inst.principal_paid))
            interest_out=max(Decimal("0"),money(inst.interest_due)-money(inst.interest_paid))
            outstanding=principal_out+interest_out
            if outstanding<=0: continue
            loan=db.session.get(Loan,inst.loan_id)
            if not loan or loan.status in {"Closed", "Fully Paid", "Cancelled"}: continue
            if selected_member and loan.member_id!=selected_member: continue
            by_member.setdefault(loan.member_id,[]).append((loan,inst,principal_out,interest_out,outstanding))

        if selected_member and not db.session.get(Member,selected_member):
            abort(404)
        if not by_member:
            flash("No outstanding overdue loan instalments were found for the selected scope. No reminders were sent.", "info")
            return redirect(url_for("overdues",kind="LOAN",member_id=selected_member or ""))

        sent=0
        for mid,items in by_member.items():
            member=db.session.get(Member,mid)
            total_principal=sum((x[2] for x in items),Decimal("0"))
            total_interest=sum((x[3] for x in items),Decimal("0"))
            total_outstanding=total_principal+total_interest
            oldest=max((today-x[1].due_date).days for x in items)
            lines=[f"Dear {member.full_name if member else 'Member'},", "", "MANUAL OVERDUE REMINDER — issued by the KIKOBA SMART Administrator", "", "Our records indicate that one or more loan instalments remain unpaid after their due dates. Please review the detailed position below.", "", f"MEMBER: {member.full_name if member else 'Member'}", f"MEMBER NUMBER: {member.member_no if member else 'N/A'}", f"LOAN ACCOUNTS WITH OVERDUE INSTALMENTS: {len(set(x[0].loan_no for x in items))}", f"OVERDUE INSTALMENTS: {len(items)}", f"OLDEST OVERDUE: {oldest} day(s)", "", "OVERDUE INSTALMENT DETAILS", "----------------------------------------------------------------"]
            for loan,inst,principal_out,interest_out,outstanding in items:
                lines.extend([f"Loan reference: {loan.loan_no}", f"Instalment: {inst.installment_no} of {loan.installments}", f"Due date: {inst.due_date.strftime('%d %B %Y')}", f"Days overdue: {(today-inst.due_date).days}", f"Principal originally due: TZS {fmt(inst.principal_due)}", f"Principal paid: TZS {fmt(inst.principal_paid)}", f"Principal outstanding: TZS {fmt(principal_out)}", f"Interest originally due: TZS {fmt(inst.interest_due)}", f"Interest paid: TZS {fmt(inst.interest_paid)}", f"Interest outstanding: TZS {fmt(interest_out)}", f"INSTALMENT OUTSTANDING: TZS {fmt(outstanding)}", "----------------------------------------------------------------"])
            lines.extend(["", "TOTAL OVERDUE SUMMARY", f"Outstanding principal: TZS {fmt(total_principal)}", f"Outstanding interest: TZS {fmt(total_interest)}", f"TOTAL AMOUNT OVERDUE: TZS {fmt(total_outstanding)}", "", "PAYMENT AND FOLLOW-UP", "Please arrange payment of the outstanding amount. If payment has already been made but is not reflected, provide the payment date, amount and transaction reference to the Treasurer for verification. If you cannot clear the amount immediately, contact group leadership to discuss a practical repayment arrangement.", "", "This reminder was manually re-issued by the Administrator. The normal automated reminder schedule remains every two days while an overdue balance remains. Further reminders stop once the overdue instalments are fully settled and the records updated.", "", "Regards,", "VISIONARIES COOPERATIVE — KIKOBA SMART"])
            kikoba_notify("MANUAL RE-ISSUE: Overdue loan repayment statement", "\n".join(lines), "Overdue reminder", member_id=mid, target_url="/overdues?kind=LOAN", email=True, immediate=True, force_email=True)
            sent+=1
        # Commit the notification and outbox rows before attempting SMTP delivery.
        manual_delivery_ids=list(db.session.info.get("kikoba_immediate_email_ids", []))
        db.session.commit()
        delivery_result=deliver_immediate_kikoba_emails()
        queued=KikobaEmailDelivery.query.filter(KikobaEmailDelivery.id.in_(manual_delivery_ids),KikobaEmailDelivery.status=="Queued").count() if manual_delivery_ids else 0
        failed=delivery_result.get("failed",0)
        if delivery_result.get("sent",0):
            flash(f"Detailed overdue reminder re-issued to {sent} member(s). Email sent immediately to {delivery_result['sent']} verified recipient(s). The 48-hour automatic schedule was not changed.", "success")
        elif failed:
            flash(f"In-app reminder re-issued to {sent} member(s), but {failed} email delivery attempt(s) failed. Check Email Delivery Logs for the SMTP error and retry after correcting it.", "warning")
        elif queued:
            flash(f"In-app reminder re-issued to {sent} member(s). {queued} email(s) remain queued for the email worker; check Email Delivery Logs.", "warning")
        else:
            flash(f"In-app reminder re-issued to {sent} member(s), but no eligible verified email recipient was found. Check the member's notification email settings.", "warning")
        return redirect(url_for("overdues",kind="LOAN",member_id=selected_member or ""))

    @app.route("/overdues/export.xlsx")
    @login_required
    def overdue_export_xlsx():
        u=current_user()
        mid=u.member_id if u.role=="Member" else request.args.get("member_id",type=int)
        if u.role=="Member" and not mid: abort(403)
        try: as_at=date.fromisoformat(request.args.get("as_at", "")) if request.args.get("as_at") else date.today()
        except ValueError: abort(400)
        kind=request.args.get("kind","ALL").upper(); period=request.args.get("period", "").strip()
        try:
            min_days=int(request.args["min_days"]) if request.args.get("min_days") else None
            max_days=int(request.args["max_days"]) if request.args.get("max_days") else None
            rows=filter_overdue_rows(overdue_obligations(as_at,mid),kind,period,min_days,max_days)
        except ValueError as e: abort(400,description=str(e))
        wb=Workbook(); ws=wb.active; ws.title="Overdue Details"
        ws.append(["VISIONARIES SMART KIKOBA","OVERDUE OBLIGATIONS"]); ws.append(["As at",as_at.isoformat()])
        ws.append(["Member No","Member Name","Type","Reference","Description","Due Date","Amount Due (TZS)","Amount Paid (TZS)","Outstanding (TZS)","Days Overdue"])
        for x in rows:
            m=x["member"]
            ws.append([m.member_no,m.full_name,x["category"],x["reference"],x["description"],x["due_date"].isoformat(),float(x["amount_due"]),float(x["amount_paid"]),float(x["outstanding"]),x["days_overdue"]])
        for col in ws.columns:
            letter=col[0].column_letter
            ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,14),42)
        ws.freeze_panes="A4"; ws.auto_filter.ref=ws.dimensions
        return excel_send(wb,f"Visionaries_Overdues_{kind}_{as_at.isoformat()}.xlsx")

    @app.route("/overdues/export.pdf")
    @login_required
    def overdue_export_pdf():
        u=current_user()
        mid=u.member_id if u.role=="Member" else request.args.get("member_id",type=int)
        if u.role=="Member" and not mid: abort(403)
        try: as_at=date.fromisoformat(request.args.get("as_at", "")) if request.args.get("as_at") else date.today()
        except ValueError: abort(400)
        kind=request.args.get("kind","ALL").upper(); period=request.args.get("period", "").strip()
        try:
            min_days=int(request.args["min_days"]) if request.args.get("min_days") else None
            max_days=int(request.args["max_days"]) if request.args.get("max_days") else None
            rows=filter_overdue_rows(overdue_obligations(as_at,mid),kind,period,min_days,max_days)
        except ValueError as e: abort(400,description=str(e))
        buff=io.BytesIO(); pdf=canvas.Canvas(buff,pagesize=A4); width,height=A4
        y=height-42; pdf.setFont("Helvetica-Bold",14); pdf.drawString(35,y,"VISIONARIES SMART KIKOBA")
        y-=20; pdf.setFont("Helvetica-Bold",11); pdf.drawString(35,y,"OVERDUE OBLIGATIONS REPORT")
        y-=16; pdf.setFont("Helvetica",8); pdf.drawString(35,y,f"As at {as_at.isoformat()} · Filter: {kind}")
        y-=24; pdf.setFont("Helvetica-Bold",7)
        headers=[("Member / Reference",35),("Type",225),("Due",300),("Outstanding TZS",365),("Days",500)]
        for label,x in headers: pdf.drawString(x,y,label)
        y-=8; pdf.line(35,y,560,y); y-=14; pdf.setFont("Helvetica",7)
        for row in rows:
            if y<45: pdf.showPage(); y=height-45; pdf.setFont("Helvetica",7)
            m=row["member"]
            pdf.drawString(35,y,(m.member_no+" "+m.full_name+" / "+row["reference"])[:45])
            pdf.drawString(225,y,row["category"][:16]); pdf.drawString(300,y,row["due_date"].isoformat())
            pdf.drawRightString(470,y,fmt(row["outstanding"])); pdf.drawRightString(535,y,str(row["days_overdue"]))
            y-=13
        pdf.save(); buff.seek(0)
        return send_file(buff,mimetype="application/pdf",as_attachment=True,download_name=f"Visionaries_Overdues_{kind}_{as_at.isoformat()}.pdf")

    @app.route("/messages",methods=["GET","POST"])
    @login_required
    def messages():
        u=current_user()
        if request.method=="POST":
            if u.role not in ["Administrator","Chairman","Secretary","Treasurer"]: abort(403)
            subject=request.form.get("subject","").strip(); body=request.form.get("body","").strip(); recipient=request.form.get("recipient_member_id","").strip()
            if not subject or not body: flash("Enter a subject and message.","danger")
            else:
                targets=Member.query.filter_by(active=True).all() if recipient=="all" else [db.get_or_404(Member,int(recipient))]
                msg=PortalMessage(sender_user_id=u.id,recipient_member_id=None if recipient=="all" else targets[0].id,subject=subject,body=body)
                db.session.add(msg)
                for target in targets:
                    kikoba_notify(subject,body,"Announcement",member_id=target.id,target_url=url_for("notifications"),email=True,immediate=True)
                db.session.commit(); delivery_result=deliver_immediate_kikoba_emails(); flash("Announcement published. Immediate email delivery attempted for verified, enabled recipients; see Email Delivery Logs for results.","success")
            return redirect(url_for("messages"))
        if u.role=="Member":
            rows=PortalMessage.query.filter((PortalMessage.recipient_member_id==None)|(PortalMessage.recipient_member_id==u.member_id)).order_by(PortalMessage.created_at.desc()).all()
        else: rows=PortalMessage.query.order_by(PortalMessage.created_at.desc()).all()
        return render_template("messages.html",rows=rows,members=Member.query.filter_by(active=True).order_by(Member.member_no).all())

    @app.route("/settings",methods=["GET","POST"])
    @roles_required("Administrator")
    def settings():
        if request.method=="POST":
            try:
                if money(request.form.get("minimum_share",0))<0 or money(request.form.get("minimum_social",0))<0:
                    raise ValueError("Monthly SHARE and SOCIAL minimums cannot be negative.")
            except Exception as e:
                flash(str(e),"danger"); return redirect(url_for("settings"))
            try:
                effective_month=request.form.get("minimum_effective_month") or add_months(date.today(),1).strftime("%Y-%m")
                effective_from=date.fromisoformat(effective_month+"-01")
                # Administrators may intentionally revise rates for a past,
                # current, or future month. The effective-dated history keeps
                # each later rate change intact; overdue and monthly reports
                # recalculate against the rate effective for the selected month.
            except ValueError as e:
                flash(str(e),"danger"); return redirect(url_for("settings"))
            for key in ["minimum_contribution","minimum_share","minimum_social","share_pct","social_pct","penalty_method","penalty_rate","penalty_fixed","grace_days","deadline_day"]:
                s=db.session.get(Setting,key)
                if not s: s=Setting(key=key,value=request.form.get(key,"")); db.session.add(s)
                else: s.value=request.form.get(key,"")
            history=ContributionMinimumHistory.query.filter_by(effective_from=effective_from).first()
            if not history:
                history=ContributionMinimumHistory(effective_from=effective_from,created_by=current_user().id)
                db.session.add(history)
            history.minimum_share=money(request.form.get("minimum_share",0))
            history.minimum_social=money(request.form.get("minimum_social",0))
            history.created_by=current_user().id
            db.session.commit(); flash(f"Monthly SHARE and SOCIAL minimums saved effective from {effective_month}. Historical months from that date will use the revised rates, until another effective date takes over.","success"); return redirect(url_for("settings"))
        vals={x.key:x.value for x in Setting.query.all()}
        vals.setdefault("minimum_contribution","100000"); vals.setdefault("minimum_share","80000"); vals.setdefault("minimum_social","20000"); vals.setdefault("share_pct","50"); vals.setdefault("social_pct","50")
        vals.setdefault("penalty_method","percentage"); vals.setdefault("penalty_rate","30"); vals.setdefault("penalty_fixed","0")
        vals.setdefault("grace_days","0"); vals.setdefault("deadline_day","30")
        vals.setdefault("minimum_effective_month","2026-11")
        return render_template("settings.html",vals=vals)
    def loan_reconciliation_rows(as_at=None):
        """Read-only comparison of every loan's schedule and linked loan ledger.

        Includes opening/imported and newly issued loans, even when no repayment
        exists or no discrepancy is found. Reversal rows reduce their matching
        ledger category and are included in the overall and instalment totals.
        """
        as_at = as_at or date.today()
        output=[]
        for loan in Loan.query.order_by(Loan.loan_no).all():
            linked=(Transaction.query.filter(Transaction.loan_id==loan.id,
                Transaction.transaction_date<=as_at,
                Transaction.category.in_(["LOAN_DISBURSEMENT","LOAN_PRINCIPAL","LOAN_INTEREST"]),
                Transaction.status.in_(["Posted","Reversal"])).all())
            ledger={}
            unassigned=[]
            paired_reversals=[]
            disbursement=Decimal("0.00")
            ledger_principal_paid=Decimal("0.00")
            ledger_interest_paid=Decimal("0.00")
            for txn in linked:
                amount=_effective_ledger_amount(txn)
                if txn.status=="Reversal" and amount==0:
                    paired_reversals.append(txn.reference)
                    continue
                if txn.category=="LOAN_DISBURSEMENT":
                    disbursement += amount
                    continue
                if txn.category=="LOAN_PRINCIPAL": ledger_principal_paid += amount
                else: ledger_interest_paid += amount
                no=_transaction_installment_no(txn)
                if no is None:
                    unassigned.append(txn.reference)
                    continue
                bucket=ledger.setdefault(no,{"principal":Decimal("0.00"),"interest":Decimal("0.00")})
                bucket["principal" if txn.category=="LOAN_PRINCIPAL" else "interest"] += amount
            differences=[]
            for inst in loan.schedules:
                expected=ledger.get(inst.installment_no,{"principal":Decimal("0.00"),"interest":Decimal("0.00")})
                current_p=money(inst.principal_paid); current_i=money(inst.interest_paid)
                if current_p != expected["principal"] or current_i != expected["interest"]:
                    differences.append({"no":inst.installment_no,"current_p":current_p,"ledger_p":expected["principal"],
                        "current_i":current_i,"ledger_i":expected["interest"]})
            schedule_p,schedule_i=loan_outstanding(loan)
            ledger_outstanding=max(disbursement-ledger_principal_paid,Decimal("0.00"))
            schedule_paid=money(loan.principal)-schedule_p
            flags=[]
            if disbursement != money(loan.principal): flags.append("disbursement_mismatch")
            if ledger_outstanding != schedule_p: flags.append("outstanding_principal_mismatch")
            if differences: flags.append("instalment_allocation_mismatch")
            if unassigned: flags.append("unassigned_repayment")
            output.append({"loan":loan,"differences":differences,"unassigned":unassigned,
                "paired_reversals":paired_reversals,
                "posted_count":len(linked),"ledger_p":ledger_principal_paid,"ledger_i":ledger_interest_paid,
                "disbursement":disbursement,"schedule_principal":schedule_p,
                "ledger_outstanding":ledger_outstanding,"schedule_interest":schedule_i,
                "flags":flags,"status":"REVIEW" if flags else "OK",
                "schedule_paid":schedule_paid})
        return output

    @app.route("/admin/loan-reconciliation")
    @roles_required("Administrator")
    def loan_reconciliation():
        as_at=date.today()
        return render_template("loan_reconciliation.html", rows=loan_reconciliation_rows(as_at),
            mkoba=mkoba_balance_components(as_at), as_at=as_at)

    @app.route("/admin/loan-reconciliation/<int:loan_id>/repair", methods=["POST"])
    @roles_required("Administrator")
    def repair_loan_reconciliation(loan_id):
        """Rebuild schedule paid allocations from surviving posted repayment transactions only."""
        loan=db.get_or_404(Loan,loan_id)
        try:
            posted=(Transaction.query.filter_by(loan_id=loan.id,status="Posted")
                .filter(Transaction.category.in_(["LOAN_PRINCIPAL","LOAN_INTEREST"])).with_for_update().all())
            allocations={inst.installment_no:{"principal":Decimal("0.00"),"interest":Decimal("0.00")} for inst in loan.schedules}
            for txn in posted:
                m=re.search(r"instalment\s+(\d+)",txn.description or "",re.I)
                if not m: m=re.search(r"-(?:I|P)-(\d{3})$",txn.reference or "",re.I)
                if not m: raise ValueError(f"Cannot safely allocate {txn.reference}; no schedule changes were made.")
                no=int(m.group(1))
                if no not in allocations: raise ValueError(f"Instalment {no} does not exist for {loan.loan_no}; no changes were made.")
                key="principal" if txn.category=="LOAN_PRINCIPAL" else "interest"
                allocations[no][key]+=money(txn.amount)
            for inst in loan.schedules:
                values=allocations[inst.installment_no]
                if values["principal"] > money(inst.principal_due) or values["interest"] > money(inst.interest_due):
                    raise ValueError(f"Posted ledger exceeds instalment {inst.installment_no} due amount; no changes were made.")
            for inst in loan.schedules:
                values=allocations[inst.installment_no]
                inst.principal_paid=values["principal"]
                inst.interest_paid=values["interest"]
            p_out,i_out=loan_outstanding(loan)
            loan.status="Closed" if p_out+i_out==0 else "Active"
            db.session.commit()
            flash(f"Loan {loan.loan_no} schedule rebuilt from {len(posted)} surviving posted repayment entries. Outstanding principal TZS {fmt(p_out)}; interest TZS {fmt(i_out)}. M-Koba figures have been recalculated from the posted ledger.","success")
        except Exception as e:
            db.session.rollback(); flash(f"Repair stopped safely: {e}","danger")
        return redirect(url_for("loan_reconciliation"))

    @app.route("/transactions/<int:tid>/reverse",methods=["POST"])
    @roles_required("Administrator","Chairman")
    def reverse_transaction(tid):
        """Permanently delete a wrongly posted transaction and undo loan allocations.

        A repayment created by apply_repayment is stored as separate interest/principal
        rows with a shared REP-<token> prefix and an installment number in its reference.
        Deleting either component therefore deletes the complete repayment batch and
        restores every affected installment. No reversal transaction is created.
        """
        tx=db.get_or_404(Transaction,tid)
        if tx.status != "Posted":
            flash("Only currently posted transactions can be permanently deleted.", "warning")
            return redirect(request.referrer or url_for("reports"))
        try:
            delete_rows=[tx]
            # If the selected transaction was previously reversed, permanently remove
            # its linked legacy reversal row as well. Leaving that Reversal row behind
            # makes _net_posted_category treat the deleted repayment as a negative
            # repayment, which increases outstanding principal a second time and
            # understates the M-Koba balance by exactly the reversed principal amount.
            linked_ids=set()
            if tx.reversed_by:
                linked_ids.add(tx.reversed_by)
            linked_ids.update(r.id for r in Transaction.query.filter_by(reversed_by=tx.id).all())
            if linked_ids:
                linked_rows=Transaction.query.filter(Transaction.id.in_(linked_ids)).all()
                delete_rows.extend(r for r in linked_rows if r.id != tx.id)
            loan = db.session.get(Loan, tx.loan_id) if tx.loan_id else None
            if loan and tx.category == "LOAN_DISBURSEMENT":
                raise ValueError("A loan disbursement cannot be deleted from transaction history because it is linked to the loan principal record. Use the authorised loan-management correction process.")
            if loan and tx.category in {"LOAN_PRINCIPAL", "LOAN_INTEREST"}:
                # REP receipts are split over principal/interest and potentially
                # several instalments. Remove every split row from that one receipt.
                match=re.match(r"^(REP-[A-F0-9]+)-(?:I|P)-\d{3}$", tx.reference, re.I)
                if match:
                    batch_prefix=match.group(1)
                    batch_rows=(Transaction.query.filter(
                        Transaction.loan_id == loan.id,
                        Transaction.status == "Posted",
                        Transaction.reference.like(batch_prefix + "-%"),
                        Transaction.category.in_(["LOAN_PRINCIPAL", "LOAN_INTEREST"])
                    ).with_for_update().all())
                    known={r.id for r in delete_rows}
                    delete_rows.extend(r for r in batch_rows if r.id not in known)
                # Validate every schedule link before changing anything. This avoids
                # deleting a receipt while leaving its installment balance incorrect.
                restorations=[]
                for row in delete_rows:
                    # Only Posted repayment rows changed the installment allocation.
                    # Legacy Reversal rows are deleted with their original transaction,
                    # but must not be subtracted from the schedule a second time.
                    if row.status != "Posted" or row.category not in {"LOAN_PRINCIPAL", "LOAN_INTEREST"}:
                        continue
                    ref_match=re.search(r"instalment\s+(\d+)", row.description or "", re.I)
                    if not ref_match:
                        ref_match=re.search(r"-(?:I|P)-(\d{3})$", row.reference, re.I)
                    if not ref_match:
                        raise ValueError(f"Cannot safely identify the instalment for {row.reference}. No data was changed.")
                    installment_no=int(ref_match.group(1))
                    installment=LoanInstallment.query.filter_by(loan_id=loan.id, installment_no=installment_no).with_for_update().first()
                    if not installment:
                        raise ValueError(f"Instalment {installment_no} for {loan.loan_no} was not found. No data was changed.")
                    amount=money(row.amount)
                    if row.category == "LOAN_PRINCIPAL":
                        if money(installment.principal_paid) < amount:
                            raise ValueError(f"Principal allocation mismatch for {row.reference}. No data was changed.")
                        restorations.append((installment, "principal_paid", amount))
                    else:
                        if money(installment.interest_paid) < amount:
                            raise ValueError(f"Interest allocation mismatch for {row.reference}. No data was changed.")
                        restorations.append((installment, "interest_paid", amount))
                for installment, field, amount in restorations:
                    setattr(installment, field, money(getattr(installment, field)) - amount)
                remaining_principal, remaining_interest=loan_outstanding(loan)
                loan.status="Closed" if remaining_principal + remaining_interest == 0 else "Active"

            row_ids=[row.id for row in delete_rows]
            # Remove dependent weekly allocation rows explicitly for databases where
            # SQLite/PostgreSQL foreign-key cascade enforcement differs.
            ContributionWeekAllocation.query.filter(ContributionWeekAllocation.transaction_id.in_(row_ids)).delete(synchronize_session=False)
            # Clear legacy self-links before deleting, including links to a paired row.
            Transaction.query.filter(Transaction.reversed_by.in_(row_ids)).update({Transaction.reversed_by: None}, synchronize_session=False)
            for row in delete_rows:
                db.session.delete(row)
            db.session.commit()
            removed_total=sum((money(row.amount) for row in delete_rows), Decimal("0.00"))
            flash(f"Transaction permanently deleted. {len(delete_rows)} transaction record(s) removed; TZS {fmt(removed_total)} removed from the posted records.", "success")
        except Exception as e:
            db.session.rollback()
            flash(f"Permanent deletion failed safely. No changes were committed. Details: {e}", "danger")
        return redirect(request.referrer or url_for("reports"))
    @app.route("/admin/clear-monthly-entries", methods=["GET", "POST"])
    @roles_required("Administrator")
    def clear_monthly_entries():
        """Clear selected-month SHARE/SOCIAL contribution entries, opening balances, or both.

        Member profiles and login accounts are never deleted or modified. Loan
        records, loan repayments, cash movements, settings and other operational
        records are deliberately outside the scope of this tool.
        """
        if request.method == "POST":
            period = (request.form.get("period") or "").strip()
            scope = (request.form.get("clear_scope") or "contributions").strip()
            if scope not in {"contributions", "opening_balances", "both"}:
                flash("Select a valid clear-data option.", "danger")
                return redirect(url_for("clear_monthly_entries", period=period))
            if not re.fullmatch(r"\d{4}-\d{2}", period):
                flash("Select a valid month.", "danger")
                return redirect(url_for("clear_monthly_entries"))
            try:
                year, month = map(int, period.split("-"))
                start = date(year, month, 1)
                end = date(year, month, monthrange(year, month)[1])
            except ValueError:
                flash("Select a valid month.", "danger")
                return redirect(url_for("clear_monthly_entries"))

            scope_labels = {
                "contributions": "CONTRIBUTION ENTRIES",
                "opening_balances": "OPENING BALANCES",
                "both": "CONTRIBUTION ENTRIES AND OPENING BALANCES",
            }
            expected = f"CLEAR {scope_labels[scope]} FOR {period}"
            if request.form.get("confirmation", "").strip() != expected:
                flash(f"Confirmation did not match. Type exactly: {expected}", "danger")
                return redirect(url_for("clear_monthly_entries", period=period))

            try:
                contribution_rows = []
                opening_batches = []
                monthly_batch_count = 0
                if scope in {"contributions", "both"}:
                    # Select all original SHARE/SOCIAL entries dated in the chosen
                    # month, whether still Posted or already Reversed. Then include
                    # their paired reversal rows even when the reversal was dated
                    # in a later month, so clearing the original never leaves an
                    # orphan reversal entry behind.
                    original_contributions = Transaction.query.filter(
                        Transaction.transaction_date >= start,
                        Transaction.transaction_date <= end,
                        Transaction.status.in_(["Posted", "Reversed"]),
                        Transaction.category.in_(["SHARE", "SOCIAL"]),
                        Transaction.txn_type != "Reversal",
                    ).order_by(Transaction.transaction_date, Transaction.id).all()
                    contribution_rows = list(original_contributions)
                    if original_contributions:
                        original_refs = [row.reference for row in original_contributions]
                        reversal_ids = [row.reversed_by for row in original_contributions if row.reversed_by]
                        reversal_query = Transaction.query.filter(
                            Transaction.txn_type == "Reversal",
                            Transaction.category.in_(["SHARE", "SOCIAL"]),
                        )
                        reversal_conditions = []
                        if original_refs:
                            reversal_conditions.append(Transaction.description.in_(
                                ["Reversal of " + ref for ref in original_refs]
                            ))
                        if reversal_ids:
                            reversal_conditions.append(Transaction.id.in_(reversal_ids))
                        if reversal_conditions:
                            from sqlalchemy import or_
                            paired_reversals = reversal_query.filter(or_(*reversal_conditions)).all()
                            seen_ids = {row.id for row in contribution_rows}
                            contribution_rows.extend(row for row in paired_reversals if row.id not in seen_ids)
                if scope in {"contributions", "both"}:
                    monthly_batch_count = MonthlyContributionBatch.query.filter_by(period=period).delete(synchronize_session=False)
                if scope in {"opening_balances", "both"}:
                    opening_batches = OpeningBatch.query.filter(
                        OpeningBatch.opening_date >= start,
                        OpeningBatch.opening_date <= end,
                    ).order_by(OpeningBatch.id).all()

                # Remove allocation details before contribution transactions.
                contribution_ids = [row.id for row in contribution_rows]
                if contribution_ids:
                    ContributionWeekAllocation.query.filter(
                        ContributionWeekAllocation.transaction_id.in_(contribution_ids)
                    ).delete(synchronize_session=False)
                    Transaction.query.filter(Transaction.id.in_(contribution_ids)).delete(
                        synchronize_session=False
                    )

                # OpeningBatch.items has delete-orphan cascade; deleting the batch
                # removes its opening balance rows, but not Member or User rows.
                for batch in opening_batches:
                    db.session.delete(batch)

                db.session.commit()
                parts = []
                if scope in {"contributions", "both"}:
                    parts.append(f"{len(contribution_rows)} SHARE/SOCIAL contribution entries")
                if scope in {"opening_balances", "both"}:
                    parts.append(f"{len(opening_batches)} opening balance batch(es)")
                if scope in {"contributions", "both"}:
                    parts.append(f"{monthly_batch_count} monthly upload record(s)")
                flash(
                    f"Cleared {' and '.join(parts)} for {period}. Existing member profiles, member login accounts and all loan records were retained.",
                    "success",
                )
                return redirect(url_for("clear_monthly_entries", period=period, scope=scope))
            except Exception as e:
                db.session.rollback()
                flash(f"Monthly clear was cancelled and rolled back. No partial changes were committed. Details: {e}", "danger")
                return redirect(url_for("clear_monthly_entries", period=period, scope=scope))

        period = request.args.get("period", date.today().strftime("%Y-%m"))
        scope = request.args.get("scope", "contributions")
        try:
            y, m = map(int, period.split("-"))
            start = date(y, m, 1)
            end = date(y, m, monthrange(y, m)[1])
            original_contributions = Transaction.query.filter(
                Transaction.transaction_date >= start,
                Transaction.transaction_date <= end,
                Transaction.status.in_(["Posted", "Reversed"]),
                Transaction.category.in_(["SHARE", "SOCIAL"]),
                Transaction.txn_type != "Reversal",
            ).all()
            contribution_count = len(original_contributions)
            if original_contributions:
                original_refs = [row.reference for row in original_contributions]
                reversal_ids = [row.reversed_by for row in original_contributions if row.reversed_by]
                reversal_query = Transaction.query.filter(
                    Transaction.txn_type == "Reversal",
                    Transaction.category.in_(["SHARE", "SOCIAL"]),
                )
                reversal_conditions = []
                if original_refs:
                    reversal_conditions.append(Transaction.description.in_(
                        ["Reversal of " + ref for ref in original_refs]
                    ))
                if reversal_ids:
                    reversal_conditions.append(Transaction.id.in_(reversal_ids))
                if reversal_conditions:
                    from sqlalchemy import or_
                    contribution_count += reversal_query.filter(or_(*reversal_conditions)).count()
            opening_batch_count = OpeningBatch.query.filter(
                OpeningBatch.opening_date >= start,
                OpeningBatch.opening_date <= end,
            ).count()
            opening_row_count = db.session.query(func.count(OpeningBalance.id)).join(
                OpeningBatch, OpeningBalance.batch_id == OpeningBatch.id
            ).filter(OpeningBatch.opening_date >= start, OpeningBatch.opening_date <= end).scalar() or 0
        except Exception:
            period = date.today().strftime("%Y-%m")
            scope = "contributions"
            contribution_count = opening_batch_count = opening_row_count = 0
        return render_template(
            "clear_monthly_entries.html", period=period, scope=scope,
            contribution_count=contribution_count,
            opening_batch_count=opening_batch_count,
            opening_row_count=opening_row_count,
        )

    # Keep multiple stable entry URLs so administrators can reach this tool
    # even when an older bookmark or menu URL is in use. All aliases share
    # the same administrator-only handler and safety checks.
    @app.route("/clear-loans", methods=["GET", "POST"])
    @app.route("/admin/loans/clear", methods=["GET", "POST"])
    @app.route("/admin/clear-loans", methods=["GET", "POST"])
    @roles_required("Administrator")
    def clear_loans():
        """Clear loan-only data while preserving members, contributions and other services."""
        from sqlalchemy import inspect as sa_inspect, text as sa_text
        from decimal import Decimal

        def loan_counts():
            return {
                "loans": Loan.query.count(),
                "installments": LoanInstallment.query.count(),
                "applications": LoanApplication.query.count(),
                "import_reviews": LoanImportReview.query.count(),
                "loan_transactions": Transaction.query.filter(Transaction.loan_id.isnot(None)).count(),
                "opening_loan_balances": db.session.query(func.count(OpeningBalance.id)).filter(
                    (OpeningBalance.loan_principal != 0) | (OpeningBalance.loan_interest != 0)
                ).scalar() or 0,
            }

        counts = loan_counts()
        if request.method == "POST":
            if request.form.get("confirmation", "").strip() != "CLEAR ALL LOAN RECORDS":
                flash("Loan clear cancelled. Enter the exact confirmation phrase.", "danger")
                return redirect(url_for("clear_loans"))
            try:
                connection = db.session.connection()
                inspector = sa_inspect(connection)
                schema = connection.execute(sa_text("SELECT current_schema()")).scalar()
                if not schema:
                    raise RuntimeError("Could not determine the active database schema. No data was changed.")
                existing = set(inspector.get_table_names(schema=schema))
                signatures = {
                    "loan": {"loan_no", "member_id", "principal", "rate", "interest_total", "installments", "disbursement_date"},
                    "loan_installment": {"loan_id", "installment_no", "due_date", "principal_due", "interest_due"},
                    "loan_application": {"application_no", "member_id", "requested_amount", "purpose", "status"},
                    "loan_import_review": {"workbook_hash", "filename", "findings", "status"},
                    "transaction": {"reference", "member_id", "loan_id", "txn_type", "category", "amount", "transaction_date", "status", "reversed_by"},
                    "opening_balance": {"batch_id", "member_id", "share", "social", "loan_principal", "loan_interest"},
                }
                # Fail closed if any expected table exists with an unexpected structure.
                for table, required in signatures.items():
                    if table in existing:
                        actual = {col["name"] for col in inspector.get_columns(table, schema=schema)}
                        if not required.issubset(actual):
                            raise RuntimeError(f"Safety check stopped loan clearing: {schema}.{table} has an unexpected structure. No data was changed.")
                loan_ids = [row[0] for row in db.session.query(Loan.id).all()]
                loan_tx_ids = [row[0] for row in db.session.query(Transaction.id).filter(Transaction.loan_id.isnot(None)).all()]
                protected_targets = {"loan", "loan_installment", "loan_application", "loan_import_review", "transaction"}
                # Refuse to clear if an unknown/other-service table points at loan data.
                allowed_internal = {"contribution_week_allocation"}
                external = []
                for table in existing - protected_targets - allowed_internal:
                    for fk in inspector.get_foreign_keys(table, schema=schema):
                        if fk.get("referred_schema") in (None, schema) and fk.get("referred_table") in protected_targets:
                            external.append(f"{table} -> {fk.get('referred_table')}")
                if external:
                    raise RuntimeError("Safety check stopped loan clearing because an outside table references loan records (" + ", ".join(sorted(external)[:8]) + "). No data was changed.")

                # Remove only allocation rows attached to loan-linked transactions, if any.
                if loan_tx_ids and "contribution_week_allocation" in existing:
                    actual = {col["name"] for col in inspector.get_columns("contribution_week_allocation", schema=schema)}
                    if {"transaction_id"}.issubset(actual):
                        ContributionWeekAllocation.query.filter(ContributionWeekAllocation.transaction_id.in_(loan_tx_ids)).delete(synchronize_session=False)

                # Break self-references between original loan transactions and their reversals before deleting both.
                if loan_tx_ids:
                    Transaction.query.filter(Transaction.id.in_(loan_tx_ids)).update({Transaction.reversed_by: None}, synchronize_session=False)
                    Transaction.query.filter(Transaction.loan_id.isnot(None)).delete(synchronize_session=False)

                if loan_ids:
                    LoanInstallment.query.filter(LoanInstallment.loan_id.in_(loan_ids)).delete(synchronize_session=False)
                    Loan.query.filter(Loan.id.in_(loan_ids)).delete(synchronize_session=False)
                LoanApplication.query.delete(synchronize_session=False)
                LoanImportReview.query.delete(synchronize_session=False)

                # Keep opening-balance batches and contribution balances; clear only their loan components.
                OpeningBalance.query.update({OpeningBalance.loan_principal: Decimal("0.00"), OpeningBalance.loan_interest: Decimal("0.00")}, synchronize_session=False)
                db.session.commit()
                flash("Loan records cleared successfully. Members, users, contributions, SHARE/SOCIAL opening balances, group settings and unrelated service tables were preserved.", "success")
                return redirect(url_for("clear_loans"))
            except Exception as e:
                db.session.rollback()
                flash(f"Loan clearing was blocked or failed safely. All changes were rolled back. Details: {e}", "danger")
                counts = loan_counts()
        return render_template("clear_loans.html", counts=counts)

    @app.route("/admin/reset-operational-data",methods=["GET","POST"])
    @roles_required("Administrator")
    def reset_operational_data():
        """Safely clear only verified SMART KIKOBA operational tables.

        Fail closed if table ownership cannot be established or if another
        table (including another service) has a foreign key into a target.
        Never delete member/user/configuration tables or unknown tables.
        """
        if request.method == "POST":
            if request.form.get("confirmation") != "CLEAR SMART KIKOBA OPERATIONAL DATA":
                flash("Reset cancelled. Enter the exact confirmation phrase.", "danger")
                return redirect(url_for("reset_operational_data"))
            try:
                from sqlalchemy import inspect as sa_inspect, text as sa_text
                connection = db.session.connection()
                inspector = sa_inspect(connection)
                schema = connection.execute(sa_text("SELECT current_schema()")).scalar()
                if not schema:
                    raise RuntimeError("Could not determine the active database schema; no data was changed.")
                existing_tables = set(inspector.get_table_names(schema=schema))

                # Exact allowlist plus distinctive column signatures. Legacy
                # tables without a verifiable current signature are deliberately
                # excluded rather than guessed to belong to this application.
                required_columns = {
                    "contribution_week_allocation": {"transaction_id", "member_id", "period", "category", "week_no", "amount"},
                    "transaction": {"reference", "member_id", "loan_id", "txn_type", "category", "amount", "transaction_date", "status"},
                    "loan_installment": {"loan_id", "installment_no", "due_date", "principal_due", "interest_due"},
                    "loan_application": {"application_no", "member_id", "requested_amount", "purpose", "preferred_network", "mobile_number", "status"},
                    "loan_import_review": {"workbook_hash", "filename", "findings", "status"},
                    "loan": {"loan_no", "member_id", "principal", "rate", "interest_total", "installments", "disbursement_date"},
                    "opening_balance": {"batch_id", "member_id", "share", "social", "loan_principal"},
                    "opening_batch": {"batch_ref", "opening_date", "mpesa_opening", "status"},
                    "cash_movement": {"movement_date", "category", "amount", "direction", "description", "status"},
                    "mpesa_reconciliation": {"recon_date", "expected_balance", "actual_balance", "difference", "status"},
                    "portal_message": {"sender_user_id", "recipient_member_id", "subject", "body", "created_at"},
                    "contribution_period": {"period", "financial_year", "deadline_day", "minimum_amount", "share_pct", "social_pct"},
                    "kikoba_monthly_contribution_batch": {"batch_ref", "period", "file_hash", "row_count", "created_by", "created_at"},
                }
                targets = set()
                for table, required in required_columns.items():
                    if table in existing_tables:
                        actual = {col["name"] for col in inspector.get_columns(table, schema=schema)}
                        if not required.issubset(actual):
                            raise RuntimeError(
                                f"Safety check stopped the reset: table {schema}.{table} does not match "
                                "the expected SMART KIKOBA structure. No data was changed."
                            )
                        targets.add(table)

                # A non-target table referencing any target could be damaged by
                # a cascading delete. Stop before deleting anything in that case.
                external_references = []
                for table in existing_tables - targets:
                    for fk in inspector.get_foreign_keys(table, schema=schema):
                        if fk.get("referred_schema") in (None, schema) and fk.get("referred_table") in targets:
                            external_references.append(f"{table} -> {fk.get('referred_table')}")
                if external_references:
                    details = ", ".join(sorted(external_references)[:8])
                    raise RuntimeError(
                        "Safety check stopped the reset because tables outside the SMART KIKOBA "
                        f"allowlist reference operational tables ({details}). No data was changed."
                    )

                # Build child-before-parent order using only verified targets.
                children = {name: set() for name in targets}
                for child in targets:
                    for fk in inspector.get_foreign_keys(child, schema=schema):
                        ref_schema = fk.get("referred_schema")
                        parent = fk.get("referred_table")
                        if ref_schema in (None, schema) and parent in targets and parent != child:
                            children[parent].add(child)
                ordered, visiting, visited = [], set(), set()
                def visit(table):
                    if table in visited or table in visiting:
                        return
                    visiting.add(table)
                    for child in sorted(children.get(table, ())):
                        visit(child)
                    visiting.remove(table)
                    visited.add(table)
                    ordered.append(table)
                for table in sorted(targets):
                    visit(table)

                preparer = db.engine.dialect.identifier_preparer
                quoted_schema = preparer.quote_schema(schema)
                for table in ordered:
                    quoted_table = preparer.quote(table)
                    connection.execute(sa_text(f"DELETE FROM {quoted_schema}.{quoted_table}"))

                db.session.commit()
                session.clear()
                flash(
                    "SMART KIKOBA operational records have been cleared. Member profiles, all user/login accounts, "
                    "group settings, contribution-rate history, annual goals, notification records and all "
                    "tables outside the verified SMART KIKOBA allowlist were preserved.",
                    "success",
                )
                return redirect(url_for("login"))
            except Exception as e:
                db.session.rollback()
                flash(f"Reset blocked or failed safely. The transaction was rolled back; no partial reset was committed. Details: {e}", "danger")
        return render_template("reset_data.html")

    @app.cli.command("init-kikoba-notifications")
    def init_kikoba_notifications():
        """Create only new Kikoba-owned approval/notification tables; never alter shared tables."""
        tables=[KikobaPendingContribution.__table__,KikobaNotification.__table__,
            KikobaEmailDelivery.__table__,KikobaEmailTemplate.__table__,KikobaNotificationRecipient.__table__,
            KikobaNotificationPushRun.__table__, KikobaWithdrawalRequest.__table__,
            OpeningContributionAllocation.__table__]
        db.metadata.create_all(bind=db.engine,tables=tables,checkfirst=True)
        ensure_kikoba_email_templates(); db.session.commit()
        print("Created/verified Kikoba pending-contribution, withdrawal and notification tables; default templates ensured.")

    @app.cli.command("init-db")
    def init_db():
        # Create newly introduced tables, then apply safe additive upgrades to
        # tables that may already exist in an older Render PostgreSQL database.
        db.create_all()
        if not ContributionMinimumHistory.query.filter(ContributionMinimumHistory.effective_from <= date(2026,11,1)).first():
            share_setting = Setting.query.filter_by(key="minimum_share").first()
            social_setting = Setting.query.filter_by(key="minimum_social").first()
            db.session.add(ContributionMinimumHistory(effective_from=date(2026,11,1),
                minimum_share=money(share_setting.value if share_setting else "50000"),
                minimum_social=money(social_setting.value if social_setting else "50000")))
            db.session.commit()
        admin_username=os.getenv("BOOTSTRAP_ADMIN_USERNAME","admin").strip() or "admin"
        if not User.query.filter_by(username=admin_username).first():
            u=User(username=admin_username,full_name="System Administrator",role="Administrator")
            password=os.getenv("BOOTSTRAP_ADMIN_PASSWORD")
            if not password: raise RuntimeError("Set BOOTSTRAP_ADMIN_PASSWORD before initialising the database.")
            u.set_password(password); db.session.add(u); db.session.commit()
        print("Database tables checked and administrator bootstrap completed. No placeholder members are created.")
    @app.route("/service-worker.js", methods=["GET"])
    def kikoba_service_worker():
        response = app.send_static_file("sw.js")
        response.headers["Service-Worker-Allowed"] = "/"
        response.headers["Cache-Control"] = "no-cache"
        return response

    return app
# Expose the Flask instance for both `gunicorn app:app` and `gunicorn wsgi:app`.
app = create_app()
def excel_send(wb, filename):
    b=io.BytesIO(); wb.save(b); b.seek(0)
    return send_file(b,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=filename)
