import os
import uuid
import calendar as pycalendar
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
from flask import Flask, render_template, request, redirect, url_for, flash, session, jsonify, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from flask_wtf import FlaskForm
from flask_wtf.csrf import CSRFProtect
from wtforms import StringField, SelectField, DateField, DecimalField, TextAreaField, SubmitField
from wtforms.validators import DataRequired, Optional, Length, NumberRange
from flask_migrate import Migrate
from sqlalchemy import and_, or_, func, delete, inspect, text, Boolean
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from io import BytesIO
import csv, io, smtplib, ssl, logging, hashlib, hmac, re, json, urllib.request, urllib.error
from email.message import EmailMessage
from decimal import Decimal, InvalidOperation
from sqlalchemy import UniqueConstraint
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-this-secret-key-before-production")
logging.basicConfig(level=os.environ.get("LOG_LEVEL", "INFO").upper())
logger = logging.getLogger("cettp.notifications")
database_url = os.environ.get("DATABASE_URL", "sqlite:///cettp.db")
if database_url.startswith("postgres://"):
    database_url = database_url.replace("postgres://", "postgresql://", 1)
app.config["SQLALCHEMY_DATABASE_URI"] = database_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 40 * 1024 * 1024  # 40 MB total request size
ALLOWED_ATTACHMENT_EXTENSIONS = {"pdf", "png", "jpg", "jpeg", "xlsx", "xls", "doc", "docx", "csv"}
MAX_ATTACHMENT_BYTES = 12 * 1024 * 1024  # 12 MB per file
ATTACHMENT_CATEGORIES = [
    ("cancelled_invoice_efd", "Cancelled invoice / EFD (mandatory at initiation)"),
    ("original_invoice", "Original invoice / supporting invoice"),
    ("tra_cancellation_note", "TRA cancellation note / approval"),
    ("credit_note", "Credit note"),
    ("replacement_invoice", "Corrected / replacement invoice"),
    ("other", "Other supporting document"),
]
db = SQLAlchemy(app)
csrf = CSRFProtect(app)
migrate = Migrate(app, db)

class CETTPUser(db.Model):
    __tablename__ = "cettp_users"
    id = db.Column(db.Integer, primary_key=True)
    email = db.Column(db.String(254), unique=True, nullable=False, index=True)
    full_name = db.Column(db.String(160), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="initiator")
    password_hash = db.Column(db.String(255), nullable=False)
    active = db.Column(db.Boolean, nullable=False, default=True)
    must_change_password = db.Column(db.Boolean, nullable=False, default=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    created_by = db.Column(db.String(254))


@app.before_request
def _invalidate_inactive_user_session():
    """Immediately end sessions for users who have been deactivated or deleted."""
    user_id = session.get("user_id")
    if user_id is None:
        return None
    user = db.session.get(CETTPUser, user_id)
    if user is None or not user.active:
        session.clear()
        if request.endpoint not in ("login", "static"):
            flash("Your CETTP account is no longer active. Please contact an administrator.", "warning")
            return redirect(url_for("login"))
    return None


# Integrated EFD-to-Invoice utility, available from the portal selection screen.
from efd_portal import efd_bp, make_verification_url, make_qr_image, normalize_time
app.register_blueprint(efd_bp, url_prefix="/efd-invoice")

STATUSES = [
    "Initiated", "Under Tax Review", "Returned for Clarification",
    "Approved for TRA Processing", "Submitted to TRA", "TRA Approved",
    "TRA Rejected", "Closed"
]
TYPES = [("Cancellation", "Policy Cancellation"), ("Endorsement", "Policy Endorsement")]
TRA_STATUSES = ["Not Submitted", "Pending", "Approved", "Rejected", "Not Applicable"]

class TaxLibraryBook(db.Model):
    __tablename__ = "tax_library_books"
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(220), nullable=False, index=True)
    category = db.Column(db.String(80), nullable=False, index=True)
    summary = db.Column(db.String(500))
    content = db.Column(db.Text, nullable=False)
    author = db.Column(db.String(160), nullable=False)
    status = db.Column(db.String(20), nullable=False, default="Draft", index=True)
    featured = db.Column(db.Boolean, nullable=False, default=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)
    published_at = db.Column(db.DateTime)


TAX_LIBRARY_CATEGORIES = [
    "VAT", "PAYE", "SDL", "Withholding Tax", "Income Tax",
    "EFD & Invoicing", "Tax Administration", "TRA Updates", "Tax Compliance Procedures",
]


class TaxCreditNote(db.Model):
    """Processed credit notes and the exact generated document retained for reference."""
    __tablename__ = "tax_credit_notes"
    id = db.Column(db.Integer, primary_key=True)
    credit_note_no = db.Column(db.String(100), nullable=False, unique=True, index=True)
    insured_name = db.Column(db.String(200), nullable=False, index=True)
    mobile_number = db.Column(db.String(60), nullable=False)
    country = db.Column(db.String(100), nullable=False, default="Tanzania")
    customer_tin = db.Column(db.String(40), nullable=False)
    vrn = db.Column(db.String(40))
    reference = db.Column(db.String(120))
    agent = db.Column(db.String(160), nullable=False)
    cover_type = db.Column(db.String(120), nullable=False)
    debit_note_no = db.Column(db.String(100), nullable=False)
    premium_description = db.Column(db.String(500), nullable=False)
    cancellation_reason = db.Column(db.Text, nullable=False)
    net_amount = db.Column(db.Numeric(18, 2), nullable=False)
    vat_amount = db.Column(db.Numeric(18, 2), nullable=False, default=0)
    gross_amount = db.Column(db.Numeric(18, 2), nullable=False)
    exchange_rate = db.Column(db.Numeric(18, 6), nullable=False, default=0)
    prepared_by = db.Column(db.String(120), nullable=False)
    credit_note_date = db.Column(db.Date, nullable=False)
    cancelled_efd_verification_code = db.Column(db.String(180), index=True)
    efd_code_updated_by = db.Column(db.String(120))
    efd_code_updated_at = db.Column(db.DateTime)
    document_filename = db.Column(db.String(180), nullable=False)
    document_data = db.Column(db.LargeBinary, nullable=False)
    status = db.Column(db.String(20), nullable=False, default="Processed", index=True)
    created_by = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, index=True)


class TaxCreditNoteAudit(db.Model):
    __tablename__ = "tax_credit_note_audit"
    id = db.Column(db.Integer, primary_key=True)
    credit_note_id = db.Column(db.Integer, db.ForeignKey("tax_credit_notes.id"), nullable=False, index=True)
    actor = db.Column(db.String(120), nullable=False)
    action = db.Column(db.String(80), nullable=False)
    details = db.Column(db.Text)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, index=True)


class SmartTodoTask(db.Model):
    __tablename__ = "smart_todo_tasks"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("cettp_users.id"), nullable=False, index=True)
    task_text = db.Column(db.String(500), nullable=False)
    priority = db.Column(db.String(10), nullable=False, default="Medium")
    planned_date = db.Column(db.Date, nullable=False, default=date.today, index=True)
    due_time = db.Column(db.String(5))
    status = db.Column(db.String(20), nullable=False, default="Pending", index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    completed_at = db.Column(db.DateTime)
    last_reminded_at = db.Column(db.DateTime)
    reminder_count = db.Column(db.Integer, nullable=False, default=0)
    carry_forward_count = db.Column(db.Integer, nullable=False, default=0)


class SmartTodoDayName(db.Model):
    __tablename__ = "smart_todo_day_names"
    id = db.Column(db.Integer, primary_key=True)
    weekday = db.Column(db.Integer, nullable=False, unique=True)  # Monday=0
    nickname = db.Column(db.String(60), nullable=False)


class Case(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    reference = db.Column(db.String(30), unique=True, nullable=False, index=True)
    case_type = db.Column(db.String(30), nullable=False)
    policy_number = db.Column(db.String(80), nullable=False, index=True)
    customer_name = db.Column(db.String(160), nullable=False, index=True)
    customer_tin = db.Column(db.String(40))
    product = db.Column(db.String(100))
    branch = db.Column(db.String(100))
    underwriter = db.Column(db.String(120))
    reason = db.Column(db.Text, nullable=False)
    effective_date = db.Column(db.Date, nullable=False)
    original_invoice_no = db.Column(db.String(100))
    original_invoice_amount = db.Column(db.Numeric(16,2), default=0)
    adjustment_amount = db.Column(db.Numeric(16,2), default=0)
    vat_amount = db.Column(db.Numeric(16,2), default=0)
    credit_note_no = db.Column(db.String(100))
    replacement_invoice_no = db.Column(db.String(100))
    adjustment_reference = db.Column(db.String(100))
    tra_status = db.Column(db.String(40), default="Not Submitted")
    tra_reference = db.Column(db.String(100))
    workflow_status = db.Column(db.String(50), default="Initiated", nullable=False)
    initiator_name = db.Column(db.String(120), nullable=False)
    tax_owner = db.Column(db.String(120))
    tax_notes = db.Column(db.Text)
    closure_notes = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    closed_at = db.Column(db.DateTime)

class AuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    case_id = db.Column(db.Integer, db.ForeignKey("case.id"), nullable=False, index=True)
    actor_role = db.Column(db.String(30), nullable=False)
    actor_name = db.Column(db.String(120))
    action = db.Column(db.String(120), nullable=False)
    details = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    case = db.relationship("Case", backref=db.backref("audit_logs", lazy=True, cascade="all, delete-orphan"))


class EmailNotificationLog(db.Model):
    """Audit trail for notification attempts; retained even if the case is later deleted."""
    id = db.Column(db.Integer, primary_key=True)
    case_id = db.Column(db.Integer, nullable=False, index=True)
    case_reference = db.Column(db.String(30), nullable=False, index=True)
    event_key = db.Column(db.String(40), nullable=False, default="new_request")
    recipient = db.Column(db.String(500), nullable=False)
    status = db.Column(db.String(20), nullable=False, default="pending", index=True)
    attempts = db.Column(db.Integer, nullable=False, default=0)
    error_message = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    sent_at = db.Column(db.DateTime)
    __table_args__ = (UniqueConstraint("case_id", "event_key", name="uq_email_notification_case_event"),)


class PortalEmailLog(db.Model):
    """Central audit log for every outbound CETTP email."""
    __tablename__ = "portal_email_logs"
    id = db.Column(db.Integer, primary_key=True)
    module = db.Column(db.String(80), nullable=False, index=True)
    event_key = db.Column(db.String(100), nullable=False, index=True)
    reference_id = db.Column(db.Integer, index=True)
    recipient = db.Column(db.String(1000), nullable=False)
    subject = db.Column(db.String(255), nullable=False)
    status = db.Column(db.String(30), nullable=False, default="pending", index=True)
    attempts = db.Column(db.Integer, nullable=False, default=0)
    error_message = db.Column(db.String(2000))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    sent_at = db.Column(db.DateTime)


class InAppNotification(db.Model):
    """In-portal alert created when a new cancellation/endorsement case is submitted."""
    id = db.Column(db.Integer, primary_key=True)
    case_id = db.Column(db.Integer, db.ForeignKey("case.id", ondelete="CASCADE"), nullable=False, index=True)
    case_reference = db.Column(db.String(30), nullable=False, index=True)
    title = db.Column(db.String(180), nullable=False)
    message = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    case = db.relationship("Case", backref=db.backref("in_app_notifications", lazy=True, cascade="all, delete-orphan"))


class InAppNotificationRead(db.Model):
    """Per Tax Compliance actor read receipt; unread state is individual to the logged-in reviewer."""
    id = db.Column(db.Integer, primary_key=True)
    notification_id = db.Column(db.Integer, db.ForeignKey("in_app_notification.id", ondelete="CASCADE"), nullable=False, index=True)
    actor_name = db.Column(db.String(120), nullable=False, index=True)
    read_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    notification = db.relationship("InAppNotification", backref=db.backref("read_receipts", lazy=True, cascade="all, delete-orphan"))
    __table_args__ = (UniqueConstraint("notification_id", "actor_name", name="uq_inapp_notification_actor_read"),)


class InitiatorNotification(db.Model):
    """Private in-app update for the Initiator who owns a case."""
    id = db.Column(db.Integer, primary_key=True)
    case_id = db.Column(db.Integer, db.ForeignKey("case.id", ondelete="CASCADE"), nullable=False, index=True)
    recipient_email = db.Column(db.String(254), nullable=False, index=True)
    title = db.Column(db.String(180), nullable=False)
    message = db.Column(db.Text, nullable=False)
    event_key = db.Column(db.String(80), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    read_at = db.Column(db.DateTime)
    case = db.relationship("Case", backref=db.backref("initiator_notifications", lazy=True, cascade="all, delete-orphan"))
    __table_args__ = (UniqueConstraint("case_id", "recipient_email", "event_key", name="uq_initiator_notification_event"),)


class ReconciliationItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    tax_type = db.Column(db.String(10), nullable=False, index=True)  # VAT or WHT
    period = db.Column(db.String(20), nullable=False, index=True)
    source = db.Column(db.String(80), nullable=False)
    reference = db.Column(db.String(120), index=True)
    counterparty = db.Column(db.String(180), index=True)
    category = db.Column(db.String(120))
    book_amount = db.Column(db.Numeric(16,2), nullable=False, default=0)
    tra_amount = db.Column(db.Numeric(16,2), nullable=False, default=0)
    notes = db.Column(db.Text)
    uploaded_by = db.Column(db.String(120))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

    @property
    def variance(self):
        return Decimal(str(self.book_amount or 0)) - Decimal(str(self.tra_amount or 0))

class VATReconBatch(db.Model):
    __tablename__ = "vat_recon_batches"
    id = db.Column(db.Integer, primary_key=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    source = db.Column(db.String(30), nullable=False, index=True)
    filename = db.Column(db.String(255), nullable=False)
    file_sha256 = db.Column(db.String(64), nullable=False, unique=True, index=True)
    row_count = db.Column(db.Integer, nullable=False, default=0)
    imported_by = db.Column(db.String(120), nullable=False)
    imported_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)


class VATReconTransaction(db.Model):
    __tablename__ = "vat_recon_transactions"
    id = db.Column(db.Integer, primary_key=True)
    batch_id = db.Column(db.Integer, db.ForeignKey("vat_recon_batches.id", ondelete="CASCADE"), nullable=False, index=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    source = db.Column(db.String(30), nullable=False, index=True)
    reference = db.Column(db.String(150), index=True)
    transaction_date = db.Column(db.Date)
    counterparty = db.Column(db.String(255), index=True)
    tin = db.Column(db.String(40), index=True)
    category = db.Column(db.String(100), index=True)
    vat_rate = db.Column(db.Numeric(6,2))
    taxable_value = db.Column(db.Numeric(20,2), nullable=False, default=0)
    vat_amount = db.Column(db.Numeric(20,2), nullable=False, default=0)
    gross_amount = db.Column(db.Numeric(20,2), nullable=False, default=0)
    description = db.Column(db.Text)
    batch = db.relationship("VATReconBatch", backref=db.backref("transactions", lazy=True, cascade="all, delete-orphan"))



class EFDReconBatch(db.Model):
    __tablename__ = "efd_recon_batches"
    id = db.Column(db.Integer, primary_key=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    source = db.Column(db.String(12), nullable=False, index=True)  # AIMS / TRA
    filename = db.Column(db.String(255), nullable=False)
    file_sha256 = db.Column(db.String(64), nullable=False, index=True)
    row_count = db.Column(db.Integer, nullable=False, default=0)
    imported_by = db.Column(db.String(180), nullable=False)
    imported_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    is_current = db.Column(db.Boolean, nullable=False, default=True, index=True)


class EFDReconRow(db.Model):
    __tablename__ = "efd_recon_rows"
    id = db.Column(db.Integer, primary_key=True)
    batch_id = db.Column(db.Integer, db.ForeignKey("efd_recon_batches.id", ondelete="CASCADE"), nullable=False, index=True)
    row_number = db.Column(db.Integer, nullable=False)
    verification_code = db.Column(db.String(120), index=True)
    policy_number = db.Column(db.String(120), index=True)
    policy_status = db.Column(db.String(60))
    transaction_type = db.Column(db.String(100))
    transaction_date = db.Column(db.String(40))
    customer_name = db.Column(db.String(255))
    customer_tin = db.Column(db.String(60))
    channel_name = db.Column(db.String(120))
    amount = db.Column(db.String(60))  # Legacy amount field retained for compatibility
    premium_ex_vat = db.Column(db.Numeric(20, 2))
    vat_amount = db.Column(db.Numeric(20, 2))
    raw_data = db.Column(db.Text)
    batch = db.relationship("EFDReconBatch", backref=db.backref("rows", cascade="all, delete-orphan", lazy=True))

class SupplierTINImportBatch(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    imported_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    imported_by = db.Column(db.String(120))
    added_tins = db.Column(db.Text, default='[]', nullable=False)
    updated_count = db.Column(db.Integer, default=0)
    @property
    def added_count(self):
        try: return len(__import__('json').loads(self.added_tins or '[]'))
        except Exception: return 0
    @property
    def total_count(self):
        return self.added_count + int(self.updated_count or 0)

class SupplierTINMaster(db.Model):
    """Reusable supplier/agency TIN reference; TIN is stored as text."""
    id = db.Column(db.Integer, primary_key=True)
    tin = db.Column(db.String(40), nullable=False, unique=True, index=True)
    agency_name = db.Column(db.String(240), nullable=False, index=True)
    proprietor_name = db.Column(db.String(240))
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    updated_by = db.Column(db.String(120))
    created_import_batch_id = db.Column(db.Integer, db.ForeignKey('supplier_tin_import_batch.id', ondelete='SET NULL'))


class WHTTINBatch(db.Model):
    # Explicit name is required because the acronym-heavy class name is
    # otherwise auto-converted to a different table name by Flask-SQLAlchemy.
    __tablename__ = "wht_tin_batch"
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    imported_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    imported_by = db.Column(db.String(120))
    row_count = db.Column(db.Integer, default=0)
    period = db.Column(db.String(7), index=True)  # YYYY-MM, optional


class WHTTINLedgerRow(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    batch_id = db.Column(db.Integer, db.ForeignKey('wht_tin_batch.id', ondelete='CASCADE'), nullable=False, index=True)
    sheet_name = db.Column(db.String(120), nullable=False)
    ledger_type = db.Column(db.String(120), nullable=False)
    row_number = db.Column(db.Integer, nullable=False)
    raw_data = db.Column(db.Text, nullable=False)
    supplier_name = db.Column(db.String(240), index=True)
    matched_tin = db.Column(db.String(40))
    candidate_tin = db.Column(db.String(40))
    candidate_name = db.Column(db.String(240))
    match_source = db.Column(db.String(40))
    confidence = db.Column(db.Numeric(5,2), default=0)
    match_status = db.Column(db.String(30), nullable=False, default='Unmatched', index=True)
    reviewed_tin = db.Column(db.String(40))
    reviewed_by = db.Column(db.String(120))
    reviewed_at = db.Column(db.DateTime)
    batch = db.relationship('WHTTINBatch', backref=db.backref('rows', lazy=True, cascade='all, delete-orphan'))


class RegisterUpload(db.Model):
    """Monthly Premium Register upload history; stored separately to preserve existing V1.1 tables."""
    id = db.Column(db.Integer, primary_key=True)
    upload_batch = db.Column(db.String(80), unique=True, nullable=False, index=True)
    period = db.Column(db.String(7), nullable=False, index=True)  # YYYY-MM
    file_name = db.Column(db.String(255), nullable=False)
    source_rows = db.Column(db.Integer, default=0, nullable=False)
    negative_count = db.Column(db.Integer, default=0, nullable=False)
    matched_count = db.Column(db.Integer, default=0, nullable=False)
    different_count = db.Column(db.Integer, default=0, nullable=False)
    pure_count = db.Column(db.Integer, default=0, nullable=False)
    uploaded_by = db.Column(db.String(120))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)


class CancellationTrack(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    upload_batch = db.Column(db.String(80), index=True)
    transaction_date = db.Column(db.Date)
    document_no = db.Column(db.String(120), index=True)
    policy_number = db.Column(db.String(80), nullable=False, index=True)
    endorsement_no = db.Column(db.String(120))
    insured_name = db.Column(db.String(180))
    product = db.Column(db.String(120))
    branch_name = db.Column(db.String(120))
    transaction_type = db.Column(db.String(100))
    negative_amount = db.Column(db.Numeric(16,2), nullable=False, default=0)
    matched_positive_amount = db.Column(db.Numeric(16,2), nullable=False, default=0)
    matched_document_no = db.Column(db.String(120))
    classification = db.Column(db.String(80), nullable=False)
    cancellation_reason = db.Column(db.Text)
    tra_status = db.Column(db.String(40), nullable=False, default="Not Submitted")
    tra_reference = db.Column(db.String(120))
    case_id = db.Column(db.Integer, db.ForeignKey("case.id"), index=True)
    imported_by = db.Column(db.String(120))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    case = db.relationship("Case", foreign_keys=[case_id])

class CaseAttachment(db.Model):
    """Case-level document stored in the database to avoid ephemeral-host filesystem loss."""
    id = db.Column(db.Integer, primary_key=True)
    case_id = db.Column(db.Integer, db.ForeignKey("case.id", ondelete="CASCADE"), nullable=False, index=True)
    category = db.Column(db.String(40), nullable=False, index=True)
    original_filename = db.Column(db.String(255), nullable=False)
    stored_filename = db.Column(db.String(255), nullable=False)
    content_type = db.Column(db.String(120), nullable=False, default="application/octet-stream")
    file_size = db.Column(db.Integer, nullable=False)
    file_data = db.Column(db.LargeBinary, nullable=False)
    uploaded_by = db.Column(db.String(120), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    active = db.Column(db.Boolean, default=True, nullable=False)
    case = db.relationship("Case", backref=db.backref("attachments", lazy=True, cascade="all, delete-orphan"))


class TaxDeadline(db.Model):
    """A filing or payment obligation tracked by Tax Compliance."""
    id = db.Column(db.Integer, primary_key=True)
    obligation = db.Column(db.String(140), nullable=False, index=True)
    tax_type = db.Column(db.String(40), nullable=False, index=True)
    activity = db.Column(db.String(100), nullable=False, default="Filing")  # Filing / Payment or descriptive activity
    period = db.Column(db.String(30), nullable=False, index=True)
    due_date = db.Column(db.Date, nullable=False, index=True)
    assigned_to = db.Column(db.String(120))
    status = db.Column(db.String(40), nullable=False, default="Upcoming", index=True)
    completed_date = db.Column(db.Date)
    payment_amount = db.Column(db.Numeric(16,2))
    control_number = db.Column(db.String(100))
    notes = db.Column(db.Text)
    created_by = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)




def _build_processed_manual_invoice_docx(original_data, original_filename, verification_code, receipt_time):
    """Preserve the uploaded DOCX and append its actual TRA verification details and QR."""
    ext = os.path.splitext(original_filename or "")[1].lower()
    if ext != ".docx":
        raise ValueError(
            f"Manual invoice format '{ext or 'unknown'}' is not supported for automatic QR embedding. "
            "Upload a DOCX invoice; the original file has been preserved."
        )
    if not original_data:
        raise ValueError("The original uploaded invoice is missing.")
    try:
        document = Document(BytesIO(original_data))
    except Exception as exc:
        raise ValueError("The original invoice is not a readable DOCX document.") from exc

    verification_url = make_verification_url(verification_code, receipt_time)
    qr_buffer = make_qr_image(verification_url)
    if not qr_buffer or not qr_buffer.getvalue():
        raise ValueError("TRA QR code generation returned an empty image.")

    # Append a verification panel to the existing document; do not rebuild its content.
    document.add_page_break()
    heading = document.add_heading("TRA EFD VERIFICATION DETAILS", level=1)
    heading.keep_with_next = True
    for label, value in (
        ("TRA Verification Code", verification_code),
        ("Receipt Time", receipt_time),
        ("TRA Verification URL", verification_url),
    ):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(4)
        run = paragraph.add_run(f"{label}: ")
        run.bold = True
        paragraph.add_run(value)
    document.add_paragraph("TRA Verification QR Code:").runs[0].bold = True
    qr_buffer.seek(0)
    document.add_picture(qr_buffer, width=Inches(2.0))
    out = BytesIO()
    document.save(out)
    data = out.getvalue()
    if not data:
        raise ValueError("The processed invoice document is empty.")
    return data, verification_url


def _processed_invoice_filename(original_filename):
    name = os.path.basename(original_filename or "invoice.docx")
    stem, ext = os.path.splitext(name)
    if stem.lower().endswith("_processed"):
        return name
    return f"{stem}_processed{ext}"


class EFDInvoiceRequest(db.Model):
    __tablename__ = "efd_invoice_requests"
    id = db.Column(db.Integer, primary_key=True)
    reference = db.Column(db.String(32), unique=True, nullable=False, index=True)
    requester_email = db.Column(db.String(180), nullable=False, index=True)
    requester_name = db.Column(db.String(180), nullable=False)
    supplier_name = db.Column(db.String(180), nullable=False)
    supplier_tin = db.Column(db.String(40))
    invoice_number = db.Column(db.String(100))
    invoice_date = db.Column(db.Date)
    amount = db.Column(db.Numeric(16,2))
    currency = db.Column(db.String(10), default="TZS")
    purpose = db.Column(db.Text, nullable=False)
    original_filename = db.Column(db.String(255), nullable=False)
    original_file_data = db.Column(db.LargeBinary, nullable=False)
    verification_code = db.Column(db.String(100))
    receipt_time = db.Column(db.String(20))
    verified_at = db.Column(db.DateTime)
    processed_filename = db.Column(db.String(255))
    processed_file_data = db.Column(db.LargeBinary)
    status = db.Column(db.String(40), nullable=False, default="Pending")
    tax_notes = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)


class DigitalTaxInvoice(db.Model):
    __tablename__ = "digital_tax_invoices"
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.Integer, db.ForeignKey("efd_invoice_requests.id", ondelete="CASCADE"), unique=True, nullable=False, index=True)
    invoice_data = db.Column(db.Text, nullable=False)
    vat_rate = db.Column(db.String(3), nullable=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)


class EFDRequestAudit(db.Model):
    __tablename__ = "efd_request_audit"
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.Integer, nullable=False, index=True)
    reference = db.Column(db.String(32), nullable=False)
    actor = db.Column(db.String(180), nullable=False)
    action = db.Column(db.String(80), nullable=False)
    comment = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)



class TaxDeadlineAudit(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    deadline_id = db.Column(db.Integer, db.ForeignKey("tax_deadline.id", ondelete="CASCADE"), nullable=False, index=True)
    actor = db.Column(db.String(120), nullable=False)
    action = db.Column(db.String(80), nullable=False)
    details = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    deadline = db.relationship("TaxDeadline", backref=db.backref("audit_entries", lazy=True, cascade="all, delete-orphan"))


class TaxDeadlineAttachment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    deadline_id = db.Column(db.Integer, db.ForeignKey("tax_deadline.id", ondelete="CASCADE"), nullable=False, index=True)
    filename = db.Column(db.String(255), nullable=False)
    content_type = db.Column(db.String(120), nullable=False, default="application/octet-stream")
    file_size = db.Column(db.Integer, nullable=False)
    file_data = db.Column(db.LargeBinary, nullable=False)
    uploaded_by = db.Column(db.String(120), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    deadline = db.relationship("TaxDeadline", backref=db.backref("attachments", lazy=True, cascade="all, delete-orphan"))


class InvestmentWHTBatch(db.Model):
    __tablename__ = "investment_wht_batches"
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    source_rows = db.Column(db.Integer, default=0, nullable=False)
    imported_rows = db.Column(db.Integer, default=0, nullable=False)
    skipped_rows = db.Column(db.Integer, default=0, nullable=False)
    uploaded_by = db.Column(db.String(120), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)


class InvestmentWHT(db.Model):
    __tablename__ = "investment_wht"
    id = db.Column(db.Integer, primary_key=True)
    bank_name = db.Column(db.String(180), nullable=False, index=True)
    bank_tin = db.Column(db.String(40), nullable=False, index=True)
    amount_invested = db.Column(db.Numeric(18, 2), nullable=False)
    nature = db.Column(db.String(80), nullable=False, default="Fixed Deposit")
    start_date = db.Column(db.Date, nullable=False)
    maturity_date = db.Column(db.Date, nullable=False, index=True)
    annual_rate = db.Column(db.Numeric(9, 5), nullable=False)
    calculated_interest = db.Column(db.Numeric(18, 2), nullable=False, default=0)
    confirmed_interest = db.Column(db.Numeric(18, 2))
    expected_wht = db.Column(db.Numeric(18, 2), nullable=False, default=0)
    actual_wht = db.Column(db.Numeric(18, 2), nullable=False, default=0)
    wht_rate = db.Column(db.Numeric(5, 2), nullable=False, default=10)
    certificate_reference = db.Column(db.String(150))
    certificate_date = db.Column(db.Date)
    certificate_filename = db.Column(db.String(255))
    certificate_content_type = db.Column(db.String(120))
    certificate_data = db.Column(db.LargeBinary)
    notes = db.Column(db.Text)
    batch_id = db.Column(db.Integer, db.ForeignKey("investment_wht_batches.id"), index=True)
    duplicate_key = db.Column(db.String(64), unique=True, nullable=False, index=True)
    created_by = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)

    @property
    def days_invested(self):
        return max(0, (self.maturity_date - self.start_date).days)

    @property
    def interest_for_wht(self):
        return self.confirmed_interest if self.confirmed_interest is not None else self.calculated_interest

    @property
    def outstanding_wht(self):
        # A WHT receivable only becomes outstanding when the investment has matured.
        if self.maturity_date > _investment_local_today():
            return Decimal("0.00")
        return max(Decimal("0.00"), Decimal(self.expected_wht or 0) - Decimal(self.actual_wht or 0))

    @property
    def wht_filing_deadline(self):
        next_month = date(self.maturity_date.year + (1 if self.maturity_date.month == 12 else 0),
                          1 if self.maturity_date.month == 12 else self.maturity_date.month + 1, 1)
        return date(next_month.year, next_month.month, 7)

    @property
    def status(self):
        today = _investment_local_today()
        if self.maturity_date > today:
            return "Upcoming maturity"
        if self.actual_wht and self.outstanding_wht > 0:
            return "Partially reconciled"
        if self.outstanding_wht > 0:
            return "Matured – WHT outstanding"
        if not self.certificate_data:
            return "WHT certificate pending"
        return "WHT fully reconciled"


class InvestmentWHTEmailLog(db.Model):
    __tablename__ = "investment_wht_email_logs"
    id = db.Column(db.Integer, primary_key=True)
    investment_id = db.Column(db.Integer, db.ForeignKey("investment_wht.id"), nullable=False, index=True)
    event_key = db.Column(db.String(100), nullable=False)
    event_date = db.Column(db.Date, nullable=False)
    recipient = db.Column(db.String(500), nullable=False)
    status = db.Column(db.String(30), nullable=False, default="pending")
    sent_at = db.Column(db.DateTime)
    error_message = db.Column(db.String(2000))
    __table_args__ = (UniqueConstraint("investment_id", "event_key", "event_date", name="uq_investment_wht_email_event"),)


class VatLedgerUpload(db.Model):
    """Immutable source workbook upload for the VAT control account."""
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    file_sha256 = db.Column(db.String(64), nullable=False, unique=True, index=True)
    file_data = db.Column(db.LargeBinary, nullable=False)
    output_rows = db.Column(db.Integer, nullable=False, default=0)
    input_rows = db.Column(db.Integer, nullable=False, default=0)
    period_from = db.Column(db.String(7))
    period_to = db.Column(db.String(7))
    uploaded_by = db.Column(db.String(120), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)


class VatLedgerEntry(db.Model):
    """A transaction parsed from ERP account 330101 or 330107."""
    id = db.Column(db.Integer, primary_key=True)
    upload_id = db.Column(db.Integer, db.ForeignKey("vat_ledger_upload.id", ondelete="CASCADE"), nullable=False, index=True)
    ledger_account = db.Column(db.String(6), nullable=False, index=True)
    tax_period = db.Column(db.String(7), nullable=False, index=True)
    gl_date = db.Column(db.Date)
    transaction_number = db.Column(db.String(100))
    transaction_date = db.Column(db.Date)
    creation_date = db.Column(db.Date)
    posting_date = db.Column(db.Date)
    document_number = db.Column(db.String(150))
    batch_name = db.Column(db.String(255))
    counterparty = db.Column(db.String(255))
    transaction_source = db.Column(db.String(80))
    transaction_type = db.Column(db.String(100))
    natural_account_description = db.Column(db.String(180))
    transaction_description = db.Column(db.Text)
    entered_amount = db.Column(db.Numeric(20, 4))
    entered_currency = db.Column(db.String(8))
    accounted_amount = db.Column(db.Numeric(20, 4), nullable=False)
    accounted_currency = db.Column(db.String(8))
    initiator = db.Column(db.String(180))
    classification = db.Column(db.String(40), nullable=False, default="UNCLASSIFIED", index=True)
    review_notes = db.Column(db.Text)
    reviewed_by = db.Column(db.String(120))
    reviewed_at = db.Column(db.DateTime)
    upload = db.relationship("VatLedgerUpload", backref=db.backref("entries", lazy=True, cascade="all, delete-orphan"))


class VatLedgerPeriodBalance(db.Model):
    """ERP opening/closing balance reported for an account and monthly period."""
    id = db.Column(db.Integer, primary_key=True)
    upload_id = db.Column(db.Integer, db.ForeignKey("vat_ledger_upload.id", ondelete="CASCADE"), nullable=False, index=True)
    ledger_account = db.Column(db.String(6), nullable=False, index=True)
    tax_period = db.Column(db.String(7), nullable=False, index=True)
    opening_balance = db.Column(db.Numeric(20, 4))
    closing_balance = db.Column(db.Numeric(20, 4))
    upload = db.relationship("VatLedgerUpload", backref=db.backref("period_balances", lazy=True, cascade="all, delete-orphan"))
    __table_args__ = (UniqueConstraint("upload_id", "ledger_account", "tax_period", name="uq_vat_ledger_period_balance"),)


VAT_MANUAL_CATEGORIES = {
    "INCREASING_ADJUSTMENT": ("Increasing adjustment", 1),
    "DECREASING_ADJUSTMENT": ("Decreasing adjustment", -1),
    "IMPORTED_SERVICE_OUTPUT_VAT": ("Imported services – output VAT", 1),
    "IMPORTED_SERVICE_INPUT_VAT": ("Imported services – input VAT credit", -1),
    "IMPORT_VAT_CREDIT": ("Import VAT credit", -1),
    "VAT_PAYMENT": ("VAT payment to TRA", -1),
    "VAT_REFUND_RECEIVED": ("VAT refund received", 1),
    "OTHER_INCREASE": ("Other increase in VAT liability", 1),
    "OTHER_DECREASE": ("Other decrease in VAT liability", -1),
}


class VatManualMovement(db.Model):
    """Manual VAT account movements not captured in the two ERP ledger extracts."""
    id = db.Column(db.Integer, primary_key=True)
    tax_period = db.Column(db.String(7), nullable=False, index=True)
    movement_date = db.Column(db.Date, nullable=False)
    category = db.Column(db.String(40), nullable=False)
    amount = db.Column(db.Numeric(20, 4), nullable=False)
    supply_value = db.Column(db.Numeric(20, 4))
    counterparty = db.Column(db.String(255))
    document_number = db.Column(db.String(180))
    reference = db.Column(db.String(180))
    notes = db.Column(db.Text)
    filename = db.Column(db.String(255))
    content_type = db.Column(db.String(120))
    file_data = db.Column(db.LargeBinary)
    created_by = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

    @property
    def liability_effect(self):
        return Decimal(str(self.amount or 0)) * Decimal(str(VAT_MANUAL_CATEGORIES.get(self.category, ("", 0))[1]))


class VatReturnRecord(db.Model):
    """Key figures and filing evidence for a submitted TRA VAT return."""
    id = db.Column(db.Integer, primary_key=True)
    tax_period = db.Column(db.String(7), nullable=False, unique=True, index=True)
    submission_date = db.Column(db.Date)
    return_reference = db.Column(db.String(150))
    output_tax = db.Column(db.Numeric(20, 4), default=0, nullable=False)
    input_tax = db.Column(db.Numeric(20, 4), default=0, nullable=False)
    increasing_adjustments = db.Column(db.Numeric(20, 4), default=0, nullable=False)
    decreasing_adjustments = db.Column(db.Numeric(20, 4), default=0, nullable=False)
    declared_net_tax = db.Column(db.Numeric(20, 4), default=0, nullable=False)
    notes = db.Column(db.Text)
    filename = db.Column(db.String(255))
    content_type = db.Column(db.String(120))
    file_data = db.Column(db.LargeBinary)
    updated_by = db.Column(db.String(120), nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)


class VatAuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    actor = db.Column(db.String(120), nullable=False)
    action = db.Column(db.String(80), nullable=False)
    record_type = db.Column(db.String(50), nullable=False)
    record_id = db.Column(db.Integer)
    details = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)


class CaseForm(FlaskForm):
    case_type = SelectField("Request type", choices=TYPES, validators=[DataRequired()])
    policy_number = StringField("Policy number", validators=[DataRequired(), Length(max=80)])
    customer_name = StringField("Customer / insured name", validators=[DataRequired(), Length(max=160)])
    customer_tin = StringField("Customer TIN", validators=[Optional(), Length(max=40)])
    product = StringField("Product / class", validators=[Optional(), Length(max=100)])
    branch = StringField("Branch", validators=[Optional(), Length(max=100)])
    underwriter = StringField("Underwriter", validators=[Optional(), Length(max=120)])
    initiator_name = StringField("Initiator name", validators=[DataRequired(), Length(max=120)])
    reason = TextAreaField("Reason for cancellation / endorsement", validators=[DataRequired(), Length(max=4000)])
    effective_date = DateField("Effective date", validators=[DataRequired()], format="%Y-%m-%d")
    original_invoice_no = StringField("Original invoice number", validators=[Optional(), Length(max=100)])
    original_invoice_amount = DecimalField("Original invoice amount (TZS)", validators=[Optional(), NumberRange(min=0)], places=2, default=0)
    adjustment_amount = DecimalField("Adjustment amount (TZS)", validators=[Optional()], places=2, default=0)
    vat_amount = DecimalField("VAT adjustment (TZS)", validators=[Optional()], places=2, default=0)
    submit = SubmitField("Submit request")

class TaxForm(FlaskForm):
    workflow_status = SelectField("Workflow status", choices=[(s,s) for s in STATUSES], validators=[DataRequired()])
    tra_status = SelectField("TRA status", choices=[(s,s) for s in TRA_STATUSES], validators=[DataRequired()])
    tax_owner = StringField("Tax owner", validators=[Optional(), Length(max=120)])
    tra_reference = StringField("TRA reference / acknowledgement", validators=[Optional(), Length(max=100)])
    credit_note_no = StringField("Credit note number", validators=[Optional(), Length(max=100)])
    replacement_invoice_no = StringField("Replacement invoice number", validators=[Optional(), Length(max=100)])
    adjustment_reference = StringField("Adjustment reference", validators=[Optional(), Length(max=100)])
    tax_notes = TextAreaField("Tax review notes", validators=[Optional(), Length(max=4000)])
    closure_notes = TextAreaField("Closure notes", validators=[Optional(), Length(max=2000)])
    submit = SubmitField("Save tax update")

def log_action(case, action, details=""):
    db.session.add(AuditLog(case_id=case.id, actor_role=session.get("role", "Unknown"),
                            actor_name=session.get("actor_name", ""), action=action, details=details))

def _notification_recipients():
    """Read approved portal notification recipients (comma/semicolon separated)."""
    raw = os.environ.get("CETTP_TAX_COMPLIANCE_EMAIL", "").strip()
    return [address.strip() for address in raw.replace(";", ",").split(",") if address.strip()]


def _central_send_email(module, event_key, subject, body, recipients=None, reference_id=None, attachments=None, html_body=None):
    """Send email independently of best-effort audit persistence.

    A failure to write the audit row must never prevent the SMTP attempt.
    Returns (delivered, error_message). Delivery is successful only after
    SMTP send_message completes without raising an exception.
    """
    recipients = recipients if recipients is not None else _notification_recipients()
    recipients = [str(x).strip() for x in (recipients or []) if str(x).strip()]
    recipient_label = ", ".join(recipients) if recipients else "NOT_CONFIGURED"
    # All portal notifications use the linked Gmail SMTP service.
    host = "smtp.gmail.com"
    try:
        port = int(os.environ.get("SMTP_PORT", "587"))
    except (TypeError, ValueError):
        port = 587
    username = os.environ.get("SMTP_USERNAME", "").strip()
    # Google App Passwords are commonly displayed with spaces; SMTP expects the
    # same 16 characters without visual grouping spaces.
    password = os.environ.get("SMTP_PASSWORD", "").replace(" ", "").strip()
    sender = os.environ.get("SMTP_FROM", "").strip() or username
    if "yahoo" in sender.lower():
        sender = username
    try:
        timeout = max(5, min(int(os.environ.get("SMTP_TIMEOUT", "15")), 60))
    except (TypeError, ValueError):
        timeout = 15

    delivered = False
    delivery_error = None
    if not recipients:
        delivery_error = "No recipient configured."
    elif "yahoo" in username.lower():
        delivery_error = "Yahoo sender credentials are no longer supported. Set SMTP_USERNAME to the Gmail address and SMTP_PASSWORD to its Google App Password in Render."
    elif not username or not password or not sender:
        delivery_error = "Gmail SMTP credentials incomplete. Set SMTP_USERNAME, SMTP_PASSWORD and SMTP_FROM (or let SMTP_FROM use SMTP_USERNAME) in Render."
    else:
        message = EmailMessage()
        message["Subject"] = subject or "CETTP notification"
        message["From"] = sender
        message["To"] = recipients[0]
        if len(recipients) > 1:
            message["Cc"] = ", ".join(recipients[1:])
        message.set_content(body or "")
        if html_body:
            message.add_alternative(html_body, subtype="html")
        for attachment in (attachments or []):
            try:
                filename, payload, content_type = attachment
                maintype, _, subtype = (content_type or "application/octet-stream").partition("/")
                message.add_attachment(payload, maintype=maintype or "application",
                                       subtype=subtype or "octet-stream", filename=filename)
            except Exception:
                logger.exception("Could not attach notification file module=%s event=%s", module, event_key)
        try:
            context = ssl.create_default_context()
            if port == 465 or os.environ.get("SMTP_USE_SSL", "").strip().lower() in {"1", "true", "yes"}:
                with smtplib.SMTP_SSL(host, port, timeout=timeout, context=context) as server:
                    server.ehlo()
                    server.login(username, password)
                    server.send_message(message)
            else:
                with smtplib.SMTP(host, port, timeout=timeout) as server:
                    server.ehlo()
                    if os.environ.get("SMTP_STARTTLS", "true").strip().lower() not in {"0", "false", "no"}:
                        server.starttls(context=context)
                        server.ehlo()
                    server.login(username, password)
                    server.send_message(message)
            delivered = True
        except Exception as exc:
            delivery_error = f"{type(exc).__name__}: {str(exc)[:1500]}"
            logger.exception("Central email delivery failed module=%s event=%s recipient=%s",
                             module, event_key, recipient_label)

    # Audit persistence is deliberately separate from delivery. A broken audit
    # schema/transaction must not suppress an otherwise deliverable email.
    try:
        log = PortalEmailLog(
            module=(module or "portal")[:80],
            event_key=(event_key or "notification")[:100],
            reference_id=reference_id,
            recipient=recipient_label[:1000],
            subject=(subject or "CETTP notification")[:255],
            status=("sent" if delivered else
                    ("not_configured" if delivery_error and
                     any(k in delivery_error.lower() for k in ("no recipient", "not configured", "incomplete"))
                     else "failed")),
            attempts=1 if recipients and username and password and sender else 0,
            error_message=(delivery_error[:2000] if delivery_error else None),
            sent_at=(datetime.utcnow() if delivered else None),
        )
        db.session.add(log)
        db.session.commit()
    except Exception:
        db.session.rollback()
        logger.exception(
            "Email was %s but central audit record could not be saved "
            "(module=%s event=%s recipient=%s reference_id=%s)",
            "delivered" if delivered else "not delivered",
            module, event_key, recipient_label, reference_id
        )

    if delivered:
        logger.info("Central email delivered module=%s event=%s recipient_count=%s",
                    module, event_key, len(recipients))
        return True, None
    return False, delivery_error or "Email delivery failed."

def send_new_request_notification(case):
    """Log and send one notification per initiated case via the central email service."""
    recipients = _notification_recipients()
    recipient_label = ", ".join(recipients) if recipients else "NOT_CONFIGURED"
    existing = EmailNotificationLog.query.filter_by(case_id=case.id, event_key="new_request").first()
    if existing:
        logger.info("New-request notification already logged for %s (status=%s)", case.reference, existing.status)
        return existing.status == "sent"

    log = EmailNotificationLog(case_id=case.id, case_reference=case.reference,
        event_key="new_request", recipient=recipient_label, status="pending", attempts=0)
    db.session.add(log)
    try:
        db.session.commit()
    except Exception:
        db.session.rollback()
        existing = EmailNotificationLog.query.filter_by(case_id=case.id, event_key="new_request").first()
        if existing:
            return existing.status == "sent"
        logger.exception("Unable to create request email log for %s", case.reference)
        return False

    amount = f"TZS {case.adjustment_amount:,.2f}" if case.adjustment_amount is not None else "Not provided"
    effective_date = case.effective_date.strftime("%d %b %Y") if case.effective_date else "Not provided"
    subject = f"CETTP – New {case.case_type} Request – {case.reference}"
    body = f"""A new cancellation/endorsement request has been submitted in Britam CETTP and requires Tax Compliance review.

Case reference: {case.reference}
Request type: {case.case_type}
Policy number: {case.policy_number}
Customer / insured: {case.customer_name}
Adjustment amount: {amount}
Effective date: {effective_date}
Initiator: {case.initiator_name}
Submitted (UTC): {case.created_at.strftime('%Y-%m-%d %H:%M UTC') if case.created_at else datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}
Workflow status: {case.workflow_status}

Reason:
{case.reason or 'Not provided'}

Open the request in CETTP after signing in: {os.environ.get('CETTP_BASE_URL', request.url_root.rstrip('/')).rstrip('/')}{url_for('case_detail', case_id=case.id)}

This is an automated notification. Please do not reply to this message.
"""
    ok, error = _central_send_email("case_workflow", "new_request", subject, body, recipients=recipients)
    log.attempts = 1
    log.status = "sent" if ok else ("not_configured" if error and any(term in error.lower() for term in ("not configured", "no recipient", "incomplete")) else "failed")
    log.sent_at = datetime.utcnow() if ok else None
    log.error_message = error
    db.session.commit()
    return ok

def make_reference():
    year = datetime.utcnow().year
    latest = Case.query.filter(Case.reference.like(f"CETTP-{year}-%")).order_by(Case.id.desc()).first()
    seq = int(latest.reference.rsplit("-", 1)[1]) + 1 if latest else 1
    return f"CETTP-{year}-{seq:05d}"

def _normalise_policy(value):
    """Compare policy identifiers consistently despite spaces/case/punctuation."""
    return "".join(ch for ch in str(value or "").upper() if ch.isalnum())

def _case_action_signature(case_type, policy_number, effective_date, invoice_no, amount):
    try:
        amount_value = abs(Decimal(str(amount or 0))).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError, TypeError):
        amount_value = Decimal("0.00")
    return (_normalise_policy(policy_number), str(case_type or "").strip().lower(),
            effective_date.isoformat() if effective_date else "", str(invoice_no or "").strip().upper(), amount_value)

def _find_duplicate_action(case_type, policy_number, effective_date, invoice_no, amount, exclude_case_id=None, exclude_tracker_id=None):
    """Find exact duplicate actions across initiator cases and Premium Register imports.

    Same-policy records of a different date/document/amount are surfaced as related
    actions, but are not blocked because one policy can legitimately have many endorsements.
    """
    target = _case_action_signature(case_type, policy_number, effective_date, invoice_no, amount)
    related = []
    for case in Case.query.all():
        if exclude_case_id and case.id == exclude_case_id:
            continue
        if _normalise_policy(case.policy_number) != target[0] or case.case_type.lower() != target[1]:
            continue
        related.append((case.reference, case.effective_date, case.original_invoice_no, case.adjustment_amount, case.workflow_status, case.tra_status))
        if _case_action_signature(case.case_type, case.policy_number, case.effective_date, case.original_invoice_no, case.adjustment_amount) == target:
            return ("case", case, related)
    # Tracker rows that have not yet been imported to CETTP also count as existing actions.
    tracker_rows = CancellationTrack.query.all()
    for row in tracker_rows:
        if exclude_tracker_id and row.id == exclude_tracker_id:
            continue
        inferred_type = "Endorsement" if (row.classification or "").startswith("Different amount") else "Cancellation"
        if _normalise_policy(row.policy_number) != target[0] or inferred_type.lower() != target[1]:
            continue
        related.append((f"Premium Register row #{row.id}", row.transaction_date, row.document_no, row.negative_amount, "Tracked", row.tra_status))
        if _case_action_signature(inferred_type, row.policy_number, row.transaction_date, row.document_no, row.negative_amount) == target:
            return ("tracker", row, related)
    return (None, None, related)

def _tax_actor_name():
    return (session.get("actor_name") or "Tax Compliance").strip()[:120]


def _notification_is_read(notification_id, actor_name=None):
    actor_name = actor_name or _tax_actor_name()
    return InAppNotificationRead.query.filter_by(notification_id=notification_id, actor_name=actor_name).first() is not None


@app.route("/tax-email", methods=["GET"])
def tax_email_settings():
    if not _tax_required(): return redirect(url_for("home"))
    logs = PortalEmailLog.query.order_by(PortalEmailLog.created_at.desc(), PortalEmailLog.id.desc()).limit(100).all()
    return render_template("tax_email_settings.html", email_logs=logs,
        smtp_host=(os.environ.get("SMTP_HOST", "smtp.gmail.com") if "yahoo" not in os.environ.get("SMTP_HOST", "smtp.gmail.com").lower() else "smtp.gmail.com"),
        smtp_port=os.environ.get("SMTP_PORT", "587"),
        smtp_username=os.environ.get("SMTP_USERNAME", ""),
        smtp_from=(os.environ.get("SMTP_FROM", "").strip() or os.environ.get("SMTP_USERNAME", "").strip()),
        recipients=os.environ.get("CETTP_TAX_COMPLIANCE_EMAIL", ""),
        configured=bool(os.environ.get("SMTP_USERNAME") and "yahoo" not in os.environ.get("SMTP_USERNAME", "").lower() and os.environ.get("SMTP_PASSWORD") and (os.environ.get("SMTP_FROM") or os.environ.get("SMTP_USERNAME"))))


@app.route("/tax-email/test", methods=["POST"])
def tax_email_test():
    if not _tax_required(): return redirect(url_for("home"))
    target = request.form.get("test_recipient", "").strip()
    if not target:
        target = os.environ.get("CETTP_EMAIL_TEST_TO", "").strip() or os.environ.get("CETTP_TAX_COMPLIANCE_EMAIL", "").strip()
    recipients = [x.strip() for x in target.replace(";", ",").split(",") if x.strip()]
    if not recipients:
        flash("Enter a test recipient or configure CETTP_TAX_COMPLIANCE_EMAIL.", "danger")
        return redirect(url_for("tax_email_settings"))
    subject = "CETTP email configuration test"
    body = f"This is a test email from Britam CETTP.\n\nSent at (UTC): {datetime.utcnow():%Y-%m-%d %H:%M:%S}\nSMTP host: {('smtp.gmail.com' if 'yahoo' in os.environ.get('SMTP_HOST', 'smtp.gmail.com').lower() else os.environ.get('SMTP_HOST', 'smtp.gmail.com'))}\nSMTP port: {os.environ.get('SMTP_PORT', '587')}\n\nIf you received this message, central CETTP email delivery is working."
    ok, error = _central_send_email("email_settings", "configuration_test", subject, body, recipients=recipients)
    if ok: flash(f"Test email sent successfully to {', '.join(recipients)}.", "success")
    else: flash(f"Email test failed: {error or 'Unknown email delivery error'}", "danger")
    return redirect(url_for("tax_email_settings"))


@app.route("/notifications")
def notifications():
    if session.get("role") not in ("tax", "admin"):
        return redirect(url_for("home"))
    actor = _tax_actor_name()
    rows = InAppNotification.query.order_by(InAppNotification.created_at.desc()).limit(250).all()
    read_ids = {r.notification_id for r in InAppNotificationRead.query.filter_by(actor_name=actor).all()}
    return render_template("notifications.html", notifications=rows, read_ids=read_ids, actor=actor, unread_count=sum(1 for row in rows if row.id not in read_ids))


@app.route("/notifications/<int:notification_id>/read", methods=["POST"])
def mark_notification_read(notification_id):
    if session.get("role") not in ("tax", "admin"):
        return redirect(url_for("home"))
    notification = InAppNotification.query.get_or_404(notification_id)
    actor = _tax_actor_name()
    existing = InAppNotificationRead.query.filter_by(notification_id=notification.id, actor_name=actor).first()
    if not existing:
        db.session.add(InAppNotificationRead(notification_id=notification.id, actor_name=actor))
        db.session.commit()
    return redirect(url_for("case_detail", case_id=notification.case_id))


@app.route("/notifications/read-all", methods=["POST"])
def mark_all_notifications_read():
    if session.get("role") not in ("tax", "admin"):
        return redirect(url_for("home"))
    actor = _tax_actor_name()
    read_ids = {r.notification_id for r in InAppNotificationRead.query.filter_by(actor_name=actor).all()}
    unread = InAppNotification.query.filter(~InAppNotification.id.in_(read_ids)).all() if read_ids else InAppNotification.query.all()
    now = datetime.utcnow()
    for item in unread:
        db.session.add(InAppNotificationRead(notification_id=item.id, actor_name=actor, read_at=now))
    db.session.commit()
    flash(f"Marked {len(unread)} notification(s) as read.", "success")
    return redirect(url_for("notifications"))


def _initiator_email():
    return (session.get("initiator_email") or session.get("actor_name") or "").strip().lower()


def _initiator_case_query():
    email = _initiator_email()
    if not email:
        return Case.query.filter(Case.id == -1)
    return Case.query.filter(func.lower(Case.initiator_name) == email)


def _initiator_case_access(case):
    if session.get("role") in ("tax", "admin"):
        return True
    if session.get("role") == "initiator" and (case.initiator_name or "").strip().lower() == _initiator_email():
        return True
    abort(403)


def _notify_initiator(case, event_key, title, message):
    recipient = (case.initiator_name or "").strip().lower()
    if not recipient or "@" not in recipient:
        return
    try:
        existing = InitiatorNotification.query.filter_by(case_id=case.id, recipient_email=recipient, event_key=event_key).first()
        if not existing:
            db.session.add(InitiatorNotification(case_id=case.id, recipient_email=recipient,
                title=title[:180], message=message, event_key=event_key[:80]))
    except Exception:
        logger.exception("Could not create initiator notification for %s", case.reference)


def _smart_todo_access_required():
    if session.get("role") != "tax" or not session.get("user_id"):
        abort(403)


def _smart_todo_day_names():
    defaults = {0: "Mapambano", 1: "Canuth", 2: "Winning Wednesday",
                3: "Thunder Thursday", 4: "Focus Friday", 5: "Reset Saturday",
                6: "Sunday Reflection"}
    try:
        saved = {row.weekday: row.nickname for row in SmartTodoDayName.query.all()}
        defaults.update(saved)
    except Exception:
        pass
    return defaults


@app.route("/smart-to-do", methods=["GET", "POST"])
def smart_todo():
    _smart_todo_access_required()
    user_id = session["user_id"]
    today = datetime.now(ZoneInfo("Africa/Dar_es_Salaam")).date()
    if request.method == "POST":
        task_text = request.form.get("task_text", "").strip()
        priority = request.form.get("priority", "Medium")
        due_time = request.form.get("due_time", "").strip()
        if not task_text:
            flash("Enter a task description.", "danger")
        elif priority not in ("High", "Medium", "Low"):
            flash("Select a valid priority.", "danger")
        else:
            task = SmartTodoTask(user_id=user_id, task_text=task_text[:500], priority=priority,
                                 planned_date=today, due_time=due_time or None)
            db.session.add(task)
            db.session.commit()
            flash("Task added to your daily plan.", "success")
        return redirect(url_for("smart_todo"))
    tasks = SmartTodoTask.query.filter_by(user_id=user_id).filter(
        or_(SmartTodoTask.status == "Pending",
            and_(SmartTodoTask.planned_date == today, SmartTodoTask.status == "Completed"))
    ).order_by(SmartTodoTask.status.desc(), SmartTodoTask.priority.asc(),
               SmartTodoTask.planned_date.asc(), SmartTodoTask.created_at.asc()).all()
    day_names = _smart_todo_day_names()
    nickname = day_names.get(today.weekday(), today.strftime("%A"))
    completed_today = SmartTodoTask.query.filter_by(user_id=user_id, status="Completed").filter(
        func.date(SmartTodoTask.completed_at) == today).count()
    pending_count = sum(1 for t in tasks if t.status == "Pending")
    total_today = SmartTodoTask.query.filter_by(user_id=user_id, planned_date=today).count()
    overdue_count = sum(1 for t in tasks if t.status == "Pending" and t.planned_date < today)
    completion_rate = round((completed_today / total_today) * 100) if total_today else 0
    month_weeks = pycalendar.Calendar(firstweekday=0).monthdayscalendar(today.year, today.month)
    month_label = today.strftime("%B %Y")
    task_days = sorted({t.planned_date.day for t in tasks if t.planned_date.year == today.year and t.planned_date.month == today.month})
    return render_template("smart_todo.html", tasks=tasks, today=today, nickname=nickname,
                           completed_today=completed_today, pending_count=pending_count,
                           total_today=total_today, day_names=day_names,
                           overdue_count=overdue_count, completion_rate=completion_rate,
                           month_weeks=month_weeks, month_label=month_label, task_days=task_days)


@app.route("/smart-to-do/<int:task_id>/complete", methods=["POST"])
def smart_todo_complete(task_id):
    _smart_todo_access_required()
    task = SmartTodoTask.query.filter_by(id=task_id, user_id=session["user_id"]).first_or_404()
    if task.status != "Completed":
        task.status = "Completed"
        task.completed_at = datetime.utcnow()
        db.session.commit()
        flash("Task marked as completed. Its reminders have stopped.", "success")
    return redirect(url_for("smart_todo"))


@app.route("/smart-to-do/<int:task_id>/carry-forward", methods=["POST"])
def smart_todo_carry_forward(task_id):
    _smart_todo_access_required()
    task = SmartTodoTask.query.filter_by(id=task_id, user_id=session["user_id"], status="Pending").first_or_404()
    task.planned_date = datetime.now(ZoneInfo("Africa/Dar_es_Salaam")).date()
    task.carry_forward_count = (task.carry_forward_count or 0) + 1
    db.session.commit()
    flash("Pending task carried into today's list. Reminder cycle continues.", "info")
    return redirect(url_for("smart_todo"))


@app.route("/smart-to-do/scheduled-check", methods=["POST"])
@csrf.exempt
def smart_todo_scheduled_check():
    """Secure external-scheduler entry point; no user login session required."""
    expected = os.environ.get("SMART_TODO_CRON_TOKEN", "").strip()
    auth_header = request.headers.get("Authorization", "").strip()
    supplied = auth_header[7:].strip() if auth_header.lower().startswith("bearer ") else request.headers.get("X-CETTP-REMINDER-TOKEN", "").strip()
    if not expected or not supplied or not hmac.compare_digest(expected, supplied):
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    try:
        from smart_todo_reminders import run_smart_todo_reminders
        stats = run_smart_todo_reminders()
        logger.info("Smart To Do external scheduled check completed: %s", stats)
        return jsonify({"ok": True, "message": "Smart To Do scheduled check completed", "stats": stats}), 200
    except Exception:
        db.session.rollback()
        logger.exception("Smart To Do external scheduled check failed")
        return jsonify({"ok": False, "error": "Scheduled check failed; inspect CETTP application logs"}), 500


@app.route("/smart-to-do/day-names", methods=["POST"])
def smart_todo_day_names_save():
    _smart_todo_access_required()
    if not session.get("is_admin"):
        abort(403)
    for weekday in range(7):
        nickname = request.form.get(f"day_{weekday}", "").strip()[:60]
        if nickname:
            row = SmartTodoDayName.query.filter_by(weekday=weekday).first()
            if row:
                row.nickname = nickname
            else:
                db.session.add(SmartTodoDayName(weekday=weekday, nickname=nickname))
    db.session.commit()
    flash("Daily nicknames updated.", "success")
    return redirect(url_for("smart_todo"))


@app.route("/")
def home():
    if session.get("role"):
        return redirect(url_for("initiator_dashboard" if session.get("role") == "initiator" else "dashboard"))
    return redirect(url_for("login"))

@app.route("/enter/tax", methods=["GET", "POST"])
def enter_tax_role():
    return redirect(url_for("login", next=request.args.get("next", "")))

@app.route("/enter/initiator", methods=["GET", "POST"])
def enter_initiator_role():
    return redirect(url_for("login", next=request.args.get("next", "")))

@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("role"):
        return redirect(url_for("initiator_dashboard" if session.get("role") == "initiator" else "dashboard"))
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        user = CETTPUser.query.filter(func.lower(CETTPUser.email) == email).first()
        if user and user.active and check_password_hash(user.password_hash, password):
            session.clear()
            # Keep the established tax workspace role for administrators so existing
            # tax-module guards and navigation remain backward compatible.
            session["role"] = "initiator" if user.role == "initiator" else "tax"
            session["is_admin"] = (user.role == "admin")
            session["user_id"] = user.id
            session["actor_name"] = user.full_name
            session["initiator_email"] = user.email if user.role == "initiator" else ""
            # First-login password changes are optional in this release.
            # Honour a protected destination (for example, an EFD portal deep link).
            # Otherwise use the single login page's explicit workspace selection.
            target = request.args.get("next", "")
            if target.startswith("/") and not target.startswith("//"):
                return redirect(target)
            workspace = (request.form.get("workspace") or "cettp").strip().lower()
            if workspace == "efd":
                return redirect(url_for("efd_portal.dashboard"))
            return redirect(url_for("initiator_dashboard" if user.role == "initiator" else "dashboard"))
        flash("Invalid email or password, or account is inactive.", "danger")
    return render_template("login.html")

@app.route("/change-password", methods=["GET", "POST"])
def change_password():
    user_id = session.get("user_id")
    if not user_id:
        return redirect(url_for("login"))
    user = CETTPUser.query.get(user_id)
    if not user:
        session.clear(); return redirect(url_for("login"))
    if request.method == "POST":
        new_password = request.form.get("new_password", "")
        confirm = request.form.get("confirm_password", "")
        valid_credential = new_password.isdigit() and len(new_password) == 4 if user.role == "initiator" else len(new_password) >= 8
        if not valid_credential:
            flash("Initiator PIN must be exactly 4 digits." if user.role == "initiator" else "Password must be at least 8 characters.", "danger")
        elif new_password != confirm:
            flash("Passwords do not match.", "danger")
        else:
            user.password_hash = generate_password_hash(new_password)
            user.must_change_password = False
            db.session.commit()
            flash("Password updated successfully.", "success")
            return redirect(url_for("initiator_dashboard" if user.role == "initiator" else "dashboard"))
    return render_template("change_password.html")

def _admin_required():
    if not session.get("is_admin"):
        abort(403)

@app.route("/admin/users", methods=["GET", "POST"])
def admin_users():
    _admin_required()
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        name = request.form.get("full_name", "").strip()
        role = request.form.get("role", "initiator")
        password = request.form.get("password", "")
        if role not in ("initiator", "tax", "admin"):
            flash("Invalid role selected.", "danger")
        elif not email or "@" not in email or not name or (role == "initiator" and not (password.isdigit() and len(password) == 4)) or (role != "initiator" and len(password) < 8):
            flash("Enter a valid work email and name. Initiators require a 4-digit numeric PIN; Admin and Tax Compliance users require at least 8 characters.", "danger")
        elif CETTPUser.query.filter(func.lower(CETTPUser.email) == email).first():
            flash("A user with that email already exists.", "danger")
        else:
            new_user = CETTPUser(email=email, full_name=name, role=role, password_hash=generate_password_hash(password), active=True, must_change_password=False, created_by=session.get("actor_name"))
            db.session.add(new_user)
            db.session.commit()
            portal_url = os.environ.get("CETTP_PORTAL_URL", "https://cettp-portal.onrender.com/").strip()
            credential_label = "PIN" if role == "initiator" else "Password"
            role_label = "Initiator" if role == "initiator" else ("Tax Compliance" if role == "tax" else "Administrator")
            email_subject = "CETTP Portal Access – Your Login Credentials"
            email_body = f"""Dear {name},

You have been assigned access to the CETTP Tax Compliance Portal.

Please use the credentials below to log in to the portal:

Portal link: {portal_url}
Login credentials:
Email: {email}
{credential_label}: {password}

Please click the link above to access the portal using your assigned credentials. Keep your login credentials secure and do not share them with anyone.

The portal is intended to facilitate our tax compliance processes, improve coordination, and make our internal workflows more efficient.

Let's keep our Tax Compliance Together. Ahsante sana.

Yours,
Filbert
Tax and Compliance Officer
Britam Insurance (Tanzania) Limited
"""
            sent, email_error = _central_send_email("user_access", "account_created", email_subject, email_body, recipients=[email], reference_id=new_user.id)
            if sent:
                flash("User account created successfully. Access notification email sent.", "success")
            else:
                flash(f"User account created, but access email failed: {email_error or 'Unknown error'}. Check SMTP settings and resend by resetting the credential.", "warning")
            return redirect(url_for("admin_users"))
    users = CETTPUser.query.order_by(CETTPUser.role, CETTPUser.full_name).all()
    return render_template("admin_users.html", users=users)

@app.route("/admin/users/<int:user_id>/role", methods=["POST"])
def admin_user_role(user_id):
    _admin_required()
    user = CETTPUser.query.get_or_404(user_id)
    new_role = request.form.get("role", "")
    if new_role not in ("initiator", "tax", "admin"):
        flash("Invalid role selected.", "danger")
    elif user.id == session.get("user_id") and user.role == "admin" and new_role != "admin":
        flash("You cannot remove your own administrator role while signed in.", "warning")
    elif user.role == "admin" and new_role != "admin" and user.active and CETTPUser.query.filter_by(role="admin", active=True).count() <= 1:
        flash("Cannot demote the last active administrator.", "warning")
    else:
        user.role = new_role
        db.session.commit()
        flash("User role updated.", "success")
    return redirect(url_for("admin_users"))

@app.route("/admin/users/<int:user_id>/toggle", methods=["POST"])
def admin_user_toggle(user_id):
    _admin_required()
    user = CETTPUser.query.get_or_404(user_id)
    if user.id == session.get("user_id"):
        flash("You cannot deactivate your own account while signed in.", "warning")
    elif user.role == "admin" and user.active and CETTPUser.query.filter_by(role="admin", active=True).count() <= 1:
        flash("Cannot deactivate the last active administrator.", "warning")
    else:
        user.active = not user.active
        db.session.commit()
        flash("User access status updated.", "success")
    return redirect(url_for("admin_users"))

@app.route("/admin/users/<int:user_id>/delete", methods=["POST"])
def admin_user_delete(user_id):
    """Permanently remove a user while retaining business/audit records."""
    _admin_required()
    user = CETTPUser.query.get_or_404(user_id)
    if user.id == session.get("user_id"):
        flash("You cannot permanently delete your own account while signed in.", "warning")
        return redirect(url_for("admin_users"))
    if user.role == "admin" and user.active and CETTPUser.query.filter_by(role="admin", active=True).count() <= 1:
        flash("Cannot delete the last active administrator. Assign another active administrator first.", "warning")
        return redirect(url_for("admin_users"))

    # Smart To Do tasks are private to the account and have a non-null user FK.
    # Remove only these user-owned tasks so the user row can be deleted safely.
    # Other business records and audit trails store actor names as text and remain intact.
    user_name = user.full_name
    user_email = user.email
    try:
        SmartTodoTask.query.filter_by(user_id=user.id).delete(synchronize_session=False)
        db.session.delete(user)
        db.session.commit()
    except Exception:
        db.session.rollback()
        logger.exception("Permanent CETTP user deletion failed for user id %s", user_id)
        flash("The user could not be deleted because a related record or database constraint prevented it. No changes were saved.", "danger")
        return redirect(url_for("admin_users"))

    logger.warning("CETTP user permanently deleted by %s: %s (%s)", session.get("actor_name", "Administrator"), user_name, user_email)
    flash(f"User {user_name} ({user_email}) was permanently deleted. Related personal Smart To Do tasks were also removed; existing business and audit records were retained.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/<int:user_id>/reset-password", methods=["POST"])
def admin_user_reset_password(user_id):
    _admin_required()
    user = CETTPUser.query.get_or_404(user_id)
    password = request.form.get("password", "")
    valid_credential = password.isdigit() and len(password) == 4 if user.role == "initiator" else len(password) >= 8
    if not valid_credential:
        flash("Initiator PIN must be exactly 4 digits." if user.role == "initiator" else "Password must be at least 8 characters.", "danger")
    else:
        user.password_hash = generate_password_hash(password)
        user.must_change_password = False
        db.session.commit()
        portal_url = os.environ.get("CETTP_PORTAL_URL", "https://cettp-portal.onrender.com/").strip()
        credential_label = "PIN" if user.role == "initiator" else "Password"
        email_subject = "CETTP Portal Access – Your Login Credentials"
        email_body = f"""Dear {user.full_name},

You have been assigned access to the CETTP Tax Compliance Portal.

Please use the credentials below to log in to the portal:

Portal link: {portal_url}
Login credentials:
Email: {user.email}
{credential_label}: {password}

Please click the link above to access the portal using your assigned credentials. Keep your login credentials secure and do not share them with anyone.

The portal is intended to facilitate our tax compliance processes, improve coordination, and make our internal workflows more efficient.

Let's keep our Tax Compliance Together. Ahsante sana.

Yours,
Filbert
Tax and Compliance Officer
Britam Insurance (Tanzania) Limited
"""
        sent, email_error = _central_send_email("user_access", "credential_reset", email_subject, email_body, recipients=[user.email], reference_id=user.id)
        if sent:
            flash("Credential reset successfully and updated credentials emailed to the user.", "success")
        else:
            flash(f"Credential reset successfully, but email failed: {email_error or 'Unknown error'}.", "warning")
    return redirect(url_for("admin_users"))

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/dashboard")
def dashboard():
    if session.get("role") not in ("tax", "admin"):
        return redirect(url_for("home"))
    total = Case.query.count()
    open_cases = Case.query.filter(Case.workflow_status != "Closed").count()
    awaiting_tra = Case.query.filter(Case.tra_status.in_(["Not Submitted", "Pending"])).count()
    closed = Case.query.filter_by(workflow_status="Closed").count()
    recent = Case.query.order_by(Case.created_at.desc()).limit(8).all()
    # Default overdue threshold is configurable in Render using CETTP_OVERDUE_DAYS.
    try:
        overdue_days = max(1, int(os.environ.get("CETTP_OVERDUE_DAYS", "5")))
    except (TypeError, ValueError):
        overdue_days = 5
    overdue_cutoff = datetime.utcnow() - timedelta(days=overdue_days)
    overdue_query = Case.query.filter(Case.workflow_status != "Closed", Case.created_at <= overdue_cutoff)
    overdue_count = overdue_query.count()
    overdue_cases = overdue_query.order_by(Case.created_at.asc()).limit(10).all()
    by_status = db.session.query(Case.workflow_status, func.count(Case.id)).group_by(Case.workflow_status).all()
    by_type = db.session.query(Case.case_type, func.count(Case.id)).group_by(Case.case_type).all()
    return render_template("dashboard.html", total=total, open_cases=open_cases, awaiting_tra=awaiting_tra,
                           closed=closed, recent=recent, by_status=by_status, by_type=by_type,
                           overdue_days=overdue_days, overdue_count=overdue_count, overdue_cases=overdue_cases, now_utc=datetime.utcnow())

@app.route("/initiator")
def initiator_dashboard():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    email = _initiator_email()
    cases = _initiator_case_query().order_by(Case.created_at.desc()).all()
    invoices = (EFDInvoiceRequest.query.filter(func.lower(EFDInvoiceRequest.requester_email) == email)
                .order_by(EFDInvoiceRequest.created_at.desc()).all()) if email else []
    try:
        overdue_days = max(1, int(os.environ.get("CETTP_OVERDUE_DAYS", "5")))
    except (TypeError, ValueError):
        overdue_days = 5
    cutoff = datetime.utcnow() - timedelta(days=overdue_days)

    def case_group(c):
        status = (c.workflow_status or "").strip().lower()
        if status == "draft": return "drafts"
        if status in ("returned for clarification", "returned", "returned to initiator"): return "returned"
        if status in ("closed", "tra approved"): return "completed"
        if status in ("tra rejected", "rejected", "cancelled", "archived"): return "excluded"
        if c.created_at and c.created_at <= cutoff: return "overdue"
        if status in ("initiated", "under tax review", "approved for tra processing", "submitted to tra", "processing", "resubmitted"):
            return "awaiting"
        return "awaiting" if status else "awaiting"

    def invoice_group(item):
        status = (item.status or "").strip().lower()
        if status == "draft": return "drafts"
        if status in ("returned for amendment", "returned to initiator"): return "returned"
        if status == "completed" and (item.processed_file_data or item.verification_code): return "completed"
        if status in ("rejected", "deleted", "cancelled", "archived"): return "excluded"
        if item.created_at and item.created_at <= cutoff: return "overdue"
        return "awaiting"

    groups = [case_group(c) for c in cases] + [invoice_group(i) for i in invoices]
    counts = {
        "all": len(cases) + len(invoices),
        "drafts": groups.count("drafts"),
        "awaiting": groups.count("awaiting"),
        "returned": groups.count("returned"),
        "completed": groups.count("completed"),
        "overdue": groups.count("overdue"),
    }
    recent = []
    for c in cases:
        recent.append({"reference": c.reference, "request_type": c.case_type or "Cancellation/Endorsement",
            "policy_number": c.policy_number or "—", "created_at": c.created_at, "status": c.workflow_status or "Status not recorded",
            "updated_at": c.updated_at or c.created_at, "url": url_for("case_detail", case_id=c.id),
            "group": case_group(c)})
    for item in invoices:
        policy = "—"
        try:
            inv = DigitalTaxInvoice.query.filter_by(request_id=item.id).first()
            data = json.loads(inv.invoice_data) if inv and inv.invoice_data else {}
            policy = data.get("policy_number") or data.get("policy_no") or data.get("policy") or "—"
        except Exception:
            pass
        recent.append({"reference": item.reference, "request_type": "EFD Invoice", "policy_number": policy,
            "created_at": item.created_at, "status": item.status or "Status not recorded",
            "updated_at": item.updated_at or item.created_at, "url": url_for("efd_request_detail", request_id=item.id),
            "group": invoice_group(item), "download_url": url_for("efd_request_processed", request_id=item.id) if (item.processed_file_data or item.verification_code) and item.status == "Completed" else None})
    recent.sort(key=lambda x: x["created_at"] or datetime.min, reverse=True)
    unread = InitiatorNotification.query.filter_by(recipient_email=email, read_at=None).count() if email else 0
    return render_template("initiator_dashboard.html", counts=counts, recent=recent[:10], overdue_days=overdue_days, unread=unread)


@app.route("/initiator/requests")
def initiator_requests():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    email = _initiator_email()
    filter_key = (request.args.get("status") or "all").strip().lower()
    cases = _initiator_case_query().order_by(Case.created_at.desc()).all()
    invoices = EFDInvoiceRequest.query.filter(func.lower(EFDInvoiceRequest.requester_email) == email).order_by(EFDInvoiceRequest.created_at.desc()).all() if email else []
    try: overdue_days = max(1, int(os.environ.get("CETTP_OVERDUE_DAYS", "5")))
    except (TypeError, ValueError): overdue_days = 5
    cutoff = datetime.utcnow() - timedelta(days=overdue_days)
    rows = []
    for c in cases:
        status = (c.workflow_status or "").strip().lower()
        if status == "draft": group = "drafts"
        elif status in ("returned for clarification", "returned", "returned to initiator"): group = "returned"
        elif status in ("closed", "tra approved"): group = "completed"
        elif status in ("tra rejected", "rejected", "cancelled", "archived"): group = "excluded"
        elif c.created_at and c.created_at <= cutoff: group = "overdue"
        else: group = "awaiting"
        rows.append({"reference":c.reference,"request_type":c.case_type or "Cancellation/Endorsement","policy_number":c.policy_number or "—","created_at":c.created_at,"status":c.workflow_status or "Status not recorded","updated_at":c.updated_at or c.created_at,"url":url_for("case_detail",case_id=c.id),"group":group,"download_url":None})
    for item in invoices:
        status=(item.status or "").strip().lower()
        if status == "draft": group="drafts"
        elif status in ("returned for amendment","returned to initiator"): group="returned"
        elif status == "completed" and (item.processed_file_data or item.verification_code): group="completed"
        elif status in ("rejected","deleted","cancelled","archived"): group="excluded"
        elif item.created_at and item.created_at <= cutoff: group="overdue"
        else: group="awaiting"
        policy="—"
        try:
            inv=DigitalTaxInvoice.query.filter_by(request_id=item.id).first(); data=json.loads(inv.invoice_data) if inv and inv.invoice_data else {}
            policy=data.get("policy_number") or data.get("policy_no") or data.get("policy") or "—"
        except Exception: pass
        rows.append({"reference":item.reference,"request_type":"EFD Invoice","policy_number":policy,"created_at":item.created_at,"status":item.status or "Status not recorded","updated_at":item.updated_at or item.created_at,"url":url_for("efd_request_detail",request_id=item.id),"group":group,"download_url":url_for("efd_request_processed",request_id=item.id) if item.status == "Completed" and (item.processed_file_data or item.verification_code) else None})
    rows.sort(key=lambda x:x["created_at"] or datetime.min, reverse=True)
    if filter_key in ("drafts","awaiting","returned","completed","overdue"):
        rows=[r for r in rows if r["group"]==filter_key]
    elif filter_key == "cases": rows=[r for r in rows if r["request_type"] != "EFD Invoice"]
    elif filter_key == "invoices": rows=[r for r in rows if r["request_type"] == "EFD Invoice"]
    else: filter_key="all"
    return render_template("initiator_requests.html", requests=rows, active_filter=filter_key, overdue_days=overdue_days)


@app.route("/initiator/notifications")
def initiator_notifications():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    rows = InitiatorNotification.query.filter_by(recipient_email=_initiator_email()).order_by(InitiatorNotification.created_at.desc()).limit(200).all()
    return render_template("initiator_notifications.html", notifications=rows)


@app.route("/initiator/notifications/<int:notification_id>/read", methods=["POST"])
def initiator_notification_read(notification_id):
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    item = InitiatorNotification.query.filter_by(id=notification_id, recipient_email=_initiator_email()).first_or_404()
    item.read_at = datetime.utcnow()
    db.session.commit()
    return redirect(url_for("case_detail", case_id=item.case_id))


@app.route("/cases")
def cases():
    if session.get("role") not in ("tax", "admin", "initiator"):
        return redirect(url_for("home"))
    q = request.args.get("q", "").strip()
    status = request.args.get("status", "")
    case_type = request.args.get("type", "")
    submitted_from = request.args.get("from", "").strip()
    submitted_to = request.args.get("to", "").strip()
    overdue_only = request.args.get("overdue", "") == "1"
    query = _initiator_case_query() if session.get("role") == "initiator" else Case.query
    if q:
        query = query.filter(or_(Case.reference.ilike(f"%{q}%"), Case.policy_number.ilike(f"%{q}%"),
                                 Case.customer_name.ilike(f"%{q}%"), Case.tra_reference.ilike(f"%{q}%")))
    if status:
        query = query.filter_by(workflow_status=status)
    if case_type:
        query = query.filter_by(case_type=case_type)
    if submitted_from:
        try: query = query.filter(Case.created_at >= datetime.strptime(submitted_from, "%Y-%m-%d"))
        except ValueError: flash("Invalid start date filter.", "warning")
    if submitted_to:
        try: query = query.filter(Case.created_at < datetime.strptime(submitted_to, "%Y-%m-%d") + timedelta(days=1))
        except ValueError: flash("Invalid end date filter.", "warning")
    if overdue_only:
        try: overdue_days = max(1, int(os.environ.get("CETTP_OVERDUE_DAYS", "5")))
        except (TypeError, ValueError): overdue_days = 5
        query = query.filter(Case.workflow_status.notin_(["Closed", "TRA Approved", "TRA Rejected", "Draft"]), Case.created_at <= datetime.utcnow() - timedelta(days=overdue_days))
    records = query.order_by(Case.created_at.desc()).all()
    return render_template("cases.html", records=records, statuses=STATUSES, q=q, status=status, case_type=case_type, submitted_from=submitted_from, submitted_to=submitted_to, overdue_only=overdue_only)

@app.route("/cases/<int:case_id>/delete", methods=["POST"])
def delete_case(case_id):
    # Destructive actions are restricted to Tax Compliance and require a CSRF-protected POST.
    if not _tax_required(): return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    reference = case.reference
    # Remove linked tracker rows as well, so the deleted action cannot remain as stale tracking.
    CancellationTrack.query.filter_by(case_id=case.id).delete(synchronize_session=False)
    # Audit logs are cascade-deleted with the case.
    db.session.delete(case)
    db.session.commit()
    flash(f"Case {reference} and its linked tracking record(s) were deleted.", "success")
    return redirect(url_for("cases"))

@app.route("/cases/export.xlsx")
def cases_export():
    if session.get("role") not in ("tax", "admin", "initiator"):
        return redirect(url_for("home"))
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    q = request.args.get("q", "").strip(); status = request.args.get("status", ""); case_type = request.args.get("type", "")
    query = _initiator_case_query() if session.get("role") == "initiator" else Case.query
    if q:
        query = query.filter(or_(Case.reference.ilike(f"%{q}%"), Case.policy_number.ilike(f"%{q}%"), Case.customer_name.ilike(f"%{q}%"), Case.tra_reference.ilike(f"%{q}%")))
    if status: query = query.filter_by(workflow_status=status)
    if case_type: query = query.filter_by(case_type=case_type)
    records = query.order_by(Case.created_at.desc()).all()
    wb = Workbook(); ws = wb.active; ws.title = "CETTP Case Register"
    ws.append(["Britam CETTP — Case Register"]); ws.append([])
    headers = ["Case Reference", "Type", "Policy Number", "Customer / Insured", "Customer TIN", "Product", "Branch", "Underwriter", "Reason", "Effective Date", "Original Invoice No.", "Original Invoice Amount (TZS)", "Adjustment Amount (TZS)", "VAT Amount (TZS)", "Credit Note No.", "Replacement Invoice No.", "Adjustment Reference", "TRA Status", "TRA Reference", "Workflow Status", "Initiator", "Tax Owner", "Tax Notes", "Closure Notes", "Created At", "Updated At"]
    ws.append(headers)
    for c in records:
        ws.append([c.reference,c.case_type,c.policy_number,c.customer_name,c.customer_tin,c.product,c.branch,c.underwriter,c.reason,c.effective_date,c.original_invoice_no,float(c.original_invoice_amount or 0),float(c.adjustment_amount or 0),float(c.vat_amount or 0),c.credit_note_no,c.replacement_invoice_no,c.adjustment_reference,c.tra_status,c.tra_reference,c.workflow_status,c.initiator_name,c.tax_owner,c.tax_notes,c.closure_notes,c.created_at,c.updated_at])
    for cell in ws[3]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="123B63"); cell.alignment=Alignment(wrap_text=True,vertical="center")
    ws.freeze_panes="A4"; ws.auto_filter.ref=f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width=max(12,min(36,max(len(str(c.value or "")) for c in col)+2))
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            if cell.column in (10,25,26) and cell.value: cell.number_format="yyyy-mm-dd hh:mm" if cell.column in (25,26) else "yyyy-mm-dd"
            if cell.column in (12,13,14) and cell.value is not None: cell.number_format='#,##0.00;[Red](#,##0.00)'
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name="Britam_CETTP_Case_Register.xlsx")

def _save_case_attachment(case, uploaded_file, category):
    """Validate and save an uploaded file; raises ValueError for user-correctable errors."""
    if not uploaded_file or not uploaded_file.filename:
        return None
    original_name = uploaded_file.filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1].strip()
    safe_name = secure_filename(original_name)
    if not safe_name or "." not in safe_name:
        raise ValueError("Each attachment must have a valid file extension.")
    extension = safe_name.rsplit(".", 1)[1].lower()
    if extension not in ALLOWED_ATTACHMENT_EXTENSIONS:
        raise ValueError(f"File type .{extension} is not allowed. Allowed types: PDF, JPG/PNG, Excel, Word and CSV.")
    content = uploaded_file.read(MAX_ATTACHMENT_BYTES + 1)
    if not content:
        raise ValueError(f"{safe_name} is empty.")
    if len(content) > MAX_ATTACHMENT_BYTES:
        raise ValueError(f"{safe_name} exceeds the 12 MB per-file limit.")
    if category not in dict(ATTACHMENT_CATEGORIES):
        raise ValueError("Select a valid document category.")
    item = CaseAttachment(case_id=case.id, category=category,
        original_filename=original_name[:255], stored_filename=safe_name[:255],
        content_type=(uploaded_file.mimetype or "application/octet-stream")[:120],
        file_size=len(content), file_data=content,
        uploaded_by=(session.get("actor_name") or "Unknown user")[:120])
    db.session.add(item)
    db.session.flush()
    log_action(case, "Supporting document uploaded", f"{dict(ATTACHMENT_CATEGORIES)[category]}: {safe_name} ({len(content)} bytes)")
    return item


@app.errorhandler(413)
def attachment_too_large(_error):
    flash("The upload was too large. Keep the total request below 40 MB and each attachment at or below 12 MB.", "danger")
    return redirect(request.referrer or url_for("cases"))


@app.route("/cases/<int:case_id>/attachments/upload", methods=["POST"])
def upload_case_attachments(case_id):
    if session.get("role") not in ("initiator", "tax", "admin"):
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    _initiator_case_access(case)
    category = request.form.get("category", "")
    files = request.files.getlist("attachments")
    files = [f for f in files if f and f.filename]
    if not files:
        flash("Choose at least one file to upload.", "warning")
        return redirect(url_for("case_detail", case_id=case.id))
    try:
        for uploaded_file in files:
            _save_case_attachment(case, uploaded_file, category)
        db.session.commit()
        flash(f"Successfully uploaded {len(files)} document(s) to {case.reference}.", "success")
    except ValueError as exc:
        db.session.rollback()
        flash(str(exc), "danger")
    except Exception:
        db.session.rollback()
        logger.exception("Attachment upload failed for case %s", case.reference)
        flash("The documents could not be saved. No upload was committed; please try again or contact the administrator.", "danger")
    return redirect(url_for("case_detail", case_id=case.id))


@app.route("/cases/<int:case_id>/attachments/<int:attachment_id>/download")
def download_case_attachment(case_id, attachment_id):
    if session.get("role") not in ("initiator", "tax", "admin"):
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    _initiator_case_access(case)
    attachment = CaseAttachment.query.filter_by(id=attachment_id, case_id=case.id, active=True).first_or_404()
    return send_file(BytesIO(attachment.file_data), mimetype=attachment.content_type,
        as_attachment=True, download_name=attachment.stored_filename, max_age=0)


@app.route("/cases/<int:case_id>/attachments/<int:attachment_id>/delete", methods=["POST"])
def delete_case_attachment(case_id, attachment_id):
    if not _tax_required():
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    attachment = CaseAttachment.query.filter_by(id=attachment_id, case_id=case.id, active=True).first_or_404()
    # Soft-delete so document metadata and the action remain auditable; binary is retained for audit recovery.
    attachment.active = False
    log_action(case, "Supporting document removed from case view", f"{attachment.original_filename} ({dict(ATTACHMENT_CATEGORIES).get(attachment.category, attachment.category)})")
    db.session.commit()
    flash("Document removed from the active case attachment list. Its audit record is retained.", "success")
    return redirect(url_for("case_detail", case_id=case.id))


@app.route("/cases/new", methods=["GET", "POST"])
def new_case():
    if session.get("role") not in ("initiator", "tax", "admin"):
        return redirect(url_for("home"))
    form = CaseForm()
    # Initiators do not submit the Initiator name field. Remove only the
    # DataRequired validator for this role; Tax Compliance must still provide it.
    # WTForms re-processes submitted fields during validate_on_submit(), so merely
    # assigning .data before validation is not sufficient for a missing field.
    if session.get("role") == "initiator":
        # Email-only Initiator sessions supply the name server-side. Keep the
        # field optional during WTForms validation because the UI intentionally
        # does not submit an editable initiator_name control.
        form.initiator_name.validators = [Optional(), Length(max=120)]
    if form.validate_on_submit():
        # The Initiator must attach the cancelled invoice/EFD before a request can be submitted.
        cancelled_invoice_files = [f for f in request.files.getlist("files_cancelled_invoice_efd") if f and f.filename]
        if not cancelled_invoice_files:
            flash("The cancelled invoice / EFD is mandatory. Attach it before submitting the cancellation or endorsement request.", "danger")
            return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES)
        duplicate_source, duplicate_record, related_actions = _find_duplicate_action(
            form.case_type.data, form.policy_number.data.strip(), form.effective_date.data,
            form.original_invoice_no.data.strip() or None, form.adjustment_amount.data or 0)
        if duplicate_source:
            if duplicate_source == "case":
                flash(f"DUPLICATE ALERT: This {form.case_type.data.lower()} for policy {form.policy_number.data.strip()} appears to have already been initiated as {duplicate_record.reference} (workflow: {duplicate_record.workflow_status}; TRA: {duplicate_record.tra_status}). Open the existing case instead of creating another.", "danger")
            else:
                flash(f"DUPLICATE ALERT: This action for policy {form.policy_number.data.strip()} is already recorded in the Premium Register tracker (row #{duplicate_record.id}, TRA status: {duplicate_record.tra_status}). Review the existing tracking record instead of creating a duplicate.", "danger")
            return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES)
        if related_actions:
            refs = ", ".join(str(x[0]) for x in related_actions[:4])
            flash(f"POLICY ALERT: Existing {form.case_type.data.lower()} tracking for this policy was found ({refs}). Confirm this is a separate action before submitting; different dates, documents or amounts can represent legitimate separate endorsements.", "warning")
        case = Case(reference=make_reference(), case_type=form.case_type.data,
                    policy_number=form.policy_number.data.strip(), customer_name=form.customer_name.data.strip(),
                    customer_tin=form.customer_tin.data.strip() or None, product=form.product.data.strip() or None,
                    branch=form.branch.data.strip() or None, underwriter=form.underwriter.data.strip() or None,
                    reason=form.reason.data.strip(), effective_date=form.effective_date.data,
                    original_invoice_no=form.original_invoice_no.data.strip() or None,
                    original_invoice_amount=form.original_invoice_amount.data or 0,
                    adjustment_amount=form.adjustment_amount.data or 0, vat_amount=form.vat_amount.data or 0,
                    initiator_name=((session.get("initiator_email") or session.get("actor_name") or "").strip().lower()
                                    if session.get("role") == "initiator" else (form.initiator_name.data or "").strip()))
        try:
            db.session.add(case)
            db.session.flush()
            log_action(case, "Case initiated", f"{case.case_type} submitted for policy {case.policy_number}")
            for category, _label in ATTACHMENT_CATEGORIES:
                for uploaded_file in request.files.getlist(f"files_{category}"):
                    if uploaded_file and uploaded_file.filename:
                        _save_case_attachment(case, uploaded_file, category)
            # Save the case, attachments, audit log and Tax Compliance alert in
            # one transaction so a successful case cannot be left without its alert.
            db.session.add(InAppNotification(
                case_id=case.id,
                case_reference=case.reference,
                title=f"New {case.case_type} request",
                message=f"{case.initiator_name} submitted a {case.case_type.lower()} for policy {case.policy_number} ({case.customer_name})."
            ))
            db.session.commit()
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
            return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES)
        except Exception:
            db.session.rollback()
            logger.exception("Initiator case submission failed; transaction rolled back")
            flash("Submission failed and nothing was saved. Please contact the administrator with the time of submission so the server error can be checked.", "danger")
            return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES)
        email_sent = send_new_request_notification(case)
        if email_sent:
            flash(f"Request submitted successfully. Reference: {case.reference}. Tax Compliance email notification sent.", "success")
        else:
            flash(f"Request submitted successfully. Reference: {case.reference}. An in-app notification is available to Tax Compliance. Email delivery is not configured and has been logged.", "success")
        return redirect(url_for("case_detail", case_id=case.id))
    if request.method == "POST":
        # Make validation failures visible instead of silently redisplaying the form.
        for field_name, errors in form.errors.items():
            logger.warning("Case submission validation failed for %s: %s", field_name, "; ".join(errors))
        if form.errors:
            flash("The request was not submitted. Please review the highlighted fields and try again. " +
                  " ".join(f"{field}: {', '.join(errors)}" for field, errors in form.errors.items()), "danger")
    return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES)

@app.route("/cases/<int:case_id>/edit", methods=["GET", "POST"])
def edit_case(case_id):
    if session.get("role") not in ("tax", "admin", "initiator"):
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    _initiator_case_access(case)
    role = session.get("role")
    if role == "initiator" and case.workflow_status != "Returned for Clarification":
        flash("You can edit and resubmit a request only after Tax Compliance returns it for clarification.", "warning")
        return redirect(url_for("case_detail", case_id=case.id))
    form = CaseForm(obj=case)
    if role == "initiator":
        form.initiator_name.validators = [Optional(), Length(max=120)]
    if form.validate_on_submit():
        old_values = {name: getattr(case, name) for name in (
            "case_type", "policy_number", "customer_name", "customer_tin", "product", "branch", "underwriter",
            "reason", "effective_date", "original_invoice_no", "original_invoice_amount", "adjustment_amount", "vat_amount")}
        try:
            for name in old_values:
                value = getattr(form, name).data
                if isinstance(value, str):
                    value = value.strip() or None
                setattr(case, name, value)
            if role in ("tax", "admin"):
                case.initiator_name = (form.initiator_name.data or case.initiator_name).strip()
            else:
                case.initiator_name = _initiator_email()
                # A successful initiator resubmission returns the case to the Tax Compliance queue.
                case.workflow_status = "Under Tax Review"
            for category, _label in ATTACHMENT_CATEGORIES:
                for uploaded_file in request.files.getlist(f"files_{category}"):
                    if uploaded_file and uploaded_file.filename:
                        _save_case_attachment(case, uploaded_file, category)
            changed = [name for name, old in old_values.items() if old != getattr(case, name)]
            actor = _initiator_email() if role == "initiator" else (session.get("actor_name") or "Tax Compliance")
            role_label = "Initiator" if role == "initiator" else "Tax Compliance"
            log_action(case, f"{role_label} amended case", "Changed fields: " + (", ".join(changed) if changed else "No core fields changed; documents may have been added"))
            if role == "initiator":
                db.session.add(InAppNotification(case_id=case.id, case_reference=case.reference,
                    title="Resubmitted request", message=f"{case.reference} was amended and resubmitted by {case.initiator_name} for Tax Compliance review."))
            else:
                _notify_initiator(case, f"tax-amendment:{datetime.utcnow().strftime('%Y%m%d%H%M%S%f')}",
                    "Tax Compliance amended your request", f"Tax Compliance updated details on case {case.reference}. Open the case to review the changes.")
            db.session.commit()
            flash("Case details updated successfully." if role in ("tax", "admin") else "Your changes have been saved and the request resubmitted to Tax Compliance.", "success")
            return redirect(url_for("case_detail", case_id=case.id))
        except Exception:
            db.session.rollback()
            logger.exception("Case edit failed for case %s", case.reference)
            flash("The changes could not be saved. Please check the server logs and try again.", "danger")
    elif request.method == "POST" and form.errors:
        flash("Please correct the highlighted fields: " + " ".join(f"{k}: {', '.join(v)}" for k, v in form.errors.items()), "danger")
    return render_template("case_form.html", form=form, attachment_categories=ATTACHMENT_CATEGORIES,
                           is_edit=True, case=case)

@app.route("/cases/<int:case_id>")
def case_detail(case_id):
    if session.get("role") not in ("tax", "admin", "initiator"):
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    _initiator_case_access(case)
    return render_template("case_detail.html", case=case, attachment_categories=ATTACHMENT_CATEGORIES, attachment_category_labels=dict(ATTACHMENT_CATEGORIES))

@app.route("/cases/<int:case_id>/tax-update", methods=["GET", "POST"])
def tax_update(case_id):
    if session.get("role") not in ("tax", "admin"):
        flash("Tax Compliance access is required.", "danger")
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    form = TaxForm(obj=case)
    if form.validate_on_submit():
        old_status = case.workflow_status
        for field in ("workflow_status", "tra_status", "tax_owner", "tra_reference", "credit_note_no",
                      "replacement_invoice_no", "adjustment_reference", "tax_notes", "closure_notes"):
            value = getattr(form, field).data
            setattr(case, field, value.strip() if isinstance(value, str) and value.strip() else None if isinstance(value, str) else value)
        if case.workflow_status == "Closed":
            case.closed_at = datetime.utcnow()
            if not case.closure_notes:
                case.closure_notes = "Closed by Tax Compliance."
        else:
            case.closed_at = None
        log_action(case, "Tax record updated", f"Workflow status: {old_status} → {case.workflow_status}; TRA status: {case.tra_status}")
        if old_status != case.workflow_status:
            _notify_initiator(case, f"status:{case.workflow_status}", "Request status updated", f"Your case {case.reference} status changed from {old_status} to {case.workflow_status}.")
        if form.tax_notes.data and form.tax_notes.data.strip():
            _notify_initiator(case, f"review-note:{datetime.utcnow().strftime('%Y%m%d%H%M%S%f')}", "Tax Compliance added a comment", f"A reviewer added an update to {case.reference}. Please open the case to review the latest comments.")
        if case.workflow_status == "Returned for Clarification":
            _notify_initiator(case, f"returned:{datetime.utcnow().strftime('%Y%m%d%H%M%S')}", "Action required: request returned", f"Case {case.reference} has been returned for clarification. Review the case notes and provide the required information.")
        if case.workflow_status in ("TRA Approved", "TRA Rejected", "Closed"):
            _notify_initiator(case, f"outcome:{case.workflow_status}", f"Request {case.workflow_status}", f"Your case {case.reference} is now marked {case.workflow_status}.")
        db.session.commit()
        flash("Tax tracking record updated.", "success")
        return redirect(url_for("case_detail", case_id=case.id))
    return render_template("tax_update.html", form=form, case=case)

@app.route("/cases/<int:case_id>/history")
def case_history(case_id):
    if session.get("role") not in ("tax", "admin"):
        return redirect(url_for("home"))
    case = Case.query.get_or_404(case_id)
    return render_template("history.html", case=case)


# Tax Tips user-facing routes removed in V3.12.47. Existing tax_library_books
# model/table is intentionally retained to avoid destructive database changes.

RECON_COLUMNS = ["period", "source", "reference", "counterparty", "category", "book_amount", "tra_amount", "notes"]

def _tax_required():
    if session.get("role") not in ("tax", "admin"):
        flash("Tax Compliance access is required.", "danger")
        return False
    return True


def _credit_note_ordinal(day):
    if 10 <= day % 100 <= 20:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
    return f"{day}{suffix}"


def _credit_note_date_long(value, comma=False):
    return f"{_credit_note_ordinal(value.day)} {value.strftime('%B %Y')}" if not comma else f"{_credit_note_ordinal(value.day)} {value.strftime('%B, %Y')}"


def _set_credit_note_paragraph(paragraph, value, clear_highlight=True):
    """Replace paragraph content while retaining the first run's typography/layout."""
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import RGBColor
    runs = paragraph.runs
    if runs:
        runs[0].text = str(value)
        runs[0].font.color.rgb = RGBColor(0, 0, 0)
        if clear_highlight:
            runs[0].font.highlight_color = None
        for run in runs[1:]:
            run.text = ""
            if clear_highlight:
                run.font.highlight_color = None
    else:
        paragraph.add_run(str(value))


def _replace_credit_note_highlighted(paragraph, value, include_prefix=None):
    """Fill the first yellow run and clear any additional yellow split-runs."""
    from docx.enum.text import WD_COLOR_INDEX
    yellow_runs = [r for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW]
    if not yellow_runs:
        return False
    yellow_runs[0].text = str(value)
    yellow_runs[0].font.highlight_color = None
    for run in yellow_runs[1:]:
        run.text = ""
        run.font.highlight_color = None
    return True


def _build_credit_note_docx(data):
    """Fill the retained, user-supplied Britam credit note master without rebuilding its layout."""
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    from docx.enum.section import WD_SECTION
    from pathlib import Path
    template_path = Path(app.root_path) / "templates" / "credit_note_template.docx"
    if not template_path.exists():
        raise RuntimeError("The retained Credit Note master template is missing from the deployment package.")
    doc = Document(str(template_path))
    note_date = data["credit_note_date"]
    date_top = _credit_note_date_long(note_date, comma=True)
    date_bottom = _credit_note_date_long(note_date, comma=False)
    money = lambda amount: f"{Decimal(str(amount)):,.2f}"

    # Customer and policy information. Keep labels and the original document design intact.
    for paragraph in doc.paragraphs:
        text_value = paragraph.text.strip()
        if text_value.startswith("NAME OF INSURED:"):
            for run in paragraph.runs:
                if run.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                    run.text = data["insured_name"]
                    run.font.highlight_color = None
        elif text_value.startswith("Mobile Number:"):
            _set_credit_note_paragraph(paragraph, f"Mobile Number: {data['mobile_number']}")
        elif text_value == "Tanzania":
            country_runs = [r for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW]
            country_run = next((r for r in country_runs if r.text.strip() == "Tanzania"), None)
            if country_run:
                country_run.text = data["country"]
                country_run.font.highlight_color = None
            for run in country_runs:
                if run is not country_run:
                    run.font.highlight_color = None
        elif text_value.startswith("CUSTIN:"):
            _replace_credit_note_highlighted(paragraph, data["customer_tin"])
        elif text_value.startswith("VRN:"):
            # VRN is not yellow-highlighted in the supplied master; fill only when supplied.
            if data.get("vrn"):
                _set_credit_note_paragraph(paragraph, f"VRN: {data['vrn']}")
        elif text_value.startswith("Reference:"):
            if data.get("reference"):
                _set_credit_note_paragraph(paragraph, f"Reference: {data['reference']}")
        elif text_value.startswith("AGENT:"):
            _replace_credit_note_highlighted(paragraph, data["agent"])
        elif text_value.startswith("TYPE OF COVER:"):
            _replace_credit_note_highlighted(paragraph, data["cover_type"])
        elif "Credit" in text_value and "CRD/" in text_value:
            _replace_credit_note_highlighted(paragraph, data["credit_note_no"])
        elif "Exchange Rate" in text_value:
            # Keep the printed label and replace only the numeric value.
            numeric_runs = [r for r in paragraph.runs if re.fullmatch(r"\s*(?:\d+(?:\.\d*)?|\.\d+)\s*", r.text or "")]
            if numeric_runs:
                numeric_runs[0].text = f"{Decimal(str(data['exchange_rate'])):.2f}"
                for run in numeric_runs[1:]: run.text = ""

    # The master uses merged table cells. De-duplicate cells by underlying XML element.
    seen = set()
    cells = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                marker = id(cell._tc)
                if marker not in seen:
                    seen.add(marker)
                    cells.append(cell)

    # Locate and populate the details/cancellation description in the first table.
    if not doc.tables:
        raise RuntimeError("The Credit Note master template does not contain its expected details table.")
    table = doc.tables[0]
    detail_cell = table.rows[0].cells[0]
    detail_paragraphs = detail_cell.paragraphs
    for paragraph in detail_paragraphs:
        if "Premium for" in paragraph.text:
            _replace_credit_note_highlighted(paragraph, f"{data['premium_description']}, Debit Note No {data['debit_note_no']}")
        elif "Cancellation Reason:" in paragraph.text:
            yellow_runs = [r for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW]
            # First yellow run is the fixed label; second is the user-entered reason.
            if len(yellow_runs) >= 2:
                yellow_runs[0].font.highlight_color = None
                yellow_runs[1].text = data["cancellation_reason"]
                yellow_runs[1].font.highlight_color = None
                for run in yellow_runs[2:]:
                    run.text = ""
                    run.font.highlight_color = None
            else:
                _set_credit_note_paragraph(paragraph, f"Cancellation Reason: {data['cancellation_reason']}")

    # The top Total Premium amount is the gross credit value.
    top_amount_cell = table.rows[0].cells[5]
    for paragraph in reversed(top_amount_cell.paragraphs):
        if paragraph.text.strip():
            _set_credit_note_paragraph(paragraph, money(data["gross_amount"]))
            break

    # Populate both summary blocks (the first and second figures are repeated in the source template).
    for row_index in (1, 2):
        for cell_index in (5, 6):
            cell = table.rows[row_index].cells[cell_index]
            values = [data["net_amount"], data["vat_amount"], data["gross_amount"]]
            nonempty = [p for p in cell.paragraphs if p.text.strip()]
            for idx, amount in enumerate(values):
                if idx < len(nonempty):
                    _set_credit_note_paragraph(nonempty[idx], money(amount))

    # Prepared-by name and the repeated issue/approval dates.
    prepared_cell = table.rows[3].cells[0]
    if len(prepared_cell.paragraphs) > 1:
        _replace_credit_note_highlighted(prepared_cell.paragraphs[1], data["prepared_by"])
    for cell_index in (1, 2, 3):
        cell = table.rows[3].cells[cell_index]
        for paragraph in cell.paragraphs:
            if "Date" in paragraph.text:
                yellow = [r for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW]
                if yellow:
                    yellow[0].text = date_top
                    yellow[0].font.highlight_color = None
                    for run in yellow[1:]:
                        run.text = ""
                        run.font.highlight_color = None
    for row_index in (5, 6):
        cell = table.rows[row_index].cells[6]
        for paragraph in cell.paragraphs:
            yellow = [r for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW]
            if yellow:
                yellow[0].text = date_bottom
                yellow[0].font.highlight_color = None
                for run in yellow[1:]:
                    run.text = ""
                    run.font.highlight_color = None

    # The supplied master contains a trailing empty new-page section. Keep its
    # header/layout definition but make it continuous so generated notes remain one page.
    if len(doc.sections) > 1:
        doc.sections[-1].start_type = WD_SECTION.CONTINUOUS

    # Remove any remaining yellow field highlighting from the completed document.
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                run.font.highlight_color = None
    for table_item in doc.tables:
        for row in table_item.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if run.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                            run.font.highlight_color = None
    output = BytesIO()
    doc.save(output)
    return output.getvalue()


@app.route("/tax-credit-notes")
def tax_credit_notes():
    if not _tax_required():
        return redirect(url_for("home"))
    q = request.args.get("q", "").strip()
    query = TaxCreditNote.query
    if q:
        like = f"%{q}%"
        query = query.filter(or_(TaxCreditNote.credit_note_no.ilike(like),
                                 TaxCreditNote.insured_name.ilike(like),
                                 TaxCreditNote.customer_tin.ilike(like),
                                 TaxCreditNote.cancelled_efd_verification_code.ilike(like)))
    records = query.order_by(TaxCreditNote.credit_note_date.desc(), TaxCreditNote.id.desc()).limit(250).all()
    total_count = TaxCreditNote.query.count()
    missing_efd_count = TaxCreditNote.query.filter(or_(TaxCreditNote.cancelled_efd_verification_code.is_(None),
                                                        TaxCreditNote.cancelled_efd_verification_code == "")).count()
    return render_template("tax_credit_notes.html", records=records, q=q,
                           total_count=total_count, missing_efd_count=missing_efd_count)


@app.route("/tax-credit-notes/new", methods=["GET", "POST"])
def tax_credit_note_new():
    if not _tax_required():
        return redirect(url_for("home"))
    if request.method == "POST":
        try:
            credit_note_no = request.form.get("credit_note_no", "").strip()
            insured_name = request.form.get("insured_name", "").strip()
            mobile_number = request.form.get("mobile_number", "").strip()
            country = request.form.get("country", "Tanzania").strip() or "Tanzania"
            customer_tin = request.form.get("customer_tin", "").strip()
            vrn = request.form.get("vrn", "").strip()
            reference = request.form.get("reference", "").strip()
            agent = request.form.get("agent", "").strip()
            cover_type = request.form.get("cover_type", "").strip()
            debit_note_no = request.form.get("debit_note_no", "").strip()
            premium_description = request.form.get("premium_description", "").strip()
            cancellation_reason = request.form.get("cancellation_reason", "").strip()
            prepared_by = request.form.get("prepared_by", "").strip() or _tax_actor_name()
            cancelled_efd_code = request.form.get("cancelled_efd_verification_code", "").strip()
            note_date = date.fromisoformat(request.form.get("credit_note_date", ""))
            net_input = _amount(request.form.get("net_amount", ""))
            vat_input = _amount(request.form.get("vat_amount", "0"))
            exchange_rate = _amount(request.form.get("exchange_rate", "0"))
            if not credit_note_no or not insured_name or not mobile_number or not customer_tin or not agent or not cover_type or not debit_note_no or not premium_description or not cancellation_reason or not prepared_by:
                raise ValueError("Complete all required credit note fields before generating the document.")
            field_limits = {
                "Country": (country, 100), "VRN": (vrn, 40), "Reference": (reference, 120),
                "Agent": (agent, 160), "Type of Cover": (cover_type, 120),
                "Debit Note Number": (debit_note_no, 100), "Premium Description": (premium_description, 500),
                "Prepared By": (prepared_by, 120), "Cancelled EFD Verification Code": (cancelled_efd_code, 180),
            }
            if len(credit_note_no) > 100 or len(insured_name) > 200 or len(mobile_number) > 60 or len(customer_tin) > 40:
                raise ValueError("One or more fields exceed the permitted length.")
            too_long = [label for label, (value, limit) in field_limits.items() if len(value) > limit]
            if too_long:
                raise ValueError("The following field(s) exceed the permitted length: " + ", ".join(too_long))
            if net_input <= 0 or vat_input < 0 or exchange_rate < 0:
                raise ValueError("Enter a positive net amount and non-negative VAT and exchange rate. Enter amounts as positive figures; CETTP prints them as negative credit values.")
            if net_input == 0 and vat_input == 0:
                raise ValueError("The credit note amount cannot be zero.")
            if TaxCreditNote.query.filter_by(credit_note_no=credit_note_no).first():
                raise ValueError("This Credit Note Number has already been processed. Use a unique credit note number.")
            net_amount = -abs(net_input).quantize(Decimal("0.01"))
            vat_amount = -abs(vat_input).quantize(Decimal("0.01"))
            gross_amount = (net_amount + vat_amount).quantize(Decimal("0.01"))
            data = {
                "credit_note_no": credit_note_no, "insured_name": insured_name,
                "mobile_number": mobile_number, "country": country, "customer_tin": customer_tin,
                "vrn": vrn, "reference": reference, "agent": agent, "cover_type": cover_type,
                "debit_note_no": debit_note_no, "premium_description": premium_description,
                "cancellation_reason": cancellation_reason, "net_amount": net_amount,
                "vat_amount": vat_amount, "gross_amount": gross_amount,
                "exchange_rate": exchange_rate, "prepared_by": prepared_by,
                "credit_note_date": note_date,
            }
            document_data = _build_credit_note_docx(data)
            filename_base = re.sub(r"[^A-Za-z0-9._-]+", "_", credit_note_no).strip("._-") or "Credit_Note"
            filename = f"Britam_Credit_Note_{filename_base}.docx"
            item = TaxCreditNote(
                credit_note_no=credit_note_no, insured_name=insured_name, mobile_number=mobile_number,
                country=country, customer_tin=customer_tin, vrn=vrn or None, reference=reference or None,
                agent=agent, cover_type=cover_type, debit_note_no=debit_note_no,
                premium_description=premium_description, cancellation_reason=cancellation_reason,
                net_amount=net_amount, vat_amount=vat_amount, gross_amount=gross_amount,
                exchange_rate=exchange_rate, prepared_by=prepared_by, credit_note_date=note_date,
                cancelled_efd_verification_code=cancelled_efd_code or None,
                efd_code_updated_by=_tax_actor_name() if cancelled_efd_code else None,
                efd_code_updated_at=datetime.utcnow() if cancelled_efd_code else None,
                document_filename=filename, document_data=document_data,
                created_by=_tax_actor_name(), status="Processed")
            db.session.add(item)
            db.session.flush()
            db.session.add(TaxCreditNoteAudit(credit_note_id=item.id, actor=_tax_actor_name(),
                action="Credit note generated", details=f"Generated {credit_note_no}; gross credit {gross_amount:,.2f}; cancelled EFD verification code {'captured' if cancelled_efd_code else 'pending'}"))
            db.session.commit()
            flash(f"Credit Note {credit_note_no} generated and retained in the Credit Note Register.", "success")
            return redirect(url_for("tax_credit_note_download", credit_note_id=item.id))
        except (ValueError, InvalidOperation) as exc:
            db.session.rollback()
            flash(str(exc), "danger")
        except Exception:
            db.session.rollback()
            logger.exception("Credit note generation failed")
            flash("The credit note could not be generated. No record was saved; check the template and entered information.", "danger")
    return render_template("tax_credit_note_form.html", today=date.today().isoformat(), actor=_tax_actor_name(),
                           form_data=(request.form if request.method == "POST" else {}))


@app.route("/tax-credit-notes/<int:credit_note_id>/download")
def tax_credit_note_download(credit_note_id):
    if not _tax_required():
        return redirect(url_for("home"))
    item = TaxCreditNote.query.get_or_404(credit_note_id)
    return send_file(BytesIO(item.document_data), mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                     as_attachment=True, download_name=item.document_filename or f"Credit_Note_{item.id}.docx")


@app.route("/tax-credit-notes/<int:credit_note_id>/efd-verification", methods=["POST"])
def tax_credit_note_save_efd_code(credit_note_id):
    if not _tax_required():
        return redirect(url_for("home"))
    item = TaxCreditNote.query.get_or_404(credit_note_id)
    code = request.form.get("cancelled_efd_verification_code", "").strip()
    if len(code) > 180:
        flash("The EFD verification code is too long.", "danger")
        return redirect(url_for("tax_credit_notes", q=item.credit_note_no))
    old_code = item.cancelled_efd_verification_code or ""
    item.cancelled_efd_verification_code = code or None
    item.efd_code_updated_by = _tax_actor_name() if code else None
    item.efd_code_updated_at = datetime.utcnow() if code else None
    db.session.add(TaxCreditNoteAudit(credit_note_id=item.id, actor=_tax_actor_name(),
        action="Cancelled EFD verification code updated",
        details=f"EFD verification code changed from {'[recorded]' if old_code else '[blank]'} to {'[recorded]' if code else '[blank]'}"))
    db.session.commit()
    flash("Cancelled EFD verification code saved against the credit note record.", "success")
    return redirect(url_for("tax_credit_notes", q=item.credit_note_no))

def _amount(value):
    raw = str(value or "0").replace(",", "").strip()
    try:
        return Decimal(raw or "0")
    except (InvalidOperation, ValueError):
        raise ValueError(f"Invalid amount: {value}")

@app.route("/reconciliation")
def reconciliation_home():
    if not _tax_required():
        return redirect(url_for("home"))
    kind = request.args.get("type", "VAT").upper()
    if kind not in ("VAT", "WHT"):
        kind = "VAT"
    period = request.args.get("period", "").strip()
    query = ReconciliationItem.query.filter_by(tax_type=kind)
    if period:
        query = query.filter_by(period=period)
    items = query.order_by(ReconciliationItem.created_at.desc()).limit(1000).all()
    total_book = sum((Decimal(str(x.book_amount or 0)) for x in items), Decimal("0"))
    total_tra = sum((Decimal(str(x.tra_amount or 0)) for x in items), Decimal("0"))
    total_variance = total_book-total_tra
    return render_template("reconciliation.html", items=items, kind=kind, period=period,
                           total_book=total_book, total_tra=total_tra, total_variance=total_variance)

@app.route("/reconciliation/upload", methods=["POST"])
def reconciliation_upload():
    if not _tax_required():
        return redirect(url_for("home"))
    kind = request.form.get("tax_type", "VAT").upper()
    if kind not in ("VAT", "WHT"):
        flash("Select VAT or WHT reconciliation.", "danger")
        return redirect(url_for("reconciliation_home"))
    file = request.files.get("file")
    if not file or not file.filename:
        flash("Choose a CSV or Excel file to upload.", "warning")
        return redirect(url_for("reconciliation_home", type=kind))
    name = secure_filename(file.filename).lower()
    try:
        if name.endswith(".csv"):
            content = file.stream.read().decode("utf-8-sig")
            rows = list(csv.DictReader(io.StringIO(content)))
        elif name.endswith((".xlsx", ".xlsm")):
            from openpyxl import load_workbook
            wb = load_workbook(file, read_only=True, data_only=True)
            ws = wb.active
            vals = ws.iter_rows(values_only=True)
            headers = [str(v or "").strip().lower() for v in next(vals, [])]
            rows = [dict(zip(headers, row)) for row in vals]
        else:
            raise ValueError("File must be .csv or .xlsx")
        cleaned = []
        for index, row in enumerate(rows, start=2):
            row = {str(k or "").strip().lower(): v for k, v in row.items()}
            if not any(v not in (None, "") for v in row.values()):
                continue
            missing = [c for c in ("period", "source", "book_amount", "tra_amount") if c not in row]
            if missing:
                raise ValueError("Missing required column(s): " + ", ".join(missing) + ". Use the provided template.")
            period = str(row.get("period") or "").strip()
            source = str(row.get("source") or "").strip()
            if not period or not source:
                raise ValueError(f"Row {index}: period and source are required.")
            cleaned.append(ReconciliationItem(tax_type=kind, period=period, source=source[:80],
                reference=str(row.get("reference") or "").strip()[:120] or None,
                counterparty=str(row.get("counterparty") or "").strip()[:180] or None,
                category=str(row.get("category") or "").strip()[:120] or None,
                book_amount=_amount(row.get("book_amount")), tra_amount=_amount(row.get("tra_amount")),
                notes=str(row.get("notes") or "").strip() or None, uploaded_by=session.get("actor_name", "Tax Compliance")))
        if not cleaned:
            raise ValueError("The file contains no data rows.")
        db.session.add_all(cleaned)
        db.session.commit()
        flash(f"Imported {len(cleaned)} {kind} reconciliation row(s). Variances are calculated automatically.", "success")
    except Exception as exc:
        db.session.rollback()
        flash(f"Upload failed: {exc}", "danger")
    return redirect(url_for("reconciliation_home", type=kind))

@app.route("/reconciliation/template/<kind>")
def reconciliation_template(kind):
    if not _tax_required():
        return redirect(url_for("home"))
    kind = kind.upper()
    if kind not in ("VAT", "WHT"):
        return redirect(url_for("reconciliation_home"))
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(RECON_COLUMNS)
    if kind == "VAT":
        writer.writerow(["2026-09", "Premiums-General", "INV-0001", "Example Customer", "Premiums", "100000", "100000", "Replace sample row with your data"])
    else:
        writer.writerow(["2026-09", "Agents Commission", "AG-0001", "Example Agent", "Commission WHT", "15000", "15000", "Replace sample row with your data"])
    data = io.BytesIO(output.getvalue().encode("utf-8-sig")); data.seek(0)
    return send_file(data, mimetype="text/csv", as_attachment=True, download_name=f"{kind.lower()}_reconciliation_template.csv")

@app.route("/reconciliation/<int:item_id>/delete", methods=["POST"])
def reconciliation_delete(item_id):
    if not _tax_required():
        return redirect(url_for("home"))
    item = ReconciliationItem.query.get_or_404(item_id)
    kind = item.tax_type
    db.session.delete(item); db.session.commit()
    flash("Reconciliation row deleted.", "success")
    return redirect(url_for("reconciliation_home", type=kind))

# Transaction-level VAT reconciliation workspace (separate from the VAT control-account ledger).
VAT_RECON_SOURCES = {
    "AIMS_PREMIUM": "AIMS Premium Register",
    "AIMS_COMMISSION": "AIMS Commission Register",
    "EFDMS": "EFDMS Fiscal Transactions",
    "GL_OUTPUT": "General Ledger – Output VAT / Sales",
    "GL_INPUT": "General Ledger – Input VAT",
    "VAT_RETURN": "TRA VAT Return Summary",
}
VAT_RECON_HEADERS = ["period", "reference", "transaction_date", "counterparty", "tin", "category", "vat_rate", "taxable_value", "vat_amount", "gross_amount", "description"]


def _vat_recon_decimal(value, field, row_number):
    if value in (None, ""):
        return Decimal("0.00")
    try:
        return Decimal(str(value).replace(",", "").strip()).quantize(Decimal("0.01"))
    except Exception:
        raise ValueError(f"Row {row_number}: invalid {field} value '{value}'.")


def _vat_recon_date(value):
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
        try: return datetime.strptime(raw[:10], fmt).date()
        except ValueError: pass
    raise ValueError(f"Invalid transaction_date '{value}'. Use YYYY-MM-DD or DD/MM/YYYY.")


def _vat_recon_norm(value):
    return "".join(ch for ch in str(value or "").upper().strip() if ch.isalnum())


def _vat_recon_analysis(period, batches):
    txns = VATReconTransaction.query.filter_by(period=period).order_by(VATReconTransaction.id.asc()).all()
    grouped = {}
    for t in txns:
        key = _vat_recon_norm(t.reference)
        if not key:
            continue
        grouped.setdefault(key, {}).setdefault(t.source, []).append(t)
    exceptions = []
    matched = 0
    for key, sources in grouped.items():
        aims = sources.get("AIMS_PREMIUM", []) + sources.get("AIMS_COMMISSION", [])
        efd = sources.get("EFDMS", [])
        if aims and efd:
            av = sum((Decimal(str(x.taxable_value or 0)) for x in aims), Decimal("0"))
            ev = sum((Decimal(str(x.taxable_value or 0)) for x in efd), Decimal("0"))
            at = sum((Decimal(str(x.vat_amount or 0)) for x in aims), Decimal("0"))
            et = sum((Decimal(str(x.vat_amount or 0)) for x in efd), Decimal("0"))
            if abs(av-ev) > Decimal("1.00") or abs(at-et) > Decimal("1.00"):
                exceptions.append({"reference": aims[0].reference or efd[0].reference, "type": "Value variance", "aims_value": av, "efd_value": ev, "aims_vat": at, "efd_vat": et, "category": aims[0].category or efd[0].category, "counterparty": aims[0].counterparty or efd[0].counterparty})
            else:
                matched += 1
        elif aims:
            exceptions.append({"reference": aims[0].reference, "type": "Missing EFDMS record", "aims_value": sum((Decimal(str(x.taxable_value or 0)) for x in aims), Decimal("0")), "efd_value": Decimal("0"), "aims_vat": sum((Decimal(str(x.vat_amount or 0)) for x in aims), Decimal("0")), "efd_vat": Decimal("0"), "category": aims[0].category, "counterparty": aims[0].counterparty})
        elif efd:
            exceptions.append({"reference": efd[0].reference, "type": "Missing AIMS record", "aims_value": Decimal("0"), "efd_value": sum((Decimal(str(x.taxable_value or 0)) for x in efd), Decimal("0")), "aims_vat": Decimal("0"), "efd_vat": sum((Decimal(str(x.vat_amount or 0)) for x in efd), Decimal("0")), "category": efd[0].category, "counterparty": efd[0].counterparty})
    # Arithmetic validation is only performed where the source explicitly supplies a VAT rate.
    for t in txns:
        if t.vat_rate is not None:
            expected = (Decimal(str(t.taxable_value or 0)) * Decimal(str(t.vat_rate)) / Decimal("100")).quantize(Decimal("0.01"))
            actual = Decimal(str(t.vat_amount or 0))
            if abs(expected - actual) > Decimal("1.00"):
                exceptions.append({"reference": t.reference, "type": "VAT arithmetic variance", "aims_value": Decimal(str(t.taxable_value or 0)) if t.source.startswith("AIMS") else Decimal("0"), "efd_value": Decimal(str(t.taxable_value or 0)) if t.source == "EFDMS" else Decimal("0"), "aims_vat": actual if t.source.startswith("AIMS") else Decimal("0"), "efd_vat": actual if t.source == "EFDMS" else Decimal("0"), "category": t.category, "counterparty": t.counterparty})
    totals = {}
    for source, label in VAT_RECON_SOURCES.items():
        rows = [x for x in txns if x.source == source]
        totals[source] = {"label": label, "count": len(rows), "taxable": sum((Decimal(str(x.taxable_value or 0)) for x in rows), Decimal("0")), "vat": sum((Decimal(str(x.vat_amount or 0)) for x in rows), Decimal("0")), "gross": sum((Decimal(str(x.gross_amount or 0)) for x in rows), Decimal("0"))}
    return txns, totals, exceptions, matched



def _efd_code(value):
    """Normalize a source verification code without changing its content."""
    return re.sub(r"\s+", "", str(value or "").strip()).upper()


def _efd_match_code(value):
    """AIMS appends _HHMMSS to TaxEfdCode; TRA stores only the base code."""
    code = _efd_code(value)
    return code.split("_", 1)[0] if code else ""


def _efd_money(value):
    """Convert Excel/CSV monetary values to Decimal without inventing zeroes."""
    if value in (None, ""):
        return None
    if isinstance(value, Decimal):
        return value.quantize(Decimal("0.01"))
    cleaned = str(value).strip().replace(",", "")
    cleaned = re.sub(r"[^0-9.\-]", "", cleaned)
    try:
        return Decimal(cleaned).quantize(Decimal("0.01")) if cleaned not in ("", ".", "-", "-.") else None
    except InvalidOperation:
        return None



def _efd_period_mismatch(row, period):
    value = (row.transaction_date or "").strip()
    if not value:
        return False
    parsed = None
    for candidate in (value[:10], value.split(" ")[0]):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
            try:
                parsed = datetime.strptime(candidate, fmt).date()
                break
            except (TypeError, ValueError):
                pass
        if parsed:
            break
    return bool(parsed and parsed.strftime("%Y-%m") != period)


def _efd_amount_decimal(value):
    if value in (None, ""):
        return None
    cleaned = re.sub(r"[^0-9.\\-]", "", str(value).replace(",", ""))
    try:
        return Decimal(cleaned) if cleaned not in ("", ".", "-", "-.") else None
    except InvalidOperation:
        return None

def _efd_normalize_header(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def _efd_header_map(values, source):
    """Map normalized header names to zero-based column indexes."""
    normalized = {}
    for idx, value in enumerate(values):
        key = _efd_normalize_header(value)
        if key and key not in normalized:
            normalized[key] = idx
    required = "taxefdcode" if source == "AIMS" else "rctvnum"
    if required not in normalized:
        raise ValueError(
            f"Could not identify the {source} verification-code column. "
            f"{'AIMS requires TaxEfdCode' if source == 'AIMS' else 'TRA requires RCTVNUM'}."
        )
    return normalized


def _efd_col(headers, *names):
    for name in names:
        key = _efd_normalize_header(name)
        if key in headers:
            return headers[key]
    return None


def _efd_parse_value(values, index):
    return values[index] if index is not None and index < len(values) else None


def _parse_efd_upload(content, filename, source):
    """Stream an AIMS/TRA worksheet once; do not index worksheets by row.

    OpenPyXL's read-only iterator avoids materialising cell objects for every
    row. reset_dimensions() also prevents inflated worksheet dimension
    metadata (often caused by formatting) from forcing a huge rectangular scan.
    """
    source = (source or "").upper().strip()
    if source not in ("AIMS", "TRA"):
        raise ValueError("Unsupported EFD report source.")
    filename = (filename or "").lower()
    workbook = None
    stream = None
    try:
        if filename.endswith(".csv"):
            stream = io.StringIO(content.decode("utf-8-sig"))
            row_iter = iter(csv.reader(stream))
        elif filename.endswith((".xlsx", ".xlsm")):
            workbook = load_workbook(
                BytesIO(content), read_only=True, data_only=True,
                keep_links=False
            )
            if not workbook.sheetnames:
                raise ValueError("The workbook contains no worksheets.")
            ws = workbook[workbook.sheetnames[0]]
            try:
                ws.reset_dimensions()
            except Exception:
                pass
            row_iter = ws.iter_rows(values_only=True, max_col=64)
        else:
            raise ValueError("Unsupported file type. Upload XLSX, XLSM or CSV.")

        header_row = None
        headers = None
        for row_no, values in enumerate(row_iter, start=1):
            if row_no > 30:
                break
            if not values or not any(v not in (None, "") for v in values):
                continue
            try:
                headers = _efd_header_map(values, source)
                header_row = row_no
                break
            except ValueError:
                continue
        if headers is None:
            raise ValueError(
                f"Could not find a valid {source} header row in the first 30 rows."
            )

        code_col = _efd_col(headers, "TaxEfdCode" if source == "AIMS" else "RCTVNUM")
        policy_col = _efd_col(headers, "PolicyNo", "Policy Number", "PolicyNo.", "Policy")
        status_col = _efd_col(headers, "PolicyStatus", "Policy Status", "Status")
        txn_col = _efd_col(headers, "TXNType", "Transaction Type", "Type", "Receipt Type")
        date_col = _efd_col(headers, "Date", "Transaction Date", "Receipt Date", "RctDate")
        name_col = _efd_col(headers, "ClientName", "Customer Name", "Name", "Taxpayer Name")
        tin_col = _efd_col(headers, "ClientTIN", "Customer TIN", "TIN")
        channel_col = _efd_col(headers, "TXNChannelName", "Transaction Channel", "Channel")
        # Prefer explicit headers; fall back to the agreed source report columns:
        # AIMS AW = premium exclusive of VAT, AY = VAT; TRA H = VAT-exclusive,
        # J = VAT. The original source layouts are retained in raw_data.
        if source == "AIMS":
            premium_col = _efd_col(headers, "Premium Exclusive of VAT", "Premium Ex VAT", "Taxable Premium")
            vat_col = _efd_col(headers, "VAT Amount", "VAT", "VATAmount")
            if premium_col is None: premium_col = 48  # Excel AW
            if vat_col is None: vat_col = 50          # Excel AY
        else:
            premium_col = _efd_col(headers, "Amount Exclusive of VAT", "VAT Exclusive Amount", "Taxable Amount", "Amount")
            vat_col = _efd_col(headers, "VAT Amount", "VAT", "VATAmount")
            if premium_col is None: premium_col = 7   # Excel H
            if vat_col is None: vat_col = 9           # Excel J
        amount_col = premium_col
        receipt_time_col = _efd_col(headers, "Receipt Time", "RctTime", "Time")
        z_number_col = _efd_col(headers, "Z#", "Z Number", "ZNumber")
        # Keep only reconciliation-relevant values in raw_data, rather than
        # serialising every unrelated source column for every transaction.
        selected = {
            "verification_code": code_col, "policy_number": policy_col,
            "policy_status": status_col, "transaction_type": txn_col,
            "transaction_date": date_col, "customer_name": name_col,
            "customer_tin": tin_col, "channel_name": channel_col,
            "amount": amount_col, "premium_ex_vat": premium_col,
            "vat_amount": vat_col, "receipt_time": receipt_time_col,
            "z_number": z_number_col,
        }
        parsed = []
        for row_no, values in enumerate(row_iter, start=header_row + 1):
            if not values or not any(v not in (None, "") for v in values):
                continue
            code = _efd_code(_efd_parse_value(values, code_col))
            policy = str(_efd_parse_value(values, policy_col) or "").strip() if policy_col is not None else ""
            status = str(_efd_parse_value(values, status_col) or "").strip() if status_col is not None else ""
            txn = str(_efd_parse_value(values, txn_col) or "").strip() if txn_col is not None else ""
            # Keep legitimate rows even when code/policy/type are blank; an
            # otherwise populated row is a compliance exception, not junk.
            if not any(_efd_parse_value(values, idx) not in (None, "") for idx in selected.values() if idx is not None):
                continue
            record = {
                "row_number": row_no,
                "verification_code": code or None,
                "policy_number": policy or None,
                "policy_status": status or None,
                "transaction_type": txn or None,
                "transaction_date": str(_efd_parse_value(values, date_col) or "")[:40] if date_col is not None else None,
                "customer_name": str(_efd_parse_value(values, name_col) or "")[:255] if name_col is not None else None,
                "customer_tin": str(_efd_parse_value(values, tin_col) or "")[:60] if tin_col is not None else None,
                "channel_name": str(_efd_parse_value(values, channel_col) or "")[:120] if channel_col is not None else None,
                "amount": str(_efd_parse_value(values, amount_col) if _efd_parse_value(values, amount_col) is not None else "")[:60] if amount_col is not None else None,
                "premium_ex_vat": _efd_money(_efd_parse_value(values, premium_col)),
                "vat_amount": _efd_money(_efd_parse_value(values, vat_col)),
            }
            record["raw_data"] = json.dumps({
                key: (str(_efd_parse_value(values, idx)) if _efd_parse_value(values, idx) is not None else None)
                for key, idx in selected.items() if idx is not None
            }, ensure_ascii=False)
            parsed.append(record)
        return parsed
    except (UnicodeDecodeError, csv.Error) as exc:
        raise ValueError("The CSV file is not valid UTF-8 CSV data.") from exc
    except Exception as exc:
        # Keep user-facing errors useful without leaking internals or secrets.
        if isinstance(exc, ValueError):
            raise
        logger.exception("Unable to read EFD workbook %s", filename)
        raise ValueError(
            "The workbook is corrupt, password-protected, or not a supported Excel file."
        ) from exc
    finally:
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass
        if stream is not None:
            stream.close()


@app.route("/efd-compliance", methods=["GET"])
def efd_compliance_home():
    if not _tax_required():
        return redirect(url_for("home"))
    periods = [b.period for b in EFDReconBatch.query.order_by(EFDReconBatch.period.desc()).all()]
    period = request.args.get("period", "").strip()
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
        period = periods[0] if periods else datetime.utcnow().strftime("%Y-%m")
    batch_history = EFDReconBatch.query.filter_by(period=period).order_by(EFDReconBatch.imported_at.desc()).all()
    batches = {b.source: b for b in batch_history if b.is_current}
    aims_rows = batches.get("AIMS").rows if batches.get("AIMS") else []
    tra_rows = batches.get("TRA").rows if batches.get("TRA") else []
    aims_codes = {}
    tra_codes = {}
    for row in aims_rows:
        if row.verification_code:
            aims_codes.setdefault(_efd_match_code(row.verification_code), []).append(row)
    for row in tra_rows:
        if row.verification_code:
            tra_codes.setdefault(_efd_match_code(row.verification_code), []).append(row)
    matched = sorted(set(aims_codes) & set(tra_codes))
    amount_discrepancies = []
    financial_missing = []
    matched_records = []
    financial_tolerance = Decimal("0.01")
    for code in matched:
        # Never pair duplicate codes automatically: the match is ambiguous.
        if len(aims_codes[code]) != 1 or len(tra_codes[code]) != 1:
            continue
        aims_row, tra_row = aims_codes[code][0], tra_codes[code][0]
        ap = _efd_money(aims_row.premium_ex_vat)
        tp = _efd_money(tra_row.premium_ex_vat)
        av = _efd_money(aims_row.vat_amount)
        tv = _efd_money(tra_row.vat_amount)
        premium_diff = (ap - tp) if ap is not None and tp is not None else None
        vat_diff = (av - tv) if av is not None and tv is not None else None
        premium_status = "Not Available" if premium_diff is None else ("Match" if abs(premium_diff) <= financial_tolerance else "Variance")
        vat_status = "Not Available" if vat_diff is None else ("Match" if abs(vat_diff) <= financial_tolerance else "Variance")
        financial_status = "Variance" if "Variance" in (premium_status, vat_status) else ("Not Available" if "Not Available" in (premium_status, vat_status) else "Match")
        record = {"code": code, "aims": aims_row, "tra": tra_row,
                  "aims_premium": ap, "tra_premium": tp, "premium_difference": premium_diff,
                  "aims_vat": av, "tra_vat": tv, "vat_difference": vat_diff,
                  "premium_status": premium_status, "vat_status": vat_status,
                  "financial_status": financial_status}
        matched_records.append(record)
        if financial_status == "Variance":
            amount_discrepancies.append(record)
        elif financial_status == "Not Available":
            financial_missing.append(record)
    period_discrepancies = [
        ("AIMS", r) for r in aims_rows if _efd_period_mismatch(r, period)
    ] + [
        ("TRA", r) for r in tra_rows if _efd_period_mismatch(r, period)
    ]
    missing_tra = [r for code, rows in aims_codes.items() if code not in tra_codes for r in rows]
    missing_aims = [r for code, rows in tra_codes.items() if code not in aims_codes for r in rows]
    duplicate_aims = [(code, rows) for code, rows in aims_codes.items() if len(rows) > 1]
    duplicate_tra = [(code, rows) for code, rows in tra_codes.items() if len(rows) > 1]
    cancelled = [r for r in aims_rows if (r.policy_status or "").upper() == "CANCELLED" or "CANCELLATION" in (r.transaction_type or "").upper()]
    cancelled_codes_missing = [r for r in cancelled if r.verification_code and _efd_match_code(r.verification_code) not in tra_codes]
    cancelled_still_in_tra = [r for r in cancelled if r.verification_code and _efd_match_code(r.verification_code) in tra_codes]
    no_code = [r for r in aims_rows if not r.verification_code]
    bankassurance_no_code = [r for r in no_code if "BANK" in (r.channel_name or "").upper()]
    if not batches.get("AIMS") or not batches.get("TRA"):
        monthly_status = "Awaiting Upload"
    elif (missing_tra or missing_aims or no_code or duplicate_aims or duplicate_tra
          or cancelled or bankassurance_no_code or amount_discrepancies or financial_missing or period_discrepancies):
        monthly_status = "Exceptions Identified"
    else:
        monthly_status = "Reconciled"
    financial_totals = {
        "aims_premium": sum((_efd_money(r.premium_ex_vat) or Decimal("0") for r in aims_rows), Decimal("0")),
        "aims_vat": sum((_efd_money(r.vat_amount) or Decimal("0") for r in aims_rows), Decimal("0")),
        "tra_premium": sum((_efd_money(r.premium_ex_vat) or Decimal("0") for r in tra_rows), Decimal("0")),
        "tra_vat": sum((_efd_money(r.vat_amount) or Decimal("0") for r in tra_rows), Decimal("0")),
    }
    financial_totals["premium_difference"] = financial_totals["aims_premium"] - financial_totals["tra_premium"]
    financial_totals["vat_difference"] = financial_totals["aims_vat"] - financial_totals["tra_vat"]

    # Independent pagination per reconciliation category. Summary counts above
    # are calculated from the complete period before search or pagination.
    search_query = request.args.get("q", "").strip().lower()
    try:
        page_size = int(request.args.get("page_size", "10"))
    except (TypeError, ValueError):
        page_size = 10
    if page_size not in (10, 25, 50):
        page_size = 10

    def item_search_text(item):
        if isinstance(item, dict):
            values = [item.get("code", "")]
            for key in ("aims", "tra"):
                row = item.get(key)
                if row is not None:
                    values.extend([getattr(row, field, "") or "" for field in (
                        "verification_code", "policy_number", "customer_name",
                        "transaction_type", "transaction_date", "policy_status", "channel_name")])
            return " ".join(map(str, values)).lower()
        if isinstance(item, (tuple, list)):
            return " ".join(item_search_text(value) for value in item).lower()
        if isinstance(item, (str, int, float, Decimal)):
            return str(item).lower()
        return " ".join(str(getattr(item, field, "") or "") for field in (
            "verification_code", "policy_number", "customer_name", "transaction_type",
            "transaction_date", "policy_status", "channel_name")).lower()

    category_values = {
        "matched_records": matched_records, "missing_tra": missing_tra,
        "missing_aims": missing_aims, "duplicate_aims": duplicate_aims,
        "duplicate_tra": duplicate_tra, "cancelled": cancelled,
        "cancelled_codes_missing": cancelled_codes_missing,
        "cancelled_still_in_tra": cancelled_still_in_tra, "no_code": no_code,
        "bankassurance_no_code": bankassurance_no_code,
        "amount_discrepancies": amount_discrepancies,
        "financial_missing": financial_missing,
        "period_discrepancies": period_discrepancies,
    }
    category_counts = {key: len(values) for key, values in category_values.items()}
    page_info = {}
    page_args = request.args.to_dict(flat=True)
    page_args.update({"period": period, "page_size": str(page_size)})
    for key, values in category_values.items():
        filtered = [item for item in values if not search_query or search_query in item_search_text(item)]
        try:
            page_number = max(1, int(request.args.get("page_" + key, "1")))
        except (TypeError, ValueError):
            page_number = 1
        total = len(filtered)
        pages = max(1, (total + page_size - 1) // page_size)
        page_number = min(page_number, pages)
        start = (page_number - 1) * page_size
        page_args[f"page_{key}"] = str(max(1, page_number - 1))
        previous_url = url_for("efd_compliance_home", **page_args) if page_number > 1 else None
        page_args[f"page_{key}"] = str(min(pages, page_number + 1))
        next_url = url_for("efd_compliance_home", **page_args) if page_number < pages else None
        page_args[f"page_{key}"] = str(page_number)
        page_info[key] = {"page": page_number, "pages": pages, "total": total,
                          "start": start + 1 if total else 0,
                          "end": min(start + page_size, total),
                          "previous_url": previous_url, "next_url": next_url}
        category_values[key] = filtered[start:start + page_size]

    return render_template("efd_compliance.html", periods=sorted(set(periods), reverse=True),
        period=period, batches=batches, batch_history=batch_history, monthly_status=monthly_status, bankassurance_no_code=category_values["bankassurance_no_code"],
        matched_records=category_values["matched_records"], financial_missing=category_values["financial_missing"], financial_totals=financial_totals,
        page_info=page_info, category_counts=category_counts, search_query=search_query, page_size=page_size,
        aims_count=len(aims_rows), tra_count=len(tra_rows),
        matched_count=sum(1 for code in matched if len(aims_codes[code]) == 1 and len(tra_codes[code]) == 1), missing_tra=category_values["missing_tra"], missing_aims=category_values["missing_aims"],
        duplicate_aims=category_values["duplicate_aims"], duplicate_tra=category_values["duplicate_tra"], cancelled=category_values["cancelled"],
        cancelled_codes_missing=category_values["cancelled_codes_missing"], cancelled_still_in_tra=category_values["cancelled_still_in_tra"],
        no_code=category_values["no_code"], amount_discrepancies=category_values["amount_discrepancies"],
        period_discrepancies=period_discrepancies)


@app.route("/efd-compliance/upload", methods=["POST"])
def efd_compliance_upload():
    if not _tax_required():
        return redirect(url_for("home"))
    period = request.form.get("period", "").strip()
    source = request.form.get("source", "").upper().strip()
    upload = request.files.get("file")
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period) or source not in ("AIMS", "TRA"):
        flash("Select a valid reporting month and source.", "danger")
        return redirect(url_for("efd_compliance_home"))
    if not upload or not upload.filename:
        flash("Choose an AIMS or TRA report to upload.", "warning")
        return redirect(url_for("efd_compliance_home", period=period))
    filename = secure_filename(upload.filename)
    if filename.rsplit(".", 1)[-1].lower() not in {"xlsx", "xlsm", "csv"}:
        flash("Upload an XLSX, XLSM or CSV report.", "danger")
        return redirect(url_for("efd_compliance_home", period=period))
    # Keep the endpoint limit below Flask's 40 MB request cap while allowing
    # larger monthly TRA workbooks. Read one byte beyond the limit to detect
    # oversize uploads without loading an unbounded request body.
    max_upload_bytes = 35 * 1024 * 1024
    content = upload.stream.read(max_upload_bytes + 1)
    if not content or len(content) > max_upload_bytes:
        flash("The file is empty or exceeds the 35 MB EFD report limit.", "danger")
        return redirect(url_for("efd_compliance_home", period=period))
    digest = hashlib.sha256(content).hexdigest()
    duplicate = EFDReconBatch.query.filter_by(period=period, source=source, file_sha256=digest).first()
    existing = EFDReconBatch.query.filter_by(period=period, source=source, is_current=True).first()
    explicit_admin_replace = session.get("role") == "admin" and request.form.get("replace") == "yes"
    # Permit an explicit Admin replacement of an older import of the same file.
    # This is needed when an import is reprocessed after adding new source fields.
    if duplicate and not (existing and explicit_admin_replace):
        flash("This exact file has already been uploaded for the selected month.", "warning")
        return redirect(url_for("efd_compliance_home", period=period))
    if existing and not explicit_admin_replace:
        flash(f"A {source} batch already exists for {period}. Only CETTP Admin can replace it; confirm replacement explicitly.", "warning")
        return redirect(url_for("efd_compliance_home", period=period))
    try:
        parsed = _parse_efd_upload(content, filename, source)
        if existing:
            existing.is_current = False
        batch = EFDReconBatch(period=period, source=source, filename=filename,
            file_sha256=digest, row_count=len(parsed),
            imported_by=session.get("email") or session.get("actor_name") or "Unknown",
            is_current=True)
        db.session.add(batch)
        db.session.flush()
        # Insert in bounded batches. This avoids oversized executemany payloads
        # and keeps PostgreSQL/SQLite parameter and memory usage predictable for
        # large TRA exports (including 2,000+ rows). All chunks remain in the
        # same database transaction, so a failed chunk rolls back the whole file.
        inserted = 0
        chunk_size = 250
        for offset in range(0, len(parsed), chunk_size):
            chunk = parsed[offset:offset + chunk_size]
            db.session.bulk_insert_mappings(
                EFDReconRow,
                [dict(batch_id=batch.id, **record) for record in chunk],
                render_nulls=True,
            )
            inserted += len(chunk)
            db.session.flush()
        if inserted != len(parsed):
            raise RuntimeError(
                f"Import row count mismatch: parsed {len(parsed)}, inserted {inserted}."
            )
        db.session.commit()
        flash(f"{source} report uploaded for {period}: {len(parsed):,} rows imported.", "success")
    except Exception as exc:
        db.session.rollback()
        logger.exception(
            "EFD compliance upload failed period=%s source=%s filename=%s bytes=%s parsed_rows=%s",
            period, source, filename, len(content), len(locals().get("parsed", [])),
        )
        # Show actionable validation errors, but avoid exposing database/driver
        # internals or credentials to end users.
        if isinstance(exc, (ValueError, RuntimeError)):
            message = str(exc)
        else:
            message = (
                "The report could not be saved. No rows were committed. "
                "Check the workbook for invalid cell values and try again; "
                "the technical error has been recorded for the administrator."
            )
        flash(f"EFD report upload failed: {message}", "danger")
    return redirect(url_for("efd_compliance_home", period=period))


@app.route("/efd-compliance/batch/<int:batch_id>/delete", methods=["POST"])
def efd_compliance_delete_batch(batch_id):
    # Both Tax Compliance and CETTP Admin can remove an uploaded report.
    # Initiators and other roles are denied server-side, regardless of UI.
    if session.get("role") not in ("tax", "admin"):
        abort(403)
    batch = EFDReconBatch.query.get_or_404(batch_id)
    period, source, was_current = batch.period, batch.source, batch.is_current
    try:
        # Explicitly delete children first rather than relying on the database's
        # ON DELETE CASCADE setting, which may differ between SQLite and Render
        # PostgreSQL deployments.
        EFDReconRow.query.filter_by(batch_id=batch.id).delete(synchronize_session=False)
        db.session.delete(batch)
        db.session.flush()
        if was_current:
            previous = (EFDReconBatch.query
                .filter_by(period=period, source=source)
                .order_by(EFDReconBatch.imported_at.desc(), EFDReconBatch.id.desc())
                .first())
            if previous:
                previous.is_current = True
        db.session.commit()
    except Exception:
        db.session.rollback()
        logger.exception("EFD compliance batch deletion failed batch_id=%s", batch_id)
        flash("The report could not be deleted. No deletion was committed; contact the administrator.", "danger")
        return redirect(url_for("efd_compliance_home", period=period))
    flash(f"{source} batch for {period} and its imported rows were deleted.", "success")
    return redirect(url_for("efd_compliance_home", period=period))



@app.route("/efd-compliance/export.xlsx")
def efd_compliance_export():
    if not _tax_required():
        return redirect(url_for("home"))
    period = request.args.get("period", "").strip()
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
        abort(400)
    batches = {b.source: b for b in EFDReconBatch.query.filter_by(period=period, is_current=True).all()}
    aims_rows = batches.get("AIMS").rows if batches.get("AIMS") else []
    tra_rows = batches.get("TRA").rows if batches.get("TRA") else []
    aims_codes, tra_codes = {}, {}
    for row in aims_rows:
        if row.verification_code: aims_codes.setdefault(_efd_match_code(row.verification_code), []).append(row)
    for row in tra_rows:
        if row.verification_code: tra_codes.setdefault(_efd_match_code(row.verification_code), []).append(row)
    wb = Workbook()
    summary = wb.active
    summary.title = "Monthly Summary"
    summary.append(["EFD Compliance Reconciliation", period])
    summary.append(["AIMS records", len(aims_rows)])
    summary.append(["TRA records", len(tra_rows)])
    summary.append(["Matched verification codes (unique one-to-one)", sum(1 for c in set(aims_codes) & set(tra_codes) if len(aims_codes[c]) == 1 and len(tra_codes[c]) == 1)])
    summary.append(["Ambiguous duplicate code groups", sum(1 for c in set(aims_codes) & set(tra_codes) if len(aims_codes[c]) > 1 or len(tra_codes[c]) > 1)])
    summary.append(["AIMS codes missing in TRA", sum(len(v) for k,v in aims_codes.items() if k not in tra_codes)])
    summary.append(["TRA codes missing in AIMS", sum(len(v) for k,v in tra_codes.items() if k not in aims_codes)])
    summary.append(["AIMS records without code", sum(1 for r in aims_rows if not r.verification_code)])
    matched_records = []
    amount_discrepancies = []
    financial_missing = []
    for code in sorted(set(aims_codes) & set(tra_codes)):
        if len(aims_codes[code]) != 1 or len(tra_codes[code]) != 1:
            continue
        ar, tr = aims_codes[code][0], tra_codes[code][0]
        ap, tp = _efd_money(ar.premium_ex_vat), _efd_money(tr.premium_ex_vat)
        av, tv = _efd_money(ar.vat_amount), _efd_money(tr.vat_amount)
        pdiff = ap - tp if ap is not None and tp is not None else None
        vdiff = av - tv if av is not None and tv is not None else None
        pstatus = "Not Available" if pdiff is None else ("Match" if abs(pdiff) <= Decimal("0.01") else "Variance")
        vstatus = "Not Available" if vdiff is None else ("Match" if abs(vdiff) <= Decimal("0.01") else "Variance")
        fstatus = "Variance" if "Variance" in (pstatus, vstatus) else ("Not Available" if "Not Available" in (pstatus, vstatus) else "Match")
        matched_records.append([ar.policy_number, ar.customer_name, ar.transaction_type,
            ar.verification_code, code, tr.verification_code,
            ap, av, tp, tv, pdiff, vdiff, "Matched", fstatus])
        if fstatus == "Variance":
            amount_discrepancies.append([code, ar.policy_number, ar.row_number, tr.row_number,
                ap, tp, pdiff, av, tv, vdiff])
        elif fstatus == "Not Available":
            financial_missing.append([code, ar.policy_number, ar.row_number, tr.row_number,
                ap, av, tp, tv, pstatus, vstatus])
    period_discrepancies = [
        [source, r.row_number, r.verification_code, r.transaction_date]
        for source, rows in (("AIMS", aims_rows), ("TRA", tra_rows))
        for r in rows if _efd_period_mismatch(r, period)
    ]
    summary.append(["Amount discrepancies", len(amount_discrepancies)])
    summary.append(["Out-of-period dates", len(period_discrepancies)])
    summary.append(["Cancelled AIMS transactions", sum(1 for r in aims_rows if (r.policy_status or "").upper()=="CANCELLED" or "CANCELLATION" in (r.transaction_type or "").upper())])
    summary.append(["Bankassurance without code", sum(1 for r in aims_rows if not r.verification_code and "BANK" in (r.channel_name or "").upper())])
    sum_amt = lambda rows, attr: sum((_efd_money(getattr(r, attr)) or Decimal("0") for r in rows), Decimal("0"))
    aims_premium_total, aims_vat_total = sum_amt(aims_rows, "premium_ex_vat"), sum_amt(aims_rows, "vat_amount")
    tra_premium_total, tra_vat_total = sum_amt(tra_rows, "premium_ex_vat"), sum_amt(tra_rows, "vat_amount")
    summary.append(["AIMS premium exclusive of VAT", str(aims_premium_total)])
    summary.append(["AIMS VAT", str(aims_vat_total)])
    summary.append(["TRA amount exclusive of VAT", str(tra_premium_total)])
    summary.append(["TRA VAT", str(tra_vat_total)])
    summary.append(["Aggregate premium difference (AIMS less TRA)", str(aims_premium_total-tra_premium_total)])
    summary.append(["Aggregate VAT difference (AIMS less TRA)", str(aims_vat_total-tra_vat_total)])
    summary.append(["Matched policy-level financial variances", len(amount_discrepancies)])
    summary.append(["Matched policy-level amounts unavailable", len(financial_missing)])
    summary.append(["AIMS rows missing premium amount", sum(1 for r in aims_rows if _efd_money(r.premium_ex_vat) is None)])
    summary.append(["AIMS rows missing VAT amount", sum(1 for r in aims_rows if _efd_money(r.vat_amount) is None)])
    summary.append(["TRA rows missing exclusive amount", sum(1 for r in tra_rows if _efd_money(r.premium_ex_vat) is None)])
    summary.append(["TRA rows missing VAT amount", sum(1 for r in tra_rows if _efd_money(r.vat_amount) is None)])
    def add_sheet(title, headers, rows):
        ws = wb.create_sheet(title); ws.append(headers)
        for row in rows: ws.append(row)
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="123B66")
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = min(max(max(len(str(c.value or "")) for c in col[:250])+2, 12), 40)
    add_sheet("Policy Reconciliation", ["Policy Number","Customer","Transaction Type","Original AIMS Code","Normalised Code","TRA Code","AIMS Premium Ex VAT","AIMS VAT","TRA Ex VAT","TRA VAT","Premium Difference","VAT Difference","EFD Verification Status","Financial Status"], matched_records)
    add_sheet("AIMS Missing in TRA", ["AIMS row","Verification code","Policy","Status","Transaction type","Date","Customer","TIN","Premium Ex VAT","VAT"],
        [[r.row_number,r.verification_code,r.policy_number,r.policy_status,r.transaction_type,r.transaction_date,r.customer_name,r.customer_tin,r.premium_ex_vat,r.vat_amount] for k,rs in aims_codes.items() if k not in tra_codes for r in rs])
    add_sheet("TRA Missing in AIMS", ["TRA row","Verification code","Reference / policy","Type","Date","Customer","TIN","Amount Ex VAT","VAT"],
        [[r.row_number,r.verification_code,r.policy_number,r.transaction_type,r.transaction_date,r.customer_name,r.customer_tin,r.premium_ex_vat,r.vat_amount] for k,rs in tra_codes.items() if k not in aims_codes for r in rs])
    add_sheet("Duplicate AIMS Codes", ["Normalised Code","AIMS row","Original Verification Code","Policy","Customer","Transaction Type","Premium Ex VAT","VAT"],
        [[code,r.row_number,r.verification_code,r.policy_number,r.customer_name,r.transaction_type,r.premium_ex_vat,r.vat_amount] for code,rows in aims_codes.items() if len(rows)>1 for r in rows])
    add_sheet("Duplicate TRA Codes", ["Normalised Code","TRA row","TRA Verification Code","Policy / Reference","Customer","Transaction Type","Amount Ex VAT","VAT"],
        [[code,r.row_number,r.verification_code,r.policy_number,r.customer_name,r.transaction_type,r.premium_ex_vat,r.vat_amount] for code,rows in tra_codes.items() if len(rows)>1 for r in rows])
    add_sheet("Cancelled AIMS", ["AIMS row","Policy","Verification code","Status","Transaction type","Code in TRA","Premium Ex VAT","VAT"],
        [[r.row_number,r.policy_number,r.verification_code,r.policy_status,r.transaction_type,"Yes" if r.verification_code and _efd_match_code(r.verification_code) in tra_codes else "No / no code",r.premium_ex_vat,r.vat_amount] for r in aims_rows if (r.policy_status or "").upper()=="CANCELLED" or "CANCELLATION" in (r.transaction_type or "").upper()])
    add_sheet("Missing EFD Code", ["AIMS row","Policy","Status","Transaction type","Channel","Customer","TIN","Premium Ex VAT","VAT"],
        [[r.row_number,r.policy_number,r.policy_status,r.transaction_type,r.channel_name,r.customer_name,r.customer_tin,r.premium_ex_vat,r.vat_amount] for r in aims_rows if not r.verification_code])
    add_sheet("Amount Discrepancies", ["Verification code","Policy","AIMS row","TRA row","AIMS Premium Ex VAT","TRA Premium Ex VAT","Premium Difference","AIMS VAT","TRA VAT","VAT Difference"], amount_discrepancies)
    add_sheet("Amounts Unavailable", ["Verification code","Policy","AIMS row","TRA row","AIMS Premium Ex VAT","AIMS VAT","TRA Ex VAT","TRA VAT","Premium Status","VAT Status"], financial_missing)
    add_sheet("Period Discrepancies", ["Source","Row","Verification code","Transaction / receipt date"], period_discrepancies)
    data=BytesIO(); wb.save(data); data.seek(0)
    return send_file(data,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=f"CETTP_EFD_Compliance_{period}.xlsx")


@app.route("/vat-reconciliation", methods=["GET"])
def vat_reconciliation_home():
    if not _tax_required(): return redirect(url_for("home"))
    periods = sorted({x.period for x in VATReconBatch.query.all()}, reverse=True)
    period = request.args.get("period", "").strip() or (periods[0] if periods else datetime.utcnow().strftime("%Y-%m"))
    batches = VATReconBatch.query.filter_by(period=period).order_by(VATReconBatch.imported_at.desc()).all()
    txns, totals, exceptions, matched = _vat_recon_analysis(period, batches)
    return render_template("vat_reconciliation.html", periods=periods, period=period, batches=batches, totals=totals, exceptions=exceptions, matched=matched, transaction_count=len(txns), sources=VAT_RECON_SOURCES)


@app.route("/vat-reconciliation/template.csv")
def vat_reconciliation_template():
    if not _tax_required(): return redirect(url_for("home"))
    out = io.StringIO(); writer = csv.writer(out); writer.writerow(VAT_RECON_HEADERS)
    writer.writerow([datetime.utcnow().strftime("%Y-%m"), "INV-0001", datetime.utcnow().strftime("%Y-%m-%d"), "Example insured", "", "General Insurance Premium", "18", "1000000", "180000", "1180000", "Replace sample row with actual transaction"])
    data = io.BytesIO(out.getvalue().encode("utf-8-sig")); data.seek(0)
    return send_file(data, mimetype="text/csv", as_attachment=True, download_name="CETTP_VAT_Reconciliation_Import_Template.csv")


@app.route("/vat-reconciliation/import", methods=["POST"])
def vat_reconciliation_import():
    if not _tax_required(): return redirect(url_for("home"))
    source = request.form.get("source", "").upper().strip()
    period = request.form.get("period", "").strip()
    f = request.files.get("file")
    if source not in VAT_RECON_SOURCES or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
        flash("Select a valid source and reporting period (YYYY-MM).", "danger"); return redirect(url_for("vat_reconciliation_home"))
    if not f or not f.filename:
        flash("Choose a CSV or XLSX source file.", "warning"); return redirect(url_for("vat_reconciliation_home", period=period))
    filename = secure_filename(f.filename) or "vat_source.xlsx"; content = f.read()
    if not content or len(content) > 25 * 1024 * 1024:
        flash("The file is empty or exceeds the 25 MB limit.", "danger"); return redirect(url_for("vat_reconciliation_home", period=period))
    digest = hashlib.sha256(content).hexdigest()
    if VATReconBatch.query.filter_by(file_sha256=digest).first():
        flash("This exact source file has already been imported. Duplicate import was prevented.", "warning"); return redirect(url_for("vat_reconciliation_home", period=period))
    try:
        if filename.lower().endswith(".csv"):
            rows = list(csv.DictReader(io.StringIO(content.decode("utf-8-sig"))))
        elif filename.lower().endswith((".xlsx", ".xlsm")):
            wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True); ws = wb.active
            iterator = ws.iter_rows(values_only=True); headers = [str(v or "").strip().lower() for v in next(iterator, [])]
            rows = [dict(zip(headers, row)) for row in iterator]; wb.close()
        else: raise ValueError("Only .csv, .xlsx or .xlsm files are supported.")
        cleaned=[]
        for idx, row in enumerate(rows, start=2):
            row={str(k or "").strip().lower():v for k,v in row.items()}
            if not any(v not in (None, "") for v in row.values()): continue
            required=[c for c in ("reference", "taxable_value", "vat_amount") if c not in row]
            if required: raise ValueError("Missing required column(s): " + ", ".join(required) + ". Download the standard template.")
            row_period=str(row.get("period") or period).strip()
            if not str(row.get("reference") or "").strip(): raise ValueError(f"Row {idx}: transaction reference is required for traceable matching.")
            if row_period != period: raise ValueError(f"Row {idx}: period {row_period} does not match selected period {period}.")
            taxable=_vat_recon_decimal(row.get("taxable_value"), "taxable_value", idx)
            vat=_vat_recon_decimal(row.get("vat_amount"), "vat_amount", idx)
            gross=_vat_recon_decimal(row.get("gross_amount"), "gross_amount", idx) if row.get("gross_amount") not in (None, "") else taxable+vat
            rate=_vat_recon_decimal(row.get("vat_rate"), "vat_rate", idx) if row.get("vat_rate") not in (None, "") else None
            cleaned.append(VATReconTransaction(period=period, source=source, reference=str(row.get("reference") or "").strip()[:150], transaction_date=_vat_recon_date(row.get("transaction_date")), counterparty=str(row.get("counterparty") or "").strip()[:255] or None, tin=str(row.get("tin") or "").strip()[:40] or None, category=str(row.get("category") or "").strip()[:100] or None, vat_rate=rate, taxable_value=taxable, vat_amount=vat, gross_amount=gross, description=str(row.get("description") or "").strip() or None))
        if not cleaned: raise ValueError("The file contains no transaction rows.")
        batch=VATReconBatch(period=period, source=source, filename=filename[:255], file_sha256=digest, row_count=len(cleaned), imported_by=session.get("actor_name", "Tax Compliance"))
        db.session.add(batch); db.session.flush()
        for x in cleaned: x.batch_id=batch.id
        db.session.add_all(cleaned); db.session.commit()
        flash(f"Imported {len(cleaned)} {VAT_RECON_SOURCES[source]} transaction(s) for {period}.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"VAT import failed: {exc}", "danger")
    return redirect(url_for("vat_reconciliation_home", period=period))


@app.route("/vat-reconciliation/batch/<int:batch_id>/delete", methods=["POST"])
def vat_reconciliation_delete_batch(batch_id):
    if not _tax_required(): return redirect(url_for("home"))
    batch=VATReconBatch.query.get_or_404(batch_id); period=batch.period
    db.session.delete(batch); db.session.commit()
    flash("Selected VAT source batch and its imported rows were deleted. Other source batches and existing VAT control-account records were retained.", "success")
    return redirect(url_for("vat_reconciliation_home", period=period))


@app.route("/vat-reconciliation/exceptions.csv")
def vat_reconciliation_exceptions_export():
    if not _tax_required(): return redirect(url_for("home"))
    period=request.args.get("period", "").strip()
    _, _, exceptions, _ = _vat_recon_analysis(period, [])
    out=io.StringIO(); w=csv.writer(out); w.writerow(["Period","Reference","Exception","Counterparty","Category","AIMS taxable value","EFDMS taxable value","AIMS VAT","EFDMS VAT"])
    for x in exceptions: w.writerow([period,x["reference"],x["type"],x["counterparty"],x["category"],x["aims_value"],x["efd_value"],x["aims_vat"],x["efd_vat"]])
    data=io.BytesIO(out.getvalue().encode("utf-8-sig")); data.seek(0)
    return send_file(data,mimetype="text/csv",as_attachment=True,download_name=f"VAT_Exceptions_{period}.csv")


# WHT TIN Master and combined multi-sheet ledger matching
WHT_ALLOWED_GL_SHEETS = {'330301', '330302', '330304', '330305', '330309', '330313', '330318'}
WHT_NAMED_LEDGERS = {'PRIOR PERIODS': 'Prior Periods', 'MEDICAL': 'Medical', 'GI': 'GI', 'SMART BROKERS': 'Smart Brokers', 'NON SMART BROKERS': 'Non-Smart Brokers'}
WHT_NAMED_LEDGER_ALIASES = {'MEDICAL REINSURANCE PREMIUM': 'Medical', 'GI REINSURANCE PREMIUM': 'GI', 'NON SMART AGENCIES': 'Non-Smart Brokers'}
WHT_LEDGER_HEADERS = ['GL Date', 'Natural Account Description', 'Transaction Number', 'Batch Name',
    'Supplier/Customer Name', 'Transaction', 'Transaction Description', 'Accounted Amount', 'GROSS-AMOUNT', 'TIN']

def _wht_norm(value):
    import re, unicodedata
    value = unicodedata.normalize('NFKD', str(value or '')).encode('ascii', 'ignore').decode().upper()
    value = re.sub(r'[^A-Z0-9]+', ' ', value)
    tokens = [t for t in value.split() if t not in {'LIMITED','LTD','COMPANY','CO','PLC','THE','AND'}]
    return ' '.join(sorted(tokens))

def _wht_score(left, right):
    from difflib import SequenceMatcher
    a, b = _wht_norm(left), _wht_norm(right)
    if not a or not b: return 0.0
    seq = SequenceMatcher(None, a, b).ratio()
    at, bt = set(a.split()), set(b.split())
    overlap = len(at & bt) / max(len(at | bt), 1)
    return round(max(seq, overlap) * 100, 2)

def _wht_ledger_type(sheet_name):
    import re
    raw = ' '.join(str(sheet_name or '').upper().replace('_',' ').replace('-',' ').split())
    # Accept sheet titles such as '330301 - Agency WHT' while restricting
    # the account code itself to the seven approved ledgers.
    code = re.search(r'(?<!\d)(3303(?:01|02|04|05|09|13|18))(?!\d)', raw)
    if code and code.group(1) in WHT_ALLOWED_GL_SHEETS:
        return code.group(1)
    compact = raw.replace(' ', '')
    for mapping in (WHT_NAMED_LEDGERS, WHT_NAMED_LEDGER_ALIASES):
        for candidate, label in mapping.items():
            if compact == candidate.replace(' ', ''):
                return label
    return None

def _wht_match(name):
    # Compare the ledger counterparty against BOTH names held for each TIN.
    # Keep only the strongest name hit per TIN so a business and its agent
    # do not create a false conflict against the same taxpayer.
    best_by_tin={}
    for supplier in SupplierTINMaster.query.all():
        for field, value in [('Business Name', supplier.agency_name), ('Agent Name', supplier.proprietor_name)]:
            if not value:
                continue
            score=_wht_score(name, value)
            if score >= 60:
                candidate=(score, supplier.tin, value, field)
                current=best_by_tin.get(supplier.tin)
                if current is None or candidate[0] > current[0]:
                    best_by_tin[supplier.tin]=candidate
    candidates=sorted(best_by_tin.values(), key=lambda x: x[0], reverse=True)
    if not candidates: return None, None, None, None, 0, 'Unmatched'
    best=candidates[0]
    # Similar name hits belonging to different TINs must be reviewed.
    conflicting={c[1] for c in candidates if c[0] >= max(60, best[0]-3)}
    if len(conflicting)>1:
        return None, best[1], best[2], best[3], best[0], 'Second Review'
    status='Auto-Matched' if best[0] >= 80 else ('Second Review' if best[0] >= 60 else 'Unmatched')
    tin=best[1] if status=='Auto-Matched' else None
    return tin, best[1], best[2], best[3], best[0], status

@app.route('/wht-tin/template/<kind>')
def wht_tin_template(kind):
    if not _tax_required(): return redirect(url_for('home'))
    wb=Workbook()
    if kind == 'master':
        ws=wb.active; ws.title='Supplier TIN Master'
        ws.append(['TIN','Business Name','Agent Name (Optional)'])
    elif kind == 'ledgers':
        wb.remove(wb.active)
        names=sorted(WHT_ALLOWED_GL_SHEETS, key=int) + list(WHT_NAMED_LEDGERS.values())
        for name in names:
            ws=wb.create_sheet(name[:31]); ws.append(WHT_LEDGER_HEADERS)
    else:
        abort(404)
    for ws in wb.worksheets:
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]: cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='17365D')
        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width=min(max(max(len(str(c.value or '')) for c in col)+2,14),32)
    out=BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',as_attachment=True,download_name=f'WHT_{kind}_template.xlsx')

@app.route('/wht-tin')
def wht_tin_home():
    if not _tax_required(): return redirect(url_for('home'))
    masters=SupplierTINMaster.query.order_by(SupplierTINMaster.agency_name.asc()).limit(500).all()
    batches=WHTTINBatch.query.order_by(WHTTINBatch.imported_at.desc()).limit(50).all()
    master_batches=SupplierTINImportBatch.query.order_by(SupplierTINImportBatch.imported_at.desc()).limit(30).all()
    master_total=SupplierTINMaster.query.count()
    last_master_batch=master_batches[0] if master_batches else None
    counts={s:WHTTINLedgerRow.query.filter_by(match_status=s).count() for s in ['Auto-Matched','Second Review','Unmatched','Manually Approved']}
    return render_template('wht_tin.html', masters=masters, batches=batches, master_batches=master_batches, counts=counts, master_total=master_total, last_master_batch=last_master_batch)

@app.route('/wht-tin/master/import', methods=['POST'])
def wht_tin_master_import():
    if not _tax_required(): return redirect(url_for('home'))
    file=request.files.get('file')
    if not file or not file.filename: flash('Choose the Supplier TIN Master Excel/CSV file.', 'warning'); return redirect(url_for('wht_tin_home'))
    wb=None
    try:
        name=secure_filename(file.filename).lower()
        if name.endswith('.csv'):
            stream=io.StringIO(file.stream.read().decode('utf-8-sig'))
            iterator=csv.reader(stream)
            headers=next(iterator, None)
        elif name.endswith(('.xlsx','.xlsm')):
            wb=load_workbook(file, read_only=True, data_only=True)
            ws=wb.active
            iterator=ws.iter_rows(values_only=True)
            headers=next(iterator, None)
        else: raise ValueError('Only .xlsx or .csv files are supported.')
        if not headers: raise ValueError('The master file is empty.')
        headers=[' '.join(str(v or '').strip().lower().replace('_',' ').split()) for v in headers]
        def col(*names):
            for n in names:
                if n in headers: return headers.index(n)
            return None
        ti=col('tin','supplier tin','taxpayer identification number'); ai=col('business name','business/agency name','agency name','supplier name'); pi=col('agent name','agent name optional','agent/proprietor name','agent proprietor name','sole proprietor name','proprietor name','owner name')
        if ti is None or ai is None: raise ValueError('Required columns: TIN and Business Name. Agent Name is optional.')
        # Prefetch existing records once rather than issuing a SELECT for every spreadsheet row.
        existing_by_tin={m.tin:m for m in SupplierTINMaster.query.all()}
        agency_to_tin={m.agency_name.strip().casefold():m.tin for m in existing_by_tin.values() if m.agency_name}
        import_batch=SupplierTINImportBatch(filename=secure_filename(file.filename)[:255], imported_by=session.get('actor_name','Tax Compliance'))
        db.session.add(import_batch); db.session.flush()
        added=updated=processed=0
        added_tins=[]
        updated_tins=set()
        file_seen={}
        for rn,row in enumerate(iterator, start=2):
            tin=str(row[ti] or '').strip() if ti < len(row) else ''
            agency=str(row[ai] or '').strip() if ai < len(row) else ''
            proprietor=str(row[pi] or '').strip() if pi is not None and pi < len(row) else ''
            if not tin and not agency: continue
            if not tin or not agency: raise ValueError(f'Row {rn}: both TIN and Business Name are required.')
            if len(tin)>40: raise ValueError(f'Row {rn}: TIN is too long.')
            file_tin=file_seen.get(agency.casefold())
            if file_tin and file_tin!=tin: raise ValueError(f'Row {rn}: agency name appears with conflicting TINs in this file ({file_tin} and {tin}).')
            file_seen[agency.casefold()]=tin
            clash_tin=agency_to_tin.get(agency.casefold())
            if clash_tin and clash_tin!=tin: raise ValueError(f'Row {rn}: agency name already belongs to TIN {clash_tin}; resolve the conflict before importing.')
            obj=existing_by_tin.get(tin)
            if obj:
                old_name=(obj.agency_name or '').strip().casefold()
                if old_name and old_name!=agency.casefold(): agency_to_tin.pop(old_name,None)
                obj.agency_name=agency
                # A blank optional Agent Name must not erase a previously captured name.
                if proprietor:
                    obj.proprietor_name=proprietor
                obj.updated_by=session.get('actor_name','Tax Compliance'); updated_tins.add(tin)
            else:
                obj=SupplierTINMaster(tin=tin, agency_name=agency, proprietor_name=proprietor or None, updated_by=session.get('actor_name','Tax Compliance'), created_import_batch_id=import_batch.id)
                db.session.add(obj); existing_by_tin[tin]=obj; added_tins.append(tin); added+=1
            agency_to_tin[agency.casefold()]=tin
            processed+=1
            # Bound ORM pending state for large files while retaining one transaction.
            if processed % 500 == 0: db.session.flush()
        unique_added=sorted(set(added_tins))
        import_batch.added_tins=__import__('json').dumps(unique_added)
        import_batch.updated_count=len(updated_tins)
        db.session.commit()
        total_imported=len(unique_added) + len(updated_tins)
        flash(f'Supplier TIN import summary: {total_imported} TIN(s) processed — {len(unique_added)} new and {len(updated_tins)} updated. Total TINs now in the master: {SupplierTINMaster.query.count()}.', 'success')
    except Exception as exc:
        db.session.rollback(); flash(f'Master import failed: {exc}', 'danger')
    finally:
        if wb is not None: wb.close()
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/import', methods=['POST'])
def wht_tin_import():
    if not _tax_required(): return redirect(url_for('home'))
    file=request.files.get('file')
    if not file or not file.filename: flash('Choose the combined WHT ledger workbook.', 'warning'); return redirect(url_for('wht_tin_home'))
    try:
        if not secure_filename(file.filename).lower().endswith(('.xlsx','.xlsm')): raise ValueError('Combined ledger import must be an Excel .xlsx or .xlsm workbook.')
        wb=load_workbook(file, read_only=True, data_only=True)
        parsed=[]
        for ws in wb.worksheets:
            ledger_type=_wht_ledger_type(ws.title)
            if not ledger_type: raise ValueError(f'Worksheet "{ws.title}" is not recognised. Use only GL sheets 330301, 330302, 330304, 330305, 330309, 330313, 330318 or Prior Periods, Medical, GI, Smart Brokers and Non-Smart Brokers.')
            iterator=ws.iter_rows(values_only=True); header=next(iterator, None)
            if not header: continue
            headers=[' '.join(str(v or '').strip().lower().replace('_',' ').split()) for v in header]
            aliases={'gl date':['gl date','date'],'natural account description':['natural account description','account description'],
                'transaction number':['transaction number','transaction no'],'batch name':['batch name'],
                'supplier/customer name':['supplier/customer name','supplier customer name','supplier name','customer name'],
                'transaction':['transaction'],'transaction description':['transaction description','description'],
                'accounted amount':['accounted amount'],'gross-amount':['gross-amount','gross amount'],'tin':['tin','supplier tin']}
            positions={k:next((headers.index(a) for a in opts if a in headers),None) for k,opts in aliases.items()}
            missing=[k for k,v in positions.items() if v is None]
            if missing: raise ValueError(f'Worksheet "{ws.title}" is missing required columns: {", ".join(missing)}.')
            for rownum, values in enumerate(iterator, start=2):
                if not any(v not in (None,'') for v in values): continue
                raw={h:(values[i] if i<len(values) else None) for h,i in positions.items() if i is not None}
                supplier=str(raw.get('supplier/customer name') or '').strip()
                tin,candidate,cname,source,score,status=_wht_match(supplier)
                # Existing ledger TIN is retained only as source data; the matched TIN is a separate result.
                parsed.append((ws.title,ledger_type,rownum,raw,supplier,tin,candidate,cname,source,score,status))
                if len(parsed) > 100000: raise ValueError('Workbook exceeds the 100,000-row import limit. Split the reporting period into separate workbooks.')
        wb.close()
        if not parsed: raise ValueError('No ledger rows were found in the workbook.')
        period=request.form.get('period','').strip()
        if not period: raise ValueError('Select the WHT return reporting month.')
        if period and (len(period)!=7 or period[4]!='-' or not period[:4].isdigit() or not period[5:].isdigit() or not 1<=int(period[5:])<=12): raise ValueError('Reporting period must be in YYYY-MM format.')
        batch=WHTTINBatch(filename=secure_filename(file.filename)[:255], imported_by=session.get('actor_name','Tax Compliance'), row_count=len(parsed), period=period or None); db.session.add(batch); db.session.flush()
        for sheet,ledger,rownum,raw,supplier,tin,candidate,cname,source,score,status in parsed:
            db.session.add(WHTTINLedgerRow(batch_id=batch.id,sheet_name=sheet,ledger_type=ledger,row_number=rownum,
                raw_data=__import__('json').dumps(raw, default=str),supplier_name=supplier,matched_tin=tin,candidate_tin=candidate,
                candidate_name=cname,match_source=source,confidence=score,match_status=status))
        db.session.commit(); flash(f'Imported {len(parsed)} ledger row(s) across {len(set(x[0] for x in parsed))} worksheet(s). Download the consolidated report or review exceptions below.', 'success')
    except Exception as exc:
        db.session.rollback(); flash(f'Ledger import failed: {exc}', 'danger')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/master/add', methods=['POST'])
def wht_tin_master_add():
    if not _tax_required(): return redirect(url_for('home'))
    tin=request.form.get('tin','').strip(); agency=request.form.get('business_name', request.form.get('agency_name','')).strip(); proprietor=request.form.get('agent_name', request.form.get('proprietor_name','')).strip()
    if not tin or not agency: flash('TIN and Business Name are required.', 'warning')
    elif len(tin)>40: flash('TIN is too long.', 'warning')
    elif SupplierTINMaster.query.filter_by(tin=tin).first(): flash('This TIN already exists. Use the master import to update its details.', 'warning')
    elif SupplierTINMaster.query.filter(func.lower(SupplierTINMaster.agency_name)==agency.lower()).first(): flash('This agency name is already mapped to another TIN.', 'warning')
    else:
        db.session.add(SupplierTINMaster(tin=tin,agency_name=agency,proprietor_name=proprietor or None,updated_by=session.get('actor_name','Tax Compliance'))); db.session.commit(); flash('Single TIN added successfully.', 'success')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/master/clear-imported', methods=['POST'])
def wht_tin_master_clear_imported():
    if not _tax_required(): return redirect(url_for('home'))
    try:
        # Use both tracking mechanisms. The batch's added_tins JSON is the
        # durable source of truth for records created by an upload; the FK-like
        # column also catches records created after batch tracking was added.
        import_batches = SupplierTINImportBatch.query.order_by(SupplierTINImportBatch.id.asc()).all()
        imported_tins = set()
        batch_ids = {b.id for b in import_batches}
        for batch in import_batches:
            try:
                values = __import__('json').loads(batch.added_tins or '[]')
                if isinstance(values, list):
                    imported_tins.update(str(v).strip() for v in values if str(v).strip())
            except Exception:
                logger.exception('Unable to read added_tins for Supplier TIN import batch %s', batch.id)

        # Delete records linked to a known batch, including older imported
        # records whose batch-id column was never backfilled but whose TIN is
        # explicitly recorded in that batch's added_tins list.
        imported_conditions = []
        if batch_ids:
            imported_conditions.append(SupplierTINMaster.created_import_batch_id.in_(batch_ids))
        if imported_tins:
            imported_conditions.append(and_(
                SupplierTINMaster.tin.in_(imported_tins),
                SupplierTINMaster.created_import_batch_id.is_(None)
            ))
        imported_records = SupplierTINMaster.query.filter(or_(*imported_conditions)).all() if imported_conditions else []
        removed = len(imported_records)
        for record in imported_records:
            db.session.delete(record)

        # Also remove orphaned import-linked records in case their history row
        # was deleted in an earlier operation. Manually entered rows have NULL
        # created_import_batch_id and are not included unless their TIN is in
        # an upload batch's added_tins list.
        orphan_query = SupplierTINMaster.query.filter(SupplierTINMaster.created_import_batch_id.isnot(None))
        if batch_ids:
            orphan_query = orphan_query.filter(~SupplierTINMaster.created_import_batch_id.in_(batch_ids))
        orphaned = orphan_query.all()
        for record in orphaned:
            db.session.delete(record)
        removed += len(orphaned)

        SupplierTINImportBatch.query.delete(synchronize_session=False)
        db.session.commit()
        flash(f'Cleared {removed} imported Supplier TIN Master record(s) and {len(import_batches)} upload batch record(s). Manually added TIN records were retained.', 'success')
    except Exception as exc:
        db.session.rollback()
        logger.exception('Supplier TIN Master imported-data clear failed')
        flash(f'Unable to clear imported Supplier TIN Master data: {exc}', 'danger')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/master/batch/<int:batch_id>/delete', methods=['POST'])
def wht_tin_master_batch_delete(batch_id):
    if not _tax_required(): return redirect(url_for('home'))
    batch=SupplierTINImportBatch.query.get_or_404(batch_id)
    try:
        added=__import__('json').loads(batch.added_tins or '[]')
        for tin in added:
            master=SupplierTINMaster.query.filter_by(tin=tin).first()
            if master and master.created_import_batch_id==batch.id:
                db.session.delete(master)
        db.session.delete(batch); db.session.commit(); flash('TIN import batch deleted. Newly added records from this batch were removed; previously existing master records were preserved.', 'success')
    except Exception as exc: db.session.rollback(); flash(f'Unable to delete TIN batch: {exc}', 'danger')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/batch/<int:batch_id>/delete', methods=['POST'])
def wht_tin_batch_delete(batch_id):
    if not _tax_required(): return redirect(url_for('home'))
    batch=WHTTINBatch.query.get_or_404(batch_id)
    db.session.delete(batch); db.session.commit(); flash(f'Ledger upload {batch.filename} deleted, including its ledger rows.', 'success')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/review/bulk', methods=['POST'])
def wht_tin_review_bulk():
    if not _tax_required(): return redirect(url_for('home'))
    row_ids=request.form.getlist('row_id'); approved=0; errors=[]
    for row_id in row_ids:
        tin=request.form.get(f'tin_{row_id}','').strip()
        row=WHTTINLedgerRow.query.get(row_id)
        if not row: continue
        master=SupplierTINMaster.query.filter_by(tin=tin).first()
        if not master: errors.append(f'Row {row_id}: invalid TIN'); continue
        row.reviewed_tin=tin; row.matched_tin=tin; row.match_status='Manually Approved'; row.reviewed_by=session.get('actor_name','Tax Compliance'); row.reviewed_at=datetime.utcnow(); approved+=1
    db.session.commit()
    flash(f'{approved} selected ledger row(s) approved.' + ((' Issues: '+ '; '.join(errors)) if errors else ''), 'success' if approved else 'warning')
    return redirect(url_for('wht_tin_home'))

@app.route('/wht-tin/batch/<int:batch_id>/report')
def wht_tin_report(batch_id):
    if not _tax_required(): return redirect(url_for('home'))
    batch=WHTTINBatch.query.get_or_404(batch_id); rows=WHTTINLedgerRow.query.filter_by(batch_id=batch.id).order_by(WHTTINLedgerRow.sheet_name,WHTTINLedgerRow.row_number).all()
    wb=Workbook(); summary=wb.active; summary.title='Summary'
    summary.append(['WHT TIN MATCHING REPORT']); summary.append(['Source workbook',batch.filename]); summary.append(['Imported at',batch.imported_at.strftime('%Y-%m-%d %H:%M')]); summary.append(['Total rows',len(rows)])
    summary.append(['Status','Count'])
    for status in ['Auto-Matched','Manually Approved','Second Review','Unmatched']:
        summary.append([status,sum(1 for r in rows if r.match_status==status)])
    summary.append([]); summary.append(['Worksheet','Ledger','Rows'])
    for sheet in sorted(set(r.sheet_name for r in rows)):
        subset=[r for r in rows if r.sheet_name==sheet]; summary.append([sheet,subset[0].ledger_type,len(subset)])
    bysheet={}
    for r in rows: bysheet.setdefault(r.sheet_name,[]).append(r)
    for sheet, subset in bysheet.items():
        title=sheet[:31]; ws=wb.create_sheet(title)
        ws.append(WHT_LEDGER_HEADERS+['Matched TIN','Match Status','Confidence %','Matched Against','Candidate TIN'])
        for r in subset:
            raw=__import__('json').loads(r.raw_data)
            vals=[raw.get(h) for h in ['gl date','natural account description','transaction number','batch name','supplier/customer name','transaction','transaction description','accounted amount','gross-amount','tin']]
            vals[9]=r.matched_tin or r.reviewed_tin or vals[9]
            ws.append(vals+[r.matched_tin or r.reviewed_tin,r.match_status,float(r.confidence or 0),r.match_source,r.candidate_tin])
    for status, title in [('Second Review','Second Review'),('Unmatched','Unmatched')]:
        ws=wb.create_sheet(title); ws.append(['Ledger Sheet','Row','Supplier/Customer Name','Suggested Name','Candidate TIN','Confidence %','Reason/Status'])
        for r in rows:
            if r.match_status==status: ws.append([r.sheet_name,r.row_number,r.supplier_name,r.candidate_name,r.candidate_tin,float(r.confidence or 0), 'Conflicting TIN candidates or 60%–79% similarity' if status=='Second Review' else 'Below 60% similarity / no reliable match'])
    ws=wb.create_sheet('Supplier TIN Master'); ws.append(['TIN','Business Name','Agent Name (Optional)'])
    for m in SupplierTINMaster.query.order_by(SupplierTINMaster.agency_name).all(): ws.append([m.tin,m.agency_name,m.proprietor_name])
    for ws in wb.worksheets:
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]: cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='17365D')
        for col in ws.columns:
            letter=get_column_letter(col[0].column); width=min(max(max(len(str(c.value or '')) for c in col)+2,12),42); ws.column_dimensions[letter].width=width
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,str) and cell.value.startswith(('=','+','-','@')): cell.data_type='s'
    out=BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',as_attachment=True,download_name=f'WHT_TIN_Matching_Batch_{batch.id}.xlsx')

@app.route('/wht-tin/review/<int:row_id>', methods=['POST'])
def wht_tin_review(row_id):
    if not _tax_required(): return redirect(url_for('home'))
    row=WHTTINLedgerRow.query.get_or_404(row_id); tin=request.form.get('tin','').strip()
    master=SupplierTINMaster.query.filter_by(tin=tin).first()
    if not master: flash('Select a valid TIN from the Supplier TIN Master.', 'danger')
    else:
        row.reviewed_tin=tin; row.matched_tin=tin; row.match_status='Manually Approved'; row.reviewed_by=session.get('actor_name','Tax Compliance'); row.reviewed_at=datetime.utcnow(); db.session.commit(); flash('TIN match approved and saved.', 'success')
    return redirect(url_for('wht_tin_home'))

# Premium Register cancellation / endorsement tracking
CANCEL_TRA_STATUSES = ["Not Submitted", "Pending", "Approved", "Rejected", "Not Applicable"]

def _normal_header(value):
    return " ".join(str(value or "").replace("\\n", " ").strip().upper().split())

def _parse_register_date(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    raw = str(value or "").strip()
    if not raw: return None
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%y"):
        try: return datetime.strptime(raw[:10], fmt).date()
        except ValueError: pass
    try:
        from openpyxl.utils.datetime import from_ISO8601
        return from_ISO8601(raw).date()
    except Exception: return None

def _parse_register_amount(value):
    if value is None or str(value).strip() == "": return Decimal("0")
    if isinstance(value, (int, float, Decimal)): return Decimal(str(value)).quantize(Decimal("0.01"))
    raw = str(value).strip().replace(",", "").replace("TZS", "").replace(" ", "")
    if raw.startswith("(") and raw.endswith(")"): raw = "-" + raw[1:-1]
    try: return Decimal(raw).quantize(Decimal("0.01"))
    except InvalidOperation: return Decimal("0")

def _register_rows(file):
    name = secure_filename(file.filename or "").lower()
    if name.endswith(".csv"):
        text_data = file.stream.read().decode("utf-8-sig", errors="replace")
        matrix = list(csv.reader(io.StringIO(text_data)))
    elif name.endswith((".xlsx", ".xlsm")):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(file, read_only=True, data_only=True)
        except Exception as exc:
            raise ValueError("The Premium Register could not be opened as a standard Excel workbook. Please open it in Excel and Save As an unprotected .xlsx file, or upload a CSV export.") from exc
        ws = wb.active
        matrix = list(ws.iter_rows(values_only=True))
    else:
        raise ValueError("Upload the Premium Register as .xlsx or .csv.")
    header_index = None; headers = None
    for i, row in enumerate(matrix[:80]):
        normalized = [_normal_header(v) for v in row]
        if any("POLICY NO" in h for h in normalized) and any("GROSS PREMIUM" in h for h in normalized):
            header_index = i; headers = normalized; break
    if header_index is None:
        raise ValueError("Could not find the Premium Register header row. Required headings include POLICY NO and GROSS PREMIUM.")
    result=[]
    for row in matrix[header_index+1:]:
        values = list(row) + [None] * max(0, len(headers)-len(row))
        item = {headers[j]: values[j] for j in range(min(len(headers),len(values))) if headers[j]}
        policy = str(item.get("POLICY NO") or "").strip()
        if not policy or policy.upper() in ("NONE", "TOTAL", "GRAND TOTAL"):
            continue
        # Ignore repeated header lines and report totals.
        if policy.upper() == "POLICY NO": continue
        amount_value = item.get("GROSS PREMIUM")
        amount = _parse_register_amount(amount_value)
        if amount == 0:
            # Some exports place the signed transaction value in AMT or NETT PREMIUM.
            for alt in ("AMT", "NETT PREMIUM"):
                candidate = _parse_register_amount(item.get(alt))
                if candidate != 0: amount = candidate; break
        result.append({
            "transaction_date": _parse_register_date(item.get("TRANSACTION DATE")),
            "document_no": str(item.get("NO") or "").strip() or None,
            "policy_number": policy[:80],
            "endorsement_no": str(item.get("ENDORSEMENT NO") or "").strip() or None,
            "insured_name": str(item.get("NAME OF INSURED") or "").strip() or None,
            "product": str(item.get("PRODUCT") or "").strip() or None,
            "branch_name": str(item.get("BRANCH NAME") or "").strip() or None,
            "transaction_type": str(item.get("TRANSACTION TYPE") or "").strip() or None,
            "amount": amount,
        })
    if not result: raise ValueError("No Premium Register transactions were found under the detected headings.")
    return result

@app.route("/cancellation-tracker", methods=["GET"])
def cancellation_tracker():
    if not _tax_required(): return redirect(url_for("home"))
    q = request.args.get("q", "").strip()
    status = request.args.get("status", "")
    period = request.args.get("period", "").strip()
    classification_filter = request.args.get("classification", "").strip()
    try: page = max(1, int(request.args.get("page", "1")))
    except ValueError: page = 1
    per_page = 10
    base_query = CancellationTrack.query
    if q:
        base_query = base_query.filter(or_(CancellationTrack.policy_number.ilike(f"%{q}%"), CancellationTrack.insured_name.ilike(f"%{q}%"), CancellationTrack.document_no.ilike(f"%{q}%")))
    if status: base_query = base_query.filter_by(tra_status=status)
    if period:
        batches = [u.upload_batch for u in RegisterUpload.query.filter_by(period=period).all()]
        base_query = base_query.filter(CancellationTrack.upload_batch.in_(batches)) if batches else base_query.filter(CancellationTrack.id == -1)
    classification_values = ["Matched amount", "Different amount - review as endorsement", "Pure cancellation"]
    if classification_filter in classification_values:
        base_query = base_query.filter_by(classification=classification_filter)
    total = base_query.count()
    pages = max(1, (total + per_page - 1) // per_page)
    if page > pages: page = pages
    rows = base_query.order_by(CancellationTrack.created_at.desc(), CancellationTrack.id.desc()).offset((page-1)*per_page).limit(per_page).all()
    uploads = RegisterUpload.query.order_by(RegisterUpload.period.desc(), RegisterUpload.created_at.desc()).limit(120).all()
    periods = sorted({u.period for u in RegisterUpload.query.all()}, reverse=True)
    count_query = CancellationTrack.query
    if period:
        batches = [u.upload_batch for u in RegisterUpload.query.filter_by(period=period).all()]
        count_query = count_query.filter(CancellationTrack.upload_batch.in_(batches)) if batches else count_query.filter(CancellationTrack.id == -1)
    class_counts = {value: count_query.filter_by(classification=value).count() for value in classification_values}
    return render_template("cancellation_tracker.html", rows=rows, q=q, status=status, period=period,
        classification_filter=classification_filter, classification_values=classification_values,
        class_counts=class_counts, page=page, pages=pages, per_page=per_page, periods=periods, uploads=uploads,
        current_period=date.today().strftime("%Y-%m"), tra_statuses=CANCEL_TRA_STATUSES,
        total=total, unreasoned=base_query.filter(or_(CancellationTrack.cancellation_reason.is_(None), CancellationTrack.cancellation_reason == "")).count(),
        unsubmitted=base_query.filter_by(tra_status="Not Submitted").count())


@app.route("/cancellation-tracker/upload", methods=["POST"])
def cancellation_tracker_upload():
    if not _tax_required(): return redirect(url_for("home"))
    file = request.files.get("file")
    period = request.form.get("period", "").strip()
    if not period or len(period) != 7 or period[4] != "-" or not period[:4].isdigit() or not period[5:7].isdigit() or not (1 <= int(period[5:7]) <= 12):
        flash("Select a valid reconciliation month before uploading the Premium Register.", "warning"); return redirect(url_for("cancellation_tracker"))
    if not file or not file.filename:
        flash("Choose the AIMS Premium Register to upload.", "warning"); return redirect(url_for("cancellation_tracker", period=period))
    try:
        source_rows = _register_rows(file)
        positives = {}
        for row in source_rows:
            if row["amount"] > 0: positives.setdefault(row["policy_number"], []).append(row)
        used_positive = set()
        negatives = [r for r in source_rows if r["amount"] < 0]
        batch = datetime.utcnow().strftime("REG-%Y%m%d-%H%M%S-%f")
        imported = []
        duplicate_skipped = 0
        same_policy_alerts = set()
        seen_in_upload = set()
        for neg in negatives:
            candidates = positives.get(neg["policy_number"], [])
            available = [(idx, pos) for idx, pos in enumerate(candidates) if (neg["policy_number"], idx) not in used_positive]
            exact = next(((idx,pos) for idx,pos in available if pos["amount"] == abs(neg["amount"])), None)
            chosen = exact or (min(available, key=lambda pair: abs(pair[1]["amount"]-abs(neg["amount"]))) if available else None)
            if chosen:
                idx, pos = chosen; used_positive.add((neg["policy_number"], idx))
                classification = "Matched amount" if pos["amount"] == abs(neg["amount"]) else "Different amount - review as endorsement"
            else:
                pos = None; classification = "Pure cancellation"
            inferred_type = "Endorsement" if classification.startswith("Different amount") else "Cancellation"
            signature = _case_action_signature(inferred_type, neg["policy_number"], neg["transaction_date"], neg["document_no"], neg["amount"])
            if signature in seen_in_upload:
                duplicate_skipped += 1
                continue
            seen_in_upload.add(signature)
            dup_source, dup_record, related = _find_duplicate_action(inferred_type, neg["policy_number"], neg["transaction_date"], neg["document_no"], neg["amount"])
            if dup_source:
                duplicate_skipped += 1
                continue
            if related:
                same_policy_alerts.add((neg["policy_number"], inferred_type))
            track = CancellationTrack(upload_batch=batch, transaction_date=neg["transaction_date"], document_no=neg["document_no"],
                policy_number=neg["policy_number"], endorsement_no=neg["endorsement_no"], insured_name=neg["insured_name"],
                product=neg["product"], branch_name=neg["branch_name"], transaction_type=neg["transaction_type"],
                negative_amount=neg["amount"], matched_positive_amount=pos["amount"] if pos else 0,
                matched_document_no=pos["document_no"] if pos else None, classification=classification,
                cancellation_reason=None, tra_status="Not Submitted", imported_by=session.get("actor_name", "Tax Compliance"))
            db.session.add(track); imported.append(track)
        if not imported and not duplicate_skipped:
            raise ValueError("No negative premium transactions were found. No cancellation records were created.")
        matched=sum(1 for x in imported if x.classification=="Matched amount")
        different=sum(1 for x in imported if x.classification=="Different amount - review as endorsement")
        pure=sum(1 for x in imported if x.classification=="Pure cancellation")
        upload = RegisterUpload(upload_batch=batch, period=period, file_name=secure_filename(file.filename)[:255] or "Premium Register",
            source_rows=len(source_rows), negative_count=len(imported), matched_count=matched, different_count=different,
            pure_count=pure, uploaded_by=session.get("actor_name", "Tax Compliance"))
        db.session.add(upload); db.session.commit()
        summary = f"{period} register saved: {len(source_rows)} transactions; {len(imported)} new negative-premium tracking record(s). Exact matches: {matched}; different positive amounts: {different}; pure cancellations: {pure}. Monthly upload retained in history."
        if duplicate_skipped:
            summary += f" DUPLICATE ALERT: {duplicate_skipped} record(s) were skipped because the same policy/action/date/document/amount is already tracked in CETTP or an earlier register upload."
        if same_policy_alerts:
            sample = ", ".join(f"{policy} ({kind})" for policy, kind in sorted(same_policy_alerts)[:8])
            summary += f" POLICY REVIEW ALERT: related actions already exist for {len(same_policy_alerts)} policy/action combination(s): {sample}. Different documents, dates or amounts were retained for review."
        flash(summary, "warning" if duplicate_skipped or same_policy_alerts else "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Premium Register upload failed: {exc}", "danger")
    return redirect(url_for("cancellation_tracker", period=period))

@app.route("/cancellation-tracker/<int:item_id>/delete", methods=["POST"])
def cancellation_tracker_delete(item_id):
    if not _tax_required(): return redirect(url_for("home"))
    row = CancellationTrack.query.get_or_404(item_id)
    period = next((u.period for u in RegisterUpload.query.filter_by(upload_batch=row.upload_batch).all()), "")
    db.session.delete(row)
    db.session.commit()
    flash(f"Tracking record #{item_id} deleted.", "success")
    return redirect(url_for("cancellation_tracker", period=period))

@app.route("/cancellation-tracker/batch/<int:upload_id>/delete", methods=["POST"])
def cancellation_tracker_delete_batch(upload_id):
    """Delete one Premium Register upload and its tracker rows atomically.

    Deliberately retain Case records: a tracker row may point to a case that is
    also referenced by another batch, and cases are part of the formal CETTP
    workflow/audit history. Removing a batch must never delete an Initiator case
    or a case shared by another upload.
    """
    if not _tax_required():
        return redirect(url_for("home"))

    upload = RegisterUpload.query.get_or_404(upload_id)
    batch = upload.upload_batch
    period = upload.period
    filename = upload.file_name

    try:
        # Use a database-side DELETE scoped to the unique upload_batch value.
        # This works consistently on PostgreSQL and SQLite and avoids ORM
        # relationship state / stale loaded-object issues during bulk deletion.
        result = db.session.execute(
            delete(CancellationTrack).where(CancellationTrack.upload_batch == batch),
            execution_options={"synchronize_session": False},
        )
        deleted_tracker_rows = result.rowcount if result.rowcount is not None else 0
        # Execute the child-row deletion before removing the upload record. The
        # database enforces cancellation_track.case_id -> case.id; Cases remain.
        db.session.flush()

        # Do not delete linked Case rows here. They may be shared with another
        # register batch and carry audit logs, attachments and notifications.
        db.session.delete(upload)
        db.session.commit()

        logger.info(
            "Premium Register batch deleted: upload_id=%s batch=%s period=%s "
            "tracker_rows=%s actor=%s; linked CETTP cases retained",
            upload_id, batch, period, deleted_tracker_rows,
            session.get("actor_name", "Tax Compliance"),
        )
    except Exception as exc:
        db.session.rollback()
        logger.exception(
            "Premium Register batch deletion failed: upload_id=%s batch=%s period=%s",
            upload_id, batch, period,
        )
        # Keep the message generic; the full exception is available in Render logs.
        error_code = datetime.utcnow().strftime("%Y%m%d%H%M%S%f")
        flash(
            f"Batch deletion was not completed. No changes were saved. "
            f"Reference: {error_code}. Please provide this reference to the system administrator.",
            "danger",
        )
        return redirect(url_for("cancellation_tracker", period=period))

    flash(
        f"Deleted upload batch '{filename}' for {period}, including "
        f"{deleted_tracker_rows} tracking record(s). Existing CETTP cases and their "
        f"audit history were retained.",
        "success",
    )
    return redirect(url_for("cancellation_tracker", period=period))

@app.route("/cancellation-tracker/<int:item_id>/update", methods=["POST"])
def cancellation_tracker_update(item_id):
    if not _tax_required(): return redirect(url_for("home"))
    row = CancellationTrack.query.get_or_404(item_id)
    reason = request.form.get("cancellation_reason", "").strip()
    status = request.form.get("tra_status", "Not Submitted").strip()
    tra_ref = request.form.get("tra_reference", "").strip()
    classification = request.form.get("classification", row.classification).strip()
    allowed_classifications = {"Matched amount", "Different amount - review as endorsement", "Pure cancellation"}
    if not reason:
        flash("A cancellation / endorsement reason is required for tracking.", "danger")
    elif status not in CANCEL_TRA_STATUSES:
        flash("Invalid TRA status selected.", "danger")
    elif classification not in allowed_classifications:
        flash("Invalid cancellation / endorsement classification selected.", "danger")
    elif row.case_id and classification != row.classification:
        flash("Classification can only be corrected before the record is imported into CETTP.", "danger")
    else:
        row.classification = classification
        row.cancellation_reason = reason[:4000]; row.tra_status = status; row.tra_reference = tra_ref[:120] or None
        if row.case_id:
            case = db.session.get(Case, row.case_id)
            if case:
                case.reason = row.cancellation_reason; case.tra_status = status; case.tra_reference = row.tra_reference
                case.tax_notes = (case.tax_notes or "") + f"\\nPremium Register tracker updated {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}."
                log_action(case, "Register cancellation tracking updated", f"Reason updated; TRA status: {status}")
        db.session.commit(); flash("Cancellation tracking record updated.", "success")
    return redirect(url_for("cancellation_tracker"))

@app.route("/cancellation-tracker/import-to-cettp", methods=["POST"])
def cancellation_tracker_import_to_cettp():
    if not _tax_required(): return redirect(url_for("home"))
    selected = request.form.getlist("item_ids")
    classification = request.form.get("import_classification", "").strip()
    query = CancellationTrack.query.filter(CancellationTrack.case_id.is_(None))
    if selected:
        try: ids=[int(x) for x in selected]
        except ValueError: ids=[]
        query=query.filter(CancellationTrack.id.in_(ids))
    elif classification:
        if classification not in {"Matched amount", "Different amount - review as endorsement", "Pure cancellation"}:
            flash("Invalid classification selected for import.", "danger")
            return redirect(url_for("cancellation_tracker"))
        query=query.filter_by(classification=classification)
    rows=query.order_by(CancellationTrack.id.asc()).all()
    if not rows:
        flash("No unimported records were selected. Select records or use Auto-fill all unimported records.", "warning")
        return redirect(url_for("cancellation_tracker"))
    created=0
    duplicate_skipped=0
    for row in rows:
        case_type = "Endorsement" if row.classification.startswith("Different amount") else "Cancellation"
        effective = row.transaction_date or date.today()
        dup_source, dup_record, related = _find_duplicate_action(case_type, row.policy_number, effective, row.document_no, row.negative_amount, exclude_tracker_id=row.id)
        if dup_source:
            # Link the register row to the already existing CETTP case where possible,
            # so the same action is not imported as a second case.
            if dup_source == "case": row.case_id = dup_record.id
            duplicate_skipped += 1
            continue
        case = Case(reference=make_reference(), case_type=case_type, policy_number=row.policy_number,
            customer_name=row.insured_name or "Insured name not provided", customer_tin=None, product=row.product,
            branch=row.branch_name, underwriter=None,
            reason=row.cancellation_reason or "REASON REQUIRED — Tax Compliance to complete before TRA submission.",
            effective_date=effective, original_invoice_no=row.matched_document_no or row.document_no,
            original_invoice_amount=abs(row.matched_positive_amount) if row.matched_positive_amount else 0,
            adjustment_amount=row.negative_amount, vat_amount=0, initiator_name="Premium Register Import",
            tra_status=row.tra_status, tra_reference=row.tra_reference,
            workflow_status="Initiated")
        db.session.add(case); db.session.flush(); row.case_id=case.id
        log_action(case, "Imported from Premium Register", f"Classification: {row.classification}; negative premium {row.negative_amount}; positive match {row.matched_positive_amount}")
        created+=1
    db.session.commit()
    message = f"Imported {created} cancellation/endorsement record(s) into the CETTP case workflow. Records without reasons remain flagged for completion."
    if duplicate_skipped:
        message += f" DUPLICATE ALERT: {duplicate_skipped} already tracked action(s) were not imported again; existing CETTP cases were linked where available."
    flash(message, "warning" if duplicate_skipped else "success")
    return redirect(url_for("cancellation_tracker"))

@app.route("/cancellation-tracker/export.xlsx")
def cancellation_tracker_export():
    if not _tax_required(): return redirect(url_for("home"))
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    period = request.args.get("period", "").strip()
    query = CancellationTrack.query
    if period:
        batches = [u.upload_batch for u in RegisterUpload.query.filter_by(period=period).all()]
        query = query.filter(CancellationTrack.upload_batch.in_(batches)) if batches else query.filter(CancellationTrack.id == -1)
    rows=query.order_by(CancellationTrack.policy_number.asc(), CancellationTrack.transaction_date.asc()).all()
    period_by_batch = {u.upload_batch: u.period for u in RegisterUpload.query.all()}
    wb=Workbook(); ws=wb.active; ws.title="Cancellation Tracker"
    ws.append(["Reporting month", period or "All months"])
    ws.append([])
    headers=["Reporting Month","Tracker ID","Transaction Date","Document No.","Policy No.","Endorsement No.","Insured Name","Product","Branch","Transaction Type","Negative Premium (TZS)","Matched Positive Premium (TZS)","Matched Positive Document No.","Classification","Cancellation / Endorsement Reason","TRA Status","TRA Reference","CETTP Case Reference","Imported By","Created At"]
    ws.append(headers)
    for r in rows:
        ws.append([period_by_batch.get(r.upload_batch, "Legacy / Unknown"), r.id, r.transaction_date, r.document_no, r.policy_number, r.endorsement_no, r.insured_name, r.product, r.branch_name, r.transaction_type, float(r.negative_amount or 0), float(r.matched_positive_amount or 0), r.matched_document_no, r.classification, r.cancellation_reason, r.tra_status, r.tra_reference, r.case.reference if r.case else None, r.imported_by, r.created_at])
    for cell in ws[3]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="123B63"); cell.alignment=Alignment(wrap_text=True,vertical="center")
    ws.freeze_panes="A4"; ws.auto_filter.ref=f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
    for col in ws.columns:
        width=max(12,min(34,max(len(str(c.value or "")) for c in col)+2)); ws.column_dimensions[get_column_letter(col[0].column)].width=width
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            if cell.column in (3,20) and cell.value: cell.number_format="yyyy-mm-dd hh:mm" if cell.column==20 else "yyyy-mm-dd"
            if cell.column in (11,12) and cell.value is not None: cell.number_format='#,##0.00;[Red](#,##0.00)'
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=(f"Britam_Cancellation_Endorsement_Tracker_{period}.xlsx" if period else "Britam_Cancellation_Endorsement_Tracker_All_Months.xlsx"))

@app.route("/cancellation-tracker/template.csv")
def cancellation_tracker_template():
    if not _tax_required(): return redirect(url_for("home"))
    headers=["TRANSACTION DATE","NO","CLASS","PRODUCT","PERIOD","POLICY NO","ENDORSEMENT NO","TOTAL","TRANSACTION TYPE","OLD POLICY RENEWAL","OLD POLICY NO","BUSINESS TYPE","CLASSIFICATION","NAME OF INSURED","BRANCH","BRANCH NAME","INTERMEDIARY CODE","INTERMEDIARY NAME","CHANNEL","EFFECTIVE DATE","PERIOD FROM","EXPIRING","CURRENCY","CURRENCY RATE","SUM INSURED","EFFECTIVE SUM INSURED","GROSS PREMIUM","AMT","NETT PREMIUM","COMM AMT","PREMIUM STATUS"]
    out=io.StringIO(); csv.writer(out).writerow(headers); data=io.BytesIO(out.getvalue().encode("utf-8-sig")); data.seek(0)
    return send_file(data,mimetype="text/csv",as_attachment=True,download_name="AIMS_Premium_Register_import_template.csv")


# ---------------------------------------------------------------------------
# EFD Invoice Request workflow (initiator-to-Tax-Compliance)
EFD_REQUEST_MAX_BYTES = 15 * 1024 * 1024
EFD_REQUEST_ALLOWED = {"doc", "docx"}

def _efd_request_ref():
    return f"EFD-{datetime.now():%Y}-{uuid.uuid4().hex[:8].upper()}"

@app.route("/efd-requests/new", methods=["GET"])
def efd_request_new():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    return render_template("efd_request_new.html")


@app.route("/efd-requests/manual/new", methods=["GET", "POST"])
def efd_request_manual_new():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    if request.method == "GET":
        return render_template("efd_request_manual_new.html")

    supplier_name = (request.form.get("supplier_name") or "").strip()
    purpose = re.sub(r"\s+", " ", (request.form.get("purpose") or "").strip())
    upload = request.files.get("invoice_file")
    if not supplier_name or not purpose or not upload or not upload.filename:
        flash("Enter the customer/insured name and invoice description, and attach the manual Word invoice.", "warning")
        return redirect(url_for("efd_request_manual_new"))

    filename = secure_filename(upload.filename)
    extension = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    file_data = upload.read(EFD_REQUEST_MAX_BYTES + 1)
    if extension not in EFD_REQUEST_ALLOWED or len(file_data) > EFD_REQUEST_MAX_BYTES:
        flash("Attach a Word invoice (.doc or .docx) not exceeding 15 MB.", "danger")
        return redirect(url_for("efd_request_manual_new"))


    email = _initiator_email()
    item = EFDInvoiceRequest(
        reference=_efd_request_ref(), requester_email=email,
        requester_name=session.get("actor_name", email), supplier_name=supplier_name,
        purpose=purpose, original_filename=filename, original_file_data=file_data,
        status="Pending"
    )
    db.session.add(item)
    db.session.flush()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference,
        actor=email, action="Manual invoice request submitted", comment=f"Uploaded file: {filename}"))
    db.session.commit()

    subject = f"New manual EFD invoice request: {item.reference}"
    body = (f"A manual tax invoice has been submitted for Tax Compliance processing.\n\n"
            f"Reference: {item.reference}\nCustomer/Insured: {item.supplier_name}\n"
            f"Initiator: {item.requester_name} ({item.requester_email})\n"
            f"Invoice description: {item.purpose}\nUploaded invoice: {item.original_filename}\n\n"
            "Please log in to CETTP Tax Compliance Workplace to review and process.")
    ok, err = _central_send_email("efd_invoice_requests", "request_submitted", subject,
        body, recipients=(_notification_recipients() or ["faugusti@britam.co.tz"]), reference_id=item.id)
    flash("Manual invoice request submitted for Tax Compliance processing." +
          (" Tax Compliance was notified." if ok else f" Email notification failed: {err}"),
          "success" if ok else "warning")
    return redirect(url_for("efd_request_my"))


def _digital_invoice_payload(form):
    fields = ["insured_name", "address", "customer_id", "vrn", "reference", "agent", "cover_type",
              "debit_note", "description", "prepared_by", "manager_name"]
    data = {key: (form.get(key) or "").strip() for key in fields}
    # The preparer's identity must come from the authenticated CETTP account,
    # not from a user-editable or potentially blank browser field.
    data["prepared_by"] = (session.get("actor_name") or "").strip()
    data["manager_date"] = datetime.now().strftime("%d/%m/%Y")
    data["prepared_date"] = datetime.now().strftime("%d/%m/%Y")
    data["vat_rate"] = (form.get("vat_rate") or "").strip()
    try:
        data["net_amount"] = Decimal((form.get("net_amount") or "").replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        data["net_amount"] = None
    required = ["insured_name", "address", "customer_id", "reference", "cover_type", "debit_note", "description", "manager_name", "prepared_by"]
    missing = [key for key in required if not data.get(key)]
    if missing or data["vat_rate"] not in ("0", "18") or data["net_amount"] is None or data["net_amount"] <= 0:
        raise ValueError("Complete all mandatory fields, select VAT 0% or 18%, and enter a valid net premium amount.")
    if len(data["description"]) > 300:
        raise ValueError("Invoice description must not exceed 300 characters so the generated invoice remains on one page.")
    data["vat_amount"] = (data["net_amount"] * Decimal(data["vat_rate"]) / Decimal("100")).quantize(Decimal("0.01"))
    data["gross_amount"] = (data["net_amount"] + data["vat_amount"]).quantize(Decimal("0.01"))
    return data


def _digital_invoice_preparer_short_name(full_name):
    """Return first initial + surname, e.g. Filibert Augusti -> Faugusti."""
    value = re.sub(r"\s+", " ", (full_name or "").strip())
    if not value:
        return ""
    # If the session stores an email address, use the local part as the available name.
    if "@" in value and " " not in value:
        value = value.split("@", 1)[0].replace(".", " ").replace("_", " ").replace("-", " ")
    parts = [p for p in value.split(" ") if p]
    if len(parts) == 1:
        return parts[0]
    return parts[0][0].upper() + parts[-1].lower()


def _general_insurance_invoice_payload(form):
    fields = ["insured_name", "postal_address", "city", "country", "customer_id", "vrn",
              "reference", "agent", "cover_type", "debit_note", "policy_number",
              "period_from", "period_to"]
    data = {key: (form.get(key) or "").strip() for key in fields}
    data["invoice_type"] = "general_insurance"
    data["prepared_by"] = _digital_invoice_preparer_short_name(session.get("actor_name") or "")
    data["prepared_date"] = datetime.now().strftime("%d %B %Y")
    data["captured_date"] = datetime.now().strftime("%d %B %Y")
    data["vat_rate"] = (form.get("vat_rate") or "").strip()
    try:
        data["net_amount"] = Decimal((form.get("net_amount") or "").replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        data["net_amount"] = None
    # VRN is optional for General Insurance customers; keep it blank when not supplied.
    required = ["insured_name", "postal_address", "city", "country", "customer_id",
                "agent", "cover_type", "debit_note", "policy_number", "period_from",
                "period_to", "prepared_by"]
    missing = [key for key in required if not data.get(key)]
    if missing or data["vat_rate"] not in ("0", "18") or data["net_amount"] is None or data["net_amount"] <= 0:
        raise ValueError("Complete all highlighted General Insurance fields, select VAT 0% or 18%, and enter a valid net premium amount.")
    try:
        from datetime import date
        date.fromisoformat(data["period_from"])
        date.fromisoformat(data["period_to"])
    except ValueError:
        raise ValueError("Enter valid policy period dates.")
    if date.fromisoformat(data["period_to"]) < date.fromisoformat(data["period_from"]):
        raise ValueError("Policy period end date cannot be earlier than its start date.")
    data["vat_amount"] = (data["net_amount"] * Decimal(data["vat_rate"]) / Decimal("100")).quantize(Decimal("0.01"))
    data["gross_amount"] = (data["net_amount"] + data["vat_amount"]).quantize(Decimal("0.01"))
    data["description"] = (f"Being the Premium under Policy {data['policy_number']} for the period "
                            f"{date.fromisoformat(data['period_from']).strftime('%d %B %Y')} to "
                            f"{date.fromisoformat(data['period_to']).strftime('%d %B %Y')}")
    return data


def _set_paragraph_text_preserving_first_run(paragraph, value):
    if paragraph.runs:
        paragraph.runs[0].text = str(value)
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(str(value))


def _build_general_insurance_invoice_docx(data):
    """Fill the user-supplied Gold Voyage General Insurance invoice layout."""
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from pathlib import Path
    from datetime import date
    template_path = Path(app.root_path) / "templates" / "general_insurance_tax_invoice_template.docx"
    doc = Document(str(template_path))
    def money(v): return f"{Decimal(str(v)):,.2f}"
    def set_prefix(paragraph, prefix, value):
        _set_paragraph_text_preserving_first_run(paragraph, prefix + str(value))
    # Header / insured details. Preserve the labels and original visual layout.
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("NAME OF INSURED:"):
            set_prefix(p, "NAME OF INSURED: ", data["insured_name"])
        elif t.startswith("P O BOX") or t.startswith("P.O BOX"):
            _set_paragraph_text_preserving_first_run(p, data["postal_address"] + " " + data["city"].upper())
        elif t == "Tanzania":
            _set_paragraph_text_preserving_first_run(p, data["country"])
        elif t.startswith("CUSTIN:"):
            set_prefix(p, "CUSTIN: ", data["customer_id"])
        elif t.startswith("VRN:"):
            if data.get("vrn"):
                set_prefix(p, "VRN: ", data["vrn"])
            else:
                p._element.getparent().remove(p._element)
        elif t.startswith("Reference:"):
            set_prefix(p, "Reference: ", data.get("reference") or "—")
        elif t.startswith("AGENT:"):
            set_prefix(p, "AGENT: ", data["agent"])
        elif t.startswith("TYPE OF COVER:"):
            set_prefix(p, "TYPE OF COVER: ", data["cover_type"])
        elif t.startswith("Debit") and "T1-" in t:
            _set_paragraph_text_preserving_first_run(p, "Debit Note Number:\t" + data["debit_note"])
    table = doc.tables[0]
    # Description and amount at the top of the premium table.
    desc_cell = table.rows[0].cells[0]
    desc_paras = desc_cell.paragraphs
    if len(desc_paras) > 1:
        _set_paragraph_text_preserving_first_run(desc_paras[1], data["description"])
    # Total premium amount.
    total_cell = table.rows[0].cells[-1]
    for p in total_cell.paragraphs:
        if any(ch.isdigit() for ch in p.text):
            _set_paragraph_text_preserving_first_run(p, money(data["gross_amount"]))
    # Two premium breakdown blocks in the supplied format.
    rate = Decimal(str(data["vat_rate"]))
    for row_index in (1, 2):
        label_cell = table.rows[row_index].cells[0]
        for p in label_cell.paragraphs:
            txt = p.text
            if "VAT(" in txt:
                updated = re.sub(r"VAT\(\s*\d+(?:\.\d+)?%?\s*\)", f"VAT({rate}%", txt)
                # Keep the source's exact label convention (VAT(18%) / VAT(18%)TZS).
                updated = txt.replace("VAT(18%)", f"VAT({rate}%)")
                updated = updated.replace("VAT(0%)", f"VAT({rate}%)")
                if updated != txt: _set_paragraph_text_preserving_first_run(p, updated)
        amount_cell = table.rows[row_index].cells[-1]
        amount_cell.text = "\n".join([money(data["net_amount"]), money(data["vat_amount"]), money(data["gross_amount"])])
        for p in amount_cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for run in p.runs:
                run.font.color.rgb = RGBColor(0, 0, 0)
    # Preparer and date; system date is captured automatically by CETTP.
    prep_cell = table.rows[3].cells[0]
    if len(prep_cell.paragraphs) > 1:
        _set_paragraph_text_preserving_first_run(prep_cell.paragraphs[1], data["prepared_by"])
    for cell in (table.rows[3].cells[1], table.rows[3].cells[2]):
        for p in cell.paragraphs:
            if p.text.strip().startswith("Date"):
                set_prefix(p, "Date ", data["prepared_date"])
    # Replace highlighted system date placeholder while retaining the signature space.
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if "System Date Captured" in p.text:
                    _set_paragraph_text_preserving_first_run(p, data["captured_date"])
    # Remove all yellow demonstration highlighting from the final invoice.
    for p in doc.paragraphs:
        for r in p.runs: r.font.highlight_color = None
    seen_cells = set()
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                key = id(cell._tc)
                if key in seen_cells: continue
                seen_cells.add(key)
                for p in cell.paragraphs:
                    for r in p.runs: r.font.highlight_color = None
    # Retain the attached invoice's page layout, but ensure generated output is compact.
    for section in doc.sections:
        section.top_margin = Inches(0.35); section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.35); section.right_margin = Inches(0.35)
    out = BytesIO(); doc.save(out); out.seek(0)
    return out.getvalue()

def _money(value):
    return f"{Decimal(value):,.2f}"


def _build_digital_invoice_docx(data, invoice_ref=None):
    if data.get("invoice_type") == "general_insurance":
        return _build_general_insurance_invoice_docx(data)
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    from pathlib import Path
    template_path = Path(app.root_path) / "templates" / "digital_tax_invoice_template.docx"
    doc = Document(str(template_path))
    replacements = {
        "(CETTP FILL THE INSURED NAME)": data["insured_name"],
        "CETTP FILL ADDRESS": data["address"],
        "CETTP FILL THE CUSTOMER ID": data["customer_id"],
        "CETTP FILL THE VRN": data.get("vrn") or "—",
        "(CETTP FILL IN A REFERENCE OF THE INVOICE)": data["reference"],
        "CETTP FILL IN AGENT": data.get("agent") or "—",
        "CETTP FILL IN COVER": data["cover_type"],
        "(CETTP FILL IN DEBIT NOTE NUMBER)": data["debit_note"],
        "(CETTP FILL IN MANAGER NAME)": data["manager_name"],
        "Date Autodate is capture in by CETTP": data.get("prepared_date") or datetime.now().strftime("%d/%m/%Y"),
        "Name of Person prepare": data["prepared_by"],
        "CETTP": data["prepared_by"],
        "CAPTURE DATE": data.get("manager_date") or datetime.now().strftime("%d/%m/%Y"),
        "Fill in Details of the Invoice": data["description"],
        "FILL AMOUNT – VAT INCLUSIVE": _money(data["gross_amount"]),
    }
    def replace_para(paragraph):
        original = paragraph.text
        changed = original
        for old, new_value in replacements.items():
            changed = changed.replace(old, str(new_value))
        if changed != original:
            if paragraph.runs:
                paragraph.runs[0].text = changed
                for run in paragraph.runs[1:]: run.text = ""
            else: paragraph.add_run(changed)
        for run in paragraph.runs:
            run.font.highlight_color = None
    for para in doc.paragraphs: replace_para(para)
    # Normalize the invoice heading so legacy tab stops cannot split TAX and INVOICE.
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    for para in doc.paragraphs:
        normalized_heading = " ".join(para.text.upper().split())
        if normalized_heading == "TAX INVOICE":
            para.clear()
            para.style = doc.styles["Normal"]
            para.paragraph_format.tab_stops.clear_all()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            heading = para.add_run("TAX INVOICE")
            heading.bold = True
            heading.font.size = Pt(16)
            para.paragraph_format.space_before = Pt(2)
            para.paragraph_format.space_after = Pt(4)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs: replace_para(para)
    # Preserve BOTH premium calculation sections from the supplied Britam template.
    # The 0% and 18% rows are alternative calculations, not duplicate rows to delete.
    # Populate each row with its own VAT calculation while the selected VAT rate
    # controls the Total Premium figure and the final invoice's applicable amount.
    if doc.tables:
        table = doc.tables[0]
        if len(table.rows) >= 3:
            net_amount = Decimal(str(data["net_amount"]))
            selected_rate = Decimal(str(data["vat_rate"]))
            # Both premium-detail blocks must reflect the VAT rate selected by the Initiator.
            # The template intentionally repeats the same three-line calculation twice.
            row_vat = (net_amount * selected_rate / Decimal("100")).quantize(Decimal("0.01"))
            row_gross = net_amount + row_vat
            for row_index in (1, 2):
                amount_lines = (
                    f"{_money(net_amount)}\n"
                    f"{_money(row_vat)}\n"
                    f"{_money(row_gross)}"
                )
                label_cell = table.rows[row_index].cells[0]
                for label_para in label_cell.paragraphs:
                    label_text = label_para.text
                    updated_label = label_text.replace("VAT (0%)", f"VAT ({selected_rate}%)")
                    updated_label = updated_label.replace("VAT (18%) TZS", f"VAT ({selected_rate}%)")
                    updated_label = updated_label.replace("Gross Premium (TZS)", "Gross Premium")
                    if updated_label != label_text:
                        if label_para.runs:
                            label_para.runs[0].text = updated_label
                            for extra_run in label_para.runs[1:]:
                                extra_run.text = ""
                        else:
                            label_para.add_run(updated_label)
                cell = table.rows[row_index].cells[-1]
                cell.text = amount_lines
                from docx.enum.text import WD_ALIGN_PARAGRAPH
                from docx.shared import RGBColor, Pt
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    para.paragraph_format.space_before = Pt(0)
                    para.paragraph_format.space_after = Pt(0)
                    for run in para.runs:
                        run.font.highlight_color = None
                        run.font.color.rgb = RGBColor(0, 0, 0)
                # Retain the template's original row labels and styling.
            # The top Total Premium must agree with the VAT rate selected by the Initiator.
            total_gross = net_amount + (net_amount * selected_rate / Decimal("100")).quantize(Decimal("0.01"))
            total_cell = table.rows[0].cells[-1]
            total_cell.text = _money(total_gross)
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
            from docx.shared import RGBColor, Pt
            # The template places the "Total Premium" label at the bottom of
            # the left cell. Vertically align the amount to the same baseline,
            # while keeping it right-aligned within the amount column.
            total_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
            for para in total_cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.line_spacing = 1.0
                for run in para.runs:
                    run.font.highlight_color = None
                    run.font.color.rgb = RGBColor(0, 0, 0)
    # Keep the generated invoice compact and on a single A4 page.
    from docx.shared import Inches, Pt
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    for section in doc.sections:
        section.top_margin = Inches(0.48)
        section.bottom_margin = Inches(0.32)
        section.left_margin = Inches(0.42)
        section.right_margin = Inches(0.42)
    # Remove empty body paragraphs (including the blank line between address and Customer ID).
    for paragraph in list(doc.paragraphs):
        has_drawing = bool(paragraph._p.xpath('.//w:drawing') or paragraph._p.xpath('.//w:pict'))
        if not paragraph.text.strip() and not has_drawing:
            paragraph._element.getparent().remove(paragraph._element)
        else:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
    for tbl in doc.tables:
        for row in tbl.rows:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn('w:cantSplit')) is None:
                tr_pr.append(OxmlElement('w:cantSplit'))
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.space_before = Pt(0)
                    para.paragraph_format.space_after = Pt(0)
                    para.paragraph_format.line_spacing = 1.0
    # Remove the unused empty trailing table in the supplied template; it can force a blank second page.
    for tbl in list(doc.tables[1:]):
        if not any(cell.text.strip() for row in tbl.rows for cell in row.cells) and not tbl._tbl.xpath('.//w:drawing'):
            tbl._element.getparent().remove(tbl._element)
    out = BytesIO(); doc.save(out); out.seek(0)
    return out.getvalue()


def _build_processed_digital_invoice_docx(original_data, verification_code, receipt_time):
    """Embed TRA verification details and QR at the designated bottom of the invoice."""
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.text.paragraph import Paragraph
    from docx.oxml import OxmlElement
    from io import BytesIO
    doc = Document(BytesIO(original_data))
    verification_url = make_verification_url(verification_code, receipt_time)
    qr_buffer = make_qr_image(verification_url)

    # Clear any legacy EFD block from the bank-details cell; the QR belongs below the invoice.
    if doc.tables and len(doc.tables[0].rows) >= 7:
        footer_cell = doc.tables[0].rows[-1].cells[-1]
        footer_cell.text = ""

    # The supplied processed-invoice example marks the intended position immediately
    # after "Exchange Rate =1", at the bottom of the tax invoice.
    anchor = next((p for p in doc.paragraphs if "Exchange Rate" in p.text), None)
    if anchor is not None:
        p_xml = OxmlElement("w:p")
        anchor._p.addnext(p_xml)
        efd_para = Paragraph(p_xml, anchor._parent)
    else:
        # General Insurance's supplied layout ends with a bank-details table rather than
        # the Medical template's Exchange Rate paragraph. Append the same EFD block below it.
        efd_para = doc.add_paragraph()
    efd_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    efd_para.paragraph_format.space_before = Pt(1)
    efd_para.paragraph_format.space_after = Pt(0)
    efd_para.paragraph_format.keep_together = True

    title = efd_para.add_run("EFD DETAILS\n")
    title.bold = True
    title.font.size = Pt(7)
    details = efd_para.add_run(f"Code: {verification_code}    Time: {receipt_time}\n")
    details.font.size = Pt(6)
    qr_buffer.seek(0)
    efd_para.add_run().add_picture(qr_buffer, width=Inches(0.58))

    for section in doc.sections:
        section.top_margin = Inches(0.48)
        section.bottom_margin = Inches(0.25)
        section.left_margin = Inches(0.42)
        section.right_margin = Inches(0.42)
    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out.getvalue(), verification_url


@app.route("/efd-requests/digital/new", methods=["GET"])
def efd_request_digital_form():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    return render_template("efd_request_digital_form.html", actor_name=session.get("actor_name", ""))


@app.route("/efd-requests/digital/general/new", methods=["GET"])
def efd_request_digital_general_form():
    if session.get("role") != "initiator":
        return redirect(url_for("home"))
    return render_template("efd_request_digital_general_form.html", actor_name=session.get("actor_name", ""))


@app.route("/efd-requests/digital/preview", methods=["POST"])
def efd_request_digital_preview():
    if session.get("role") != "initiator": abort(403)
    try:
        invoice_type = (request.form.get("invoice_type") or "medical").strip().lower()
        data = (_general_insurance_invoice_payload(request.form) if invoice_type == "general_insurance"
                else _digital_invoice_payload(request.form))
        data["invoice_type"] = "general_insurance" if invoice_type == "general_insurance" else "medical"
    except ValueError as exc:
        flash(str(exc), "warning")
        if (request.form.get("invoice_type") or "medical").strip().lower() == "general_insurance":
            return redirect(url_for("efd_request_digital_general_form"))
        return redirect(url_for("efd_request_digital_form"))
    import json, base64
    session["digital_invoice_draft"] = {k: str(v) if isinstance(v, Decimal) else v for k, v in data.items()}
    return render_template("digital_invoice_preview.html", data=data, invoice_type=data.get("invoice_type", "medical"))


@app.route("/efd-requests/digital/preview.docx")
def efd_request_digital_preview_docx():
    if session.get("role") != "initiator": abort(403)
    import json
    data = session.get("digital_invoice_draft")
    if not data: abort(404)
    for key in ("net_amount", "vat_amount", "gross_amount"): data[key] = Decimal(data[key])
    preview_name = ("General_Insurance_Tax_Invoice_Preview.docx" if data.get("invoice_type") == "general_insurance"
                    else "Medical_Digital_Tax_Invoice_Preview.docx")
    return send_file(BytesIO(_build_digital_invoice_docx(data)), as_attachment=True,
                     download_name=preview_name,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/efd-requests/digital/submit", methods=["POST"])
def efd_request_digital_submit():
    if session.get("role") != "initiator": abort(403)
    import json
    data = session.get("digital_invoice_draft")
    if not data: abort(400)
    for key in ("net_amount", "vat_amount", "gross_amount"): data[key] = Decimal(data[key])
    generated = _build_digital_invoice_docx(data)
    email = _initiator_email()
    item = EFDInvoiceRequest(reference=_efd_request_ref(), requester_email=email,
        requester_name=session.get("actor_name", email), supplier_name=data["insured_name"],
        purpose=data.get("description") or data.get("cover_type") or "Digital Tax Invoice", original_filename=("General_Insurance_Tax_Invoice.docx" if data.get("invoice_type") == "general_insurance" else "Medical_Digital_Tax_Invoice.docx"),
        original_file_data=generated, status="Draft")
    db.session.add(item); db.session.flush()
    db.session.add(DigitalTaxInvoice(request_id=item.id, invoice_data=json.dumps({k: str(v) if isinstance(v, Decimal) else v for k,v in data.items()}), vat_rate=data["vat_rate"]))
    db.session.commit()
    session.pop("digital_invoice_draft", None)
    return redirect(url_for("efd_request_digital_confirm", request_id=item.id))


@app.route("/efd-requests/<int:request_id>/digital-confirm", methods=["GET", "POST"])
def efd_request_digital_confirm(request_id):
    if session.get("role") not in ("initiator", "tax", "admin"): abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if session.get("role") == "initiator" and item.requester_email != _initiator_email(): abort(403)
    invoice = DigitalTaxInvoice.query.filter_by(request_id=item.id).first_or_404()
    import json
    data = json.loads(invoice.invoice_data)
    if request.method == "POST":
        if session.get("role") != "initiator" or item.status != "Draft": abort(403)
        item.status = "Pending"; item.updated_at = datetime.utcnow()
        db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference, actor=_initiator_email(), action="Digital invoice confirmed and submitted", comment=f"VAT rate: {invoice.vat_rate}%"))
        db.session.commit()
        subject = f"New digital tax invoice request: {item.reference}"
        body = f"A digital tax invoice is awaiting Tax Compliance processing.\n\nReference: {item.reference}\nInsured: {item.supplier_name}\nVAT rate: {invoice.vat_rate}%\nRequester: {item.requester_email}\n\nPlease log in to CETTP Tax Compliance Workplace."
        ok, err = _central_send_email("efd_invoice_requests", "request_submitted", subject, body, recipients=(_notification_recipients() or ["faugusti@britam.co.tz"]), reference_id=item.id)
        flash("Digital invoice submitted for Tax Compliance processing." + (" Tax Compliance was notified." if ok else f" Email notification failed: {err}"), "success" if ok else "warning")
        return redirect(url_for("efd_request_my"))
    return render_template("digital_invoice_confirm.html", item=item, data=data, vat_rate=invoice.vat_rate)


@app.route("/efd-requests/manual/duplicate-check", methods=["GET"])
def efd_request_manual_duplicate_check():
    if session.get("role") != "initiator": abort(403)
    customer = re.sub(r"\s+", " ", (request.args.get("customer") or "").strip()).casefold()
    description = re.sub(r"\s+", " ", (request.args.get("description") or "").strip()).casefold()
    if not customer or not description:
        return jsonify({"matches": []})
    existing = (EFDInvoiceRequest.query
                .filter(EFDInvoiceRequest.status.notin_(["Rejected", "Cancelled", "Deleted", "Draft"]))
                .order_by(EFDInvoiceRequest.created_at.desc()).all())
    matches = []
    for candidate in existing:
        if DigitalTaxInvoice.query.filter_by(request_id=candidate.id).first():
            continue
        norm_customer = re.sub(r"\s+", " ", (candidate.supplier_name or "").strip()).casefold()
        norm_description = re.sub(r"\s+", " ", (candidate.purpose or "").strip()).casefold()
        if norm_customer == customer and norm_description == description:
            matches.append({"reference": candidate.reference,
                            "submitted": candidate.created_at.strftime("%d %b %Y %H:%M"),
                            "status": candidate.status})
    return jsonify({"matches": matches[:10]})

@app.route("/efd-requests/my")
def efd_request_my():
    if session.get("role") != "initiator": return redirect(url_for("home"))
    rows=EFDInvoiceRequest.query.filter_by(requester_email=_initiator_email()).order_by(EFDInvoiceRequest.created_at.desc()).all()
    return render_template("efd_request_my.html", requests=rows)

@app.route("/efd-requests/workplace")
def efd_request_workplace():
    if session.get("role") not in ("tax", "admin"): return redirect(url_for("home"))
    rows=EFDInvoiceRequest.query.filter(EFDInvoiceRequest.status.notin_(["Deleted", "Draft"])).order_by(EFDInvoiceRequest.created_at.desc()).all()
    return render_template("efd_request_workplace.html", requests=rows)


@app.route("/efd-requests/<int:request_id>/start-review", methods=["POST"])
def efd_request_start_review(request_id):
    if session.get("role") not in ("tax", "admin"):
        abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    # Backward compatibility: older manual EFD requests may carry legacy status
    # labels. If the original upload is present and no processed document exists,
    # keep the existing request/reference and allow Tax Compliance to review it.
    is_manual = DigitalTaxInvoice.query.filter_by(request_id=item.id).first() is None
    is_unprocessed_manual = bool(is_manual and item.original_file_data and not item.processed_file_data
                                 and item.status not in ("Completed", "Rejected", "Cancelled", "Deleted", "Draft"))
    if item.status not in ("Pending", "Resubmitted") and not is_unprocessed_manual:
        flash("Only submitted or unprocessed manual invoice requests can be moved into review.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    old_status = item.status
    item.status = "Under Review"
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference,
        actor=session.get("actor_name", "Tax Compliance"), action="Review commenced", comment=f"Status: {old_status} → Under Review"))
    db.session.commit()
    flash("Invoice request marked Under Review.", "success")
    return redirect(url_for("efd_request_detail", request_id=item.id))


@app.route("/efd-requests/<int:request_id>/start-processing", methods=["POST"])
def efd_request_start_processing(request_id):
    if session.get("role") not in ("tax", "admin"):
        abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.status != "Under Review":
        flash("Start review before moving this request into processing.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    item.status = "Processing"
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference,
        actor=session.get("actor_name", "Tax Compliance"), action="Invoice processing commenced", comment="Status: Under Review → Processing"))
    db.session.commit()
    flash("Invoice request marked Processing.", "success")
    return redirect(url_for("efd_request_detail", request_id=item.id))


@app.route("/efd-requests/<int:request_id>/request-reprocess", methods=["POST"])
def efd_request_request_reprocess(request_id):
    """Let the original initiator send a completed invoice back to Tax Compliance."""
    if session.get("role") != "initiator": abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.requester_email != _initiator_email(): abort(403)
    has_returned_invoice = bool(item.processed_file_data or (item.verification_code and item.original_file_data))
    if item.status != "Completed" or not has_returned_invoice:
        flash("Only a completed invoice with an available invoice attachment can be sent for correction.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    comment = (request.form.get("comment") or "").strip()
    if not comment:
        flash("Please explain what needs to be corrected before resubmitting to Tax Compliance.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    item.status = "Correction Requested"
    item.tax_notes = "Initiator correction request: " + comment
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference,
        actor=_initiator_email(), action="Initiator requested EFD correction and reprocessing", comment=comment))
    db.session.commit()
    subject = f"EFD correction awaiting admin: {item.reference}"
    body = (f"An initiator has requested correction of a processed EFD invoice.\n\n"
            f"Reference: {item.reference}\nCustomer: {item.supplier_name}\n"
            f"Initiator: {item.requester_email}\nCorrection required: {comment}\n\n"
            "Administrator action is required to reprocess this invoice. The original request reference and invoice data have been retained.")
    ok, err = _central_send_email("efd_invoice_requests", "correction_requested", subject, body,
        recipients=(_notification_recipients() or ["faugusti@britam.co.tz"]), reference_id=item.id)
    flash("Correction request sent to the administrator." + (" Notification sent." if ok else f" Email failed: {err}"), "success" if ok else "warning")
    return redirect(url_for("efd_request_my"))

@app.route("/efd-requests/<int:request_id>")
def efd_request_detail(request_id):
    if session.get("role") not in ("tax", "admin", "initiator"): return redirect(url_for("home"))
    item=EFDInvoiceRequest.query.get_or_404(request_id)
    if session.get("role") == "initiator" and item.requester_email != _initiator_email(): abort(403)
    preview=[]
    try:
        from docx import Document
        doc=Document(BytesIO(item.original_file_data))
        preview.extend(p.text for p in doc.paragraphs if p.text.strip())
        for table in doc.tables:
            for row in table.rows:
                preview.append(" | ".join(cell.text.strip() for cell in row.cells))
    except Exception:
        preview=["Inline preview unavailable for this Word format; use the open/view link."]
    digital_invoice = DigitalTaxInvoice.query.filter_by(request_id=item.id).first()
    return render_template("efd_request_detail.html", item=item, original_preview=preview, digital_invoice=digital_invoice, current_role=session.get("role"))

@app.route("/efd-requests/<int:request_id>/return", methods=["POST"])
def efd_request_return(request_id):
    if session.get("role") not in ("tax", "admin"): abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.status in ("Completed", "Rejected", "Deleted"):
        flash("This request cannot be returned in its current status.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    comment = request.form.get("comment", "").strip()
    if not comment:
        flash("A return comment is required.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    item.status = "Returned for Amendment"
    item.tax_notes = comment
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference, actor=session.get("actor_name", "Tax Compliance"), action="Returned for amendment", comment=comment))
    db.session.commit()
    subject = f"EFD request returned for amendment: {item.reference}"
    body = f"Your EFD invoice request was returned for amendment.\n\nRequest: {item.reference}\nCustomer: {item.supplier_name}\nComment from Tax Compliance: {comment}\n\nPlease log in to CETTP, amend the request and resubmit it."
    ok, err = _central_send_email("efd_invoice_requests", "request_returned", subject, body, recipients=[item.requester_email], reference_id=item.id)
    flash("Request returned to initiator for amendment." + (" Notification email sent." if ok else f" Email notification failed: {err}"), "success" if ok else "warning")
    return redirect(url_for("efd_request_detail", request_id=item.id))

@app.route("/efd-requests/<int:request_id>/reject", methods=["POST"])
def efd_request_reject(request_id):
    if session.get("role") not in ("tax", "admin"): abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.status in ("Completed", "Rejected", "Deleted"):
        flash("This request cannot be rejected in its current status.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    comment = request.form.get("comment", "").strip()
    if not comment:
        flash("A rejection comment is required.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    item.status = "Rejected"
    item.tax_notes = comment
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference, actor=session.get("actor_name", "Tax Compliance"), action="Rejected", comment=comment))
    db.session.commit()
    subject = f"EFD request rejected: {item.reference}"
    body = f"Your EFD invoice request has been rejected.\n\nRequest: {item.reference}\nCustomer: {item.supplier_name}\nReason: {comment}\n\nIf this request is still required, please submit a new request with the correct information."
    ok, err = _central_send_email("efd_invoice_requests", "request_rejected", subject, body, recipients=[item.requester_email], reference_id=item.id)
    flash("Request rejected." + (" Notification email sent." if ok else f" Email notification failed: {err}"), "success" if ok else "warning")
    return redirect(url_for("efd_request_detail", request_id=item.id))

@app.route("/efd-requests/<int:request_id>/delete", methods=["POST"])
def efd_request_delete(request_id):
    # Tax Compliance and Admin may permanently purge a request, including
    # completed requests. Initiators are denied server-side regardless of UI.
    if session.get("role") not in ("tax", "admin"):
        abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    request_ref = item.reference
    request_pk = item.id
    try:
        # Remove all application-level records directly tied to this request.
        EFDRequestAudit.query.filter_by(request_id=request_pk).delete(synchronize_session=False)
        PortalEmailLog.query.filter_by(module="efd_invoice_requests", reference_id=request_pk).delete(synchronize_session=False)
        DigitalTaxInvoice.query.filter_by(request_id=request_pk).delete(synchronize_session=False)
        # Original and processed invoice attachments are binary columns on the
        # request itself; deleting the row removes both in the same transaction.
        db.session.delete(item)
        db.session.commit()
    except Exception:
        db.session.rollback()
        raise
    flash(f"Request {request_ref} and its EFD portal records were permanently deleted.", "success")
    return redirect(url_for("efd_request_workplace"))

@app.route("/efd-requests/<int:request_id>/amend", methods=["POST"])
def efd_request_amend(request_id):
    if session.get("role") != "initiator": abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.requester_email != _initiator_email(): abort(403)
    if item.status != "Returned for Amendment":
        flash("Only requests returned for amendment can be edited and resubmitted.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    customer = request.form.get("customer_name", "").strip()
    upload = request.files.get("invoice_file")
    if not customer:
        flash("Customer name is required.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    replacement_data = None
    replacement_name = None
    if upload and upload.filename:
        replacement_name = secure_filename(upload.filename)
        ext = replacement_name.rsplit(".", 1)[-1].lower() if "." in replacement_name else ""
        replacement_data = upload.read(EFD_REQUEST_MAX_BYTES + 1)
        if ext not in EFD_REQUEST_ALLOWED or len(replacement_data) > EFD_REQUEST_MAX_BYTES:
            flash("Attach a Word document (.doc or .docx) up to 15 MB.", "danger")
            return redirect(url_for("efd_request_detail", request_id=item.id))
    old_status = item.status
    item.supplier_name = customer
    if replacement_data is not None:
        item.original_filename = replacement_name
        item.original_file_data = replacement_data
    item.status = "Resubmitted"
    item.tax_notes = None
    item.updated_at = datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference, actor=_initiator_email(), action="Amended and resubmitted", comment=f"Prior status: {old_status}; attachment replaced: {'yes' if replacement_data is not None else 'no'}"))
    db.session.commit()
    subject = f"EFD request resubmitted: {item.reference}"
    body = f"An amended EFD invoice request has been resubmitted for review.\n\nRequest: {item.reference}\nCustomer: {item.supplier_name}\nInitiator: {item.requester_email}\n\nPlease log in to CETTP Tax Compliance Workplace to review."
    ok, err = _central_send_email("efd_invoice_requests", "request_resubmitted", subject, body, recipients=(_notification_recipients() or ["faugusti@britam.co.tz"]), reference_id=item.id)
    flash("Request amended and resubmitted." + (" Tax Compliance was notified." if ok else f" Notification email failed: {err}"), "success" if ok else "warning")
    return redirect(url_for("efd_request_my"))

@app.route("/efd-requests/<int:request_id>/original")
def efd_request_original(request_id):
    if session.get("role") not in ("tax", "admin", "initiator"): abort(403)
    item=EFDInvoiceRequest.query.get_or_404(request_id)
    if session.get("role") == "initiator" and item.requester_email != _initiator_email(): abort(403)
    return send_file(BytesIO(item.original_file_data), download_name=item.original_filename, as_attachment=False)

@app.route("/efd-requests/<int:request_id>/processed")
def efd_request_processed(request_id):
    if session.get("role") not in ("tax", "admin", "initiator"): abort(403)
    item=EFDInvoiceRequest.query.get_or_404(request_id)
    if session.get("role") == "initiator" and item.requester_email != _initiator_email(): abort(403)
    # Never label or serve the original upload as a processed invoice.
    data = item.processed_file_data
    filename = item.processed_filename or item.original_filename or "processed_invoice.docx"
    if not data: abort(404)
    return send_file(BytesIO(data), download_name=filename, as_attachment=True)

@app.route("/efd-requests/<int:request_id>/process", methods=["POST"])
def efd_request_process(request_id):
    role = session.get("role")
    if role not in ("tax", "admin"):
        abort(403)
    # CETTP deliberately keeps administrators in the legacy "tax" workspace role;
    # their separate is_admin session flag is the authoritative admin permission.
    is_admin = (role == "admin" or bool(session.get("is_admin")))
    item=EFDInvoiceRequest.query.get_or_404(request_id)
    is_correction = item.status == "Correction Requested"
    # Only an administrator may reprocess a completed EFD invoice returned by its initiator.
    if is_correction and not is_admin:
        abort(403)
    if item.status in ("Completed", "Rejected", "Deleted") and not is_correction:
        flash("This invoice cannot be processed in its current status.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    code=(request.form.get("verification_code", "") or "").strip()
    raw_receipt=(request.form.get("receipt_time", "") or "").strip()
    digital_invoice = DigitalTaxInvoice.query.filter_by(request_id=item.id).first()
    processed=request.files.get("processed_file")

    if not code or not raw_receipt:
        flash("Enter the TRA verification code and receipt time.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    try:
        receipt = normalize_time(raw_receipt)
    except ValueError as exc:
        flash(str(exc), "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))
    raw_verification_date = (request.form.get("verification_date") or "").strip()
    try:
        verification_date = datetime.strptime(raw_verification_date, "%Y-%m-%d").date() if raw_verification_date else datetime.utcnow().date()
        verified_at = datetime.combine(verification_date, datetime.strptime(receipt, "%H:%M:%S").time())
    except ValueError:
        flash("Enter a valid verification date and receipt time.", "warning")
        return redirect(url_for("efd_request_detail", request_id=item.id))

    if digital_invoice:
        # Digital invoices already exist in CETTP; generate the final Word document and QR internally.
        try:
            data, verification_url = _build_processed_digital_invoice_docx(
                item.original_file_data, code, receipt)
        except Exception as exc:
            app.logger.exception("Unable to generate processed digital invoice %s", item.reference)
            flash(f"Could not generate the processed digital invoice: {exc}", "danger")
            return redirect(url_for("efd_request_detail", request_id=item.id))
        # Use the insured/customer name in the download filename for easy identification.
        customer_label = re.sub(r"\s+", " ", (item.supplier_name or "Customer").strip())
        customer_label = re.sub(r'[\\/:*?"<>|]+', "", customer_label).strip(" .") or "Customer"
        fname = f"{customer_label} processed invoice.docx"
        item.processed_filename = fname
        item.processed_file_data = data
        action_comment = f"Digital invoice processed internally; receipt time {receipt}; verification URL {verification_url}"
    else:
        # Generate from the original bytes already retained in CETTP.
        try:
            processed_data, verification_url = _build_processed_manual_invoice_docx(
                item.original_file_data, item.original_filename, code, receipt
            )
            processed_name = _processed_invoice_filename(item.original_filename)
            item.processed_filename = processed_name
            item.processed_file_data = processed_data
            action_comment = (
                f"Manual invoice processed; original retained; processed file {processed_name}; "
                f"receipt time {receipt}; verification URL {verification_url}"
            )
        except Exception as exc:
            db.session.rollback()
            app.logger.exception("Unable to generate processed manual EFD invoice %s", item.reference)
            flash(f"Could not generate the processed invoice: {exc}", "danger")
            return redirect(url_for("efd_request_detail", request_id=item.id))

    item.verification_code=code
    item.receipt_time=receipt
    item.verified_at=verified_at
    item.status="Completed"
    item.updated_at=datetime.utcnow()
    db.session.add(EFDRequestAudit(request_id=item.id, reference=item.reference,
        actor=session.get("actor_name", "Administrator" if is_correction else "Tax Compliance"),
        action=("EFD invoice corrected and reprocessed by administrator" if is_correction else "Invoice processed"),
        comment=action_comment))
    db.session.commit()
    subject=(f"CETTP – Your corrected EFD invoice is ready | {item.reference}" if is_correction
             else f"CETTP – Your EFD Invoice Has Been Processed | {item.reference}")
    initiator_portal_url = url_for("efd_request_my", _external=True)
    is_manual = digital_invoice is None
    body=((f"The administrator has corrected and reprocessed your EFD invoice.\n\n"
           if is_correction else ("Your manual invoice has been processed by Tax Compliance. The processed invoice with embedded TRA QR code is attached; the original remains separately available in CETTP.\n\n" if is_manual else "Your digital tax invoice has been processed by Tax Compliance.\n\n"))
          + f"Request reference: {item.reference}\nCustomer: {item.supplier_name}\n"
          + f"TRA verification code: {code}\nReceipt time: {receipt}\n"
          + f"TRA verification URL: {make_verification_url(code, receipt)}\n"
          + f"Verification date/time: {(item.verified_at or datetime.utcnow()).strftime('%d %b %Y %H:%M:%S')}\n"
          + "CETTP DOWNLOAD: Log in to your Initiator Portal, open 'My EFD Requests', find this request and select 'Download' under the Processed Invoice column.\n\n"
          + f"My EFD Requests: {initiator_portal_url}\n\n"
          + "The invoice remains available in CETTP for viewing and downloading.")
    email_attachments = ([(item.processed_filename or "Processed EFD invoice.docx", item.processed_file_data,
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document")]
                         if item.processed_file_data else None)
    email_ok, email_error = _central_send_email("efd_invoice_requests",
        "correction_reprocessed" if is_correction else "request_processed", subject, body,
        recipients=[item.requester_email], reference_id=item.id, attachments=email_attachments)
    if email_ok:
        flash("Corrected invoice reprocessed. The revised invoice was emailed to the initiator." if is_correction else "Invoice processed and emailed to the initiator.", "success")
    else:
        flash(f"Invoice saved, but the email to {item.requester_email} failed: {email_error}", "danger")
    return redirect(url_for("efd_request_detail", request_id=item.id))

@app.route("/efd-requests/<int:request_id>/retry-email", methods=["POST"])
def efd_request_retry_email(request_id):
    if session.get("role") not in ("tax", "admin"):
        abort(403)
    item = EFDInvoiceRequest.query.get_or_404(request_id)
    if item.status == "Correction Requested" and not (session.get("role") == "admin" or session.get("is_admin")):
        abort(403)
    if item.processed_file_data or (item.verification_code and not DigitalTaxInvoice.query.filter_by(request_id=item.id).first()):
        is_correction = item.status == "Correction Requested"
        subject = (f"Your corrected EFD invoice is ready: {item.reference}" if is_correction
                   else f"Your EFD invoice request has been processed: {item.reference}")
        initiator_portal_url = url_for("efd_request_my", _external=True)
        is_manual = not DigitalTaxInvoice.query.filter_by(request_id=item.id).first()
        body = ((f"Your corrected EFD invoice has been reprocessed.\n\n" if is_correction else
                 ("Your manual invoice has been processed. The original attachment is retained in CETTP.\n\n" if is_manual else "Your digital tax invoice has been processed by Tax Compliance.\n\n"))
                + f"Request reference: {item.reference}\nCustomer: {item.supplier_name}\n"
                + f"TRA verification code: {item.verification_code or '—'}\n"
                + f"Receipt time: {item.receipt_time or '—'}\n"
                + (f"TRA verification URL: {make_verification_url(item.verification_code, item.receipt_time)}\n" if item.verification_code and item.receipt_time else "")
                + f"Verification date/time: {item.verified_at.strftime('%d %b %Y %H:%M:%S') if item.verified_at else item.receipt_time or '—'}\n\n"
                + "CETTP DOWNLOAD: Log in to your Initiator Portal, open 'My EFD Requests', find this request "
                + "and select 'View / Download' under the Invoice column.\n\n"
                + f"My EFD Requests: {initiator_portal_url}\n\n"
                + "The invoice remains available in CETTP for future download.")
        event_key = "correction_reprocessed_retry" if is_correction else "request_processed_retry"
        recipients = [item.requester_email]
    else:
        subject = f"New EFD invoice request: {item.reference}"
        body = (f"A new EFD invoice request is awaiting Tax Compliance review.\\n\\n"
                f"Request: {item.reference}\\nCustomer: {item.supplier_name}\\n"
                f"Requester: {item.requester_email}\\nOpen the CETTP Tax Compliance Workplace.")
        event_key = "request_submitted_retry"
        recipients = ["faugusti@britam.co.tz"]
    retry_attachments = ([(item.processed_filename or "Processed EFD invoice.docx", item.processed_file_data,
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document")]
                         if item.processed_file_data and recipients == [item.requester_email] else None)
    ok, error = _central_send_email("efd_invoice_requests", event_key, subject, body,
        recipients=recipients, reference_id=item.id, attachments=retry_attachments)
    flash("Completion email sent successfully." if ok else f"Email retry failed: {error}",
          "success" if ok else "danger")
    return redirect(url_for("efd_request_detail", request_id=item.id))


# Tax Compliance Calendar & Monitoring
# ---------------------------------------------------------------------------
TAX_DEADLINE_STATUSES = ["Upcoming", "In Progress", "Pending Review", "Filed - Payment Pending", "Completed", "Not Applicable"]
TAX_DEADLINE_TYPES = ["TRA VAT", "ZRA VAT", "VAT", "PAYE", "SDL", "WHT", "Corporate Income Tax", "Tax Audit", "Tax Objection", "Tax Appeal", "Demand Notice", "TRA Verification", "Transfer Pricing", "Insurance Regulatory", "Other"]
TAX_DEADLINE_ACTIVITIES = ["Filing", "Payment", "Notification received", "Information request", "Response to information request", "Response to audit findings", "Exit meeting", "Objection filing", "Appeal filing", "Demand notice response", "Hearing", "Follow-up", "Other milestone"]
RECURRING_DEADLINE_OWNER = "SYSTEM - RECURRING SCHEDULE"
TAX_DEADLINE_EXTENSIONS = {"pdf", "png", "jpg", "jpeg", "xlsx", "xls", "doc", "docx", "csv"}

def _month_label(year, month):
    return date(year, month, 1).strftime("%B %Y")


def _ensure_recurring_tax_deadlines():
    """Create the configured monthly/annual schedule once; officers update each generated record."""
    today = date.today()
    start_year = today.year
    end_year = today.year + 1
    for year in range(start_year, end_year + 1):
        for month in range(1, 13):
            due_month = date(year, month, 1)
            prior_month = 12 if month == 1 else month - 1
            prior_year = year - 1 if month == 1 else year
            period = _month_label(prior_year, prior_month)
            monthly = [("WHT", 7), ("PAYE", 7), ("SDL", 7), ("TRA VAT", 20), ("ZRA VAT", 20)]
            for tax_type, day in monthly:
                due = date(year, month, day)
                obligation = f"{tax_type} Return"
                # Upgrade V2.5 generic recurring VAT records to TRA VAT; ZRA VAT is generated separately.
                if tax_type == "TRA VAT":
                    legacy_vat = TaxDeadline.query.filter_by(obligation="VAT Return", tax_type="VAT", activity="Filing", period=period, due_date=due, created_by=RECURRING_DEADLINE_OWNER).first()
                    if legacy_vat:
                        legacy_vat.obligation = "TRA VAT Return"
                        legacy_vat.tax_type = "TRA VAT"
                exists = TaxDeadline.query.filter_by(obligation=obligation, tax_type=tax_type,
                    activity="Filing", period=period, due_date=due,
                    created_by=RECURRING_DEADLINE_OWNER).first()
                if not exists:
                    db.session.add(TaxDeadline(obligation=obligation, tax_type=tax_type,
                        activity="Filing", period=period, due_date=due,
                        status="Upcoming", created_by=RECURRING_DEADLINE_OWNER,
                        notes="System-generated recurring deadline. Update status and attach filing/payment evidence."))
        # Annual corporate income tax return and provisional return.
        annual_items = [
            ("Corporate Income Tax - Annual Return", "Corporate Income Tax", "Filing", date(year, 6, 30), f"Year {year - 1}"),
            ("Corporate Income Tax - Provisional Return", "Corporate Income Tax", "Filing", date(year, 3, 31), f"Year {year}"),
        ]
        for quarter, due in [("Q1", date(year, 3, 31)), ("Q2", date(year, 6, 30)), ("Q3", date(year, 9, 30)), ("Q4", date(year, 12, 31))]:
            annual_items.append((f"Corporate Income Tax - Instalment ({quarter})", "Corporate Income Tax", "Payment", due, f"{year} {quarter}"))
        for obligation, tax_type, activity, due, period in annual_items:
            exists = TaxDeadline.query.filter_by(obligation=obligation, tax_type=tax_type,
                activity=activity, period=period, due_date=due,
                created_by=RECURRING_DEADLINE_OWNER).first()
            if not exists:
                db.session.add(TaxDeadline(obligation=obligation, tax_type=tax_type,
                    activity=activity, period=period, due_date=due, status="Upcoming",
                    created_by=RECURRING_DEADLINE_OWNER,
                    notes="System-generated recurring deadline. Confirm statutory applicability and update status/evidence."))
    db.session.commit()


def _tax_calendar_required():
    if session.get("role") not in ("tax", "admin"):
        return False
    return True

def _deadline_audit(item, action, details=""):
    db.session.add(TaxDeadlineAudit(deadline_id=item.id, actor=(session.get("actor_name") or "Tax Compliance")[:120], action=action, details=details[:4000]))

def _deadline_status(item, today=None):
    today = today or date.today()
    if item.status not in ("Completed", "Not Applicable") and item.due_date < today:
        return "Overdue"
    return item.status

@app.route("/tax-calendar")
def tax_calendar():
    if not _tax_calendar_required(): return redirect(url_for("home"))
    _ensure_recurring_tax_deadlines()
    today = date.today()
    # Show one selected month at a time; default to the current month.
    try:
        selected_year = int(request.args.get("year", today.year))
        selected_month = int(request.args.get("month", today.month))
        if selected_month < 1 or selected_month > 12: raise ValueError
        month_start = date(selected_year, selected_month, 1)
    except (TypeError, ValueError):
        selected_year, selected_month = today.year, today.month
        month_start = date(selected_year, selected_month, 1)
    next_month = date(selected_year + (1 if selected_month == 12 else 0), 1 if selected_month == 12 else selected_month + 1, 1)
    prev_month = date(selected_year - (1 if selected_month == 1 else 0), 12 if selected_month == 1 else selected_month - 1, 1)
    q = TaxDeadline.query.filter(TaxDeadline.due_date >= month_start, TaxDeadline.due_date < next_month)
    selected_status = request.args.get("status", "").strip()
    selected_type = request.args.get("tax_type", "").strip()
    if selected_type: q = q.filter_by(tax_type=selected_type)
    if selected_status == "Overdue":
        q = q.filter(TaxDeadline.due_date < today, TaxDeadline.status.notin_(["Completed", "Not Applicable"]))
    elif selected_status: q = q.filter_by(status=selected_status)
    rows = q.order_by(TaxDeadline.due_date.asc(), TaxDeadline.obligation.asc()).all()
    month_rows = TaxDeadline.query.filter(TaxDeadline.due_date >= month_start, TaxDeadline.due_date < next_month).all()
    counts = {
        "upcoming": sum(1 for x in month_rows if x.due_date >= today and x.due_date <= today + timedelta(days=7) and x.status not in ("Completed", "Not Applicable")),
        "today": sum(1 for x in month_rows if x.due_date == today and x.status not in ("Completed", "Not Applicable")),
        "overdue": sum(1 for x in month_rows if x.due_date < today and x.status not in ("Completed", "Not Applicable")),
        "pending": sum(1 for x in month_rows if x.status == "Filed - Payment Pending"),
        "completed": sum(1 for x in month_rows if x.status == "Completed"),
    }
    return render_template("tax_calendar.html", deadlines=rows, counts=counts, today=today,
        statuses=TAX_DEADLINE_STATUSES, tax_types=TAX_DEADLINE_TYPES,
        selected_status=selected_status, selected_type=selected_type, deadline_status=_deadline_status,
        selected_year=selected_year, selected_month=selected_month, month_label=month_start.strftime("%B %Y"),
        prev_year=prev_month.year, prev_month=prev_month.month, next_year=next_month.year, next_month=next_month.month)

@app.route("/tax-calendar/new", methods=["GET", "POST"])
def tax_deadline_new():
    if not _tax_calendar_required(): return redirect(url_for("home"))
    if request.method == "POST":
        try:
            due = date.fromisoformat(request.form.get("due_date", ""))
        except ValueError:
            flash("Please enter a valid due date.", "danger")
            return render_template("tax_deadline_form.html", item=None, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)
        obligation = request.form.get("obligation", "").strip()
        period = request.form.get("period", "").strip()
        tax_type = request.form.get("tax_type", "Other").strip()
        activity = request.form.get("activity", "Filing").strip()
        status = request.form.get("status", "Upcoming").strip()
        if not obligation or not period or tax_type not in TAX_DEADLINE_TYPES or activity not in TAX_DEADLINE_ACTIVITIES or status not in TAX_DEADLINE_STATUSES:
            flash("Complete all required fields using the available options.", "danger")
            return render_template("tax_deadline_form.html", item=None, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)
        item = TaxDeadline(obligation=obligation[:140], tax_type=tax_type, activity=activity, period=period[:30], due_date=due,
            assigned_to=request.form.get("assigned_to", "").strip()[:120] or None, status=status,
            completed_date=(date.fromisoformat(request.form["completed_date"]) if request.form.get("completed_date") else None),
            payment_amount=(Decimal(request.form["payment_amount"]) if request.form.get("payment_amount") else None),
            control_number=request.form.get("control_number", "").strip()[:100] or None,
            notes=request.form.get("notes", "").strip(), created_by=(session.get("actor_name") or "Tax Compliance")[:120])
        db.session.add(item); db.session.flush(); _deadline_audit(item, "Created", f"Obligation created with due date {due.isoformat()}.")
        db.session.commit(); flash("Tax obligation added to the compliance calendar.", "success")
        return redirect(url_for("tax_calendar"))
    return render_template("tax_deadline_form.html", item=None, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)

@app.route("/tax-calendar/<int:deadline_id>/edit", methods=["GET", "POST"])
def tax_deadline_edit(deadline_id):
    if not _tax_calendar_required(): return redirect(url_for("home"))
    item = TaxDeadline.query.get_or_404(deadline_id)
    if request.method == "POST":
        try: due = date.fromisoformat(request.form.get("due_date", ""))
        except ValueError:
            flash("Please enter a valid due date.", "danger")
            return render_template("tax_deadline_form.html", item=item, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)
        old_due, old_status = item.due_date, item.status
        old_assignee = item.assigned_to
        if item.created_by != RECURRING_DEADLINE_OWNER:
            item.obligation=request.form.get("obligation", "").strip()[:140]
            item.tax_type=request.form.get("tax_type", "Other").strip()
            item.activity=request.form.get("activity", "Other milestone").strip()
            item.period=request.form.get("period", "").strip()[:30]
            item.due_date=due
        else:
            # Recurring statutory dates are schedule-controlled; officers update progress and evidence only.
            due = item.due_date
        item.assigned_to=request.form.get("assigned_to", "").strip()[:120] or None
        item.status=request.form.get("status", "Upcoming").strip()
        item.completed_date=date.fromisoformat(request.form["completed_date"]) if request.form.get("completed_date") else None
        item.payment_amount=Decimal(request.form["payment_amount"]) if request.form.get("payment_amount") else None
        item.control_number=request.form.get("control_number", "").strip()[:100] or None
        item.notes=request.form.get("notes", "").strip()
        if not item.obligation or not item.period or item.tax_type not in TAX_DEADLINE_TYPES or item.activity not in TAX_DEADLINE_ACTIVITIES or item.status not in TAX_DEADLINE_STATUSES:
            flash("Please check the required fields.", "danger")
            return render_template("tax_deadline_form.html", item=item, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)
        changes=[]
        if old_due != due: changes.append(f"Due date: {old_due} → {due}")
        if old_status != item.status: changes.append(f"Status: {old_status} → {item.status}")
        if old_assignee != item.assigned_to: changes.append(f"Assigned to: {old_assignee or 'Unassigned'} → {item.assigned_to or 'Unassigned'}")
        _deadline_audit(item, "Updated", "; ".join(changes) or "Obligation details updated.")
        db.session.commit(); flash("Obligation updated successfully.", "success")
        return redirect(url_for("tax_calendar_detail", deadline_id=item.id))
    return render_template("tax_deadline_form.html", item=item, tax_types=TAX_DEADLINE_TYPES, statuses=TAX_DEADLINE_STATUSES, activities=TAX_DEADLINE_ACTIVITIES)

@app.route("/tax-calendar/<int:deadline_id>/delete", methods=["POST"])
def tax_deadline_delete(deadline_id):
    if not _tax_calendar_required():
        return redirect(url_for("home"))
    item = TaxDeadline.query.get_or_404(deadline_id)
    if item.created_by == RECURRING_DEADLINE_OWNER:
        flash("System-generated recurring deadlines cannot be deleted from the calendar.", "warning")
        return redirect(url_for("tax_calendar"))
    obligation = item.obligation
    db.session.delete(item)
    db.session.commit()
    flash(f'Manual deadline "{obligation}" deleted successfully.', "success")
    return redirect(url_for("tax_calendar"))

@app.route("/tax-calendar/<int:deadline_id>")
def tax_calendar_detail(deadline_id):
    if not _tax_calendar_required(): return redirect(url_for("home"))
    item=TaxDeadline.query.get_or_404(deadline_id)
    return render_template("tax_deadline_detail.html", item=item, deadline_status=_deadline_status)

@app.route("/tax-calendar/<int:deadline_id>/attachments", methods=["POST"])
def tax_deadline_attachment(deadline_id):
    if not _tax_calendar_required(): return redirect(url_for("home"))
    item=TaxDeadline.query.get_or_404(deadline_id)
    f=request.files.get("document")
    if not f or not f.filename:
        flash("Choose a document to upload.", "warning"); return redirect(url_for("tax_calendar_detail", deadline_id=item.id))
    filename=secure_filename(f.filename)
    ext=filename.rsplit(".",1)[-1].lower() if "." in filename else ""
    data=f.read()
    if ext not in TAX_DEADLINE_EXTENSIONS or len(data)>MAX_ATTACHMENT_BYTES:
        flash("Unsupported file type or file exceeds the 12 MB limit.", "danger"); return redirect(url_for("tax_calendar_detail", deadline_id=item.id))
    db.session.add(TaxDeadlineAttachment(deadline_id=item.id, filename=filename[:255], content_type=f.mimetype or "application/octet-stream", file_size=len(data), file_data=data, uploaded_by=(session.get("actor_name") or "Tax Compliance")[:120]))
    _deadline_audit(item, "Evidence uploaded", filename)
    db.session.commit(); flash("Supporting document uploaded.", "success")
    return redirect(url_for("tax_calendar_detail", deadline_id=item.id))

@app.route("/tax-calendar/attachments/<int:attachment_id>/download")
def tax_deadline_attachment_download(attachment_id):
    if not _tax_calendar_required(): return redirect(url_for("home"))
    a=TaxDeadlineAttachment.query.get_or_404(attachment_id)
    return send_file(BytesIO(a.file_data), as_attachment=True, download_name=a.filename, mimetype=a.content_type)

@app.route("/tax-calendar/export.csv")
def tax_calendar_export():
    if not _tax_calendar_required(): return redirect(url_for("home"))
    output=io.StringIO(); writer=csv.writer(output)
    writer.writerow(["Obligation", "Tax Type", "Activity", "Period", "Due Date", "Assigned To", "Status", "Completed Date", "Payment Amount (TZS)", "Control Number", "Notes"])
    for x in TaxDeadline.query.order_by(TaxDeadline.due_date.asc()).all():
        writer.writerow([x.obligation,x.tax_type,x.activity,x.period,x.due_date,x.assigned_to or "",_deadline_status(x),x.completed_date or "",x.payment_amount or "",x.control_number or "",x.notes or ""])
    return send_file(BytesIO(output.getvalue().encode("utf-8-sig")), mimetype="text/csv", as_attachment=True, download_name=f"tax_compliance_calendar_{date.today().isoformat()}.csv")


# ---------------------------------------------------------------------------
# Investment WHT Credits – Tax Compliance Workspace
INVESTMENT_WHT_RATE = Decimal("10.00")

def _investment_local_today():
    return datetime.now(ZoneInfo("Africa/Dar_es_Salaam")).date()

INVESTMENT_WHT_TEMPLATE_HEADERS = [
    "Bank Name", "TIN Number", "Amount Invested", "Nature of Investment", "From",
    "Matured Date", "Rate", "Expected WHT (10%)", "Actual WHT remitted to TRA",
    "Confirmed Expected Interest (Optional)", "WHT Certificate Reference (Optional)",
    "WHT Certificate Date (Optional)", "Notes (Optional)",
]


def _investment_wht_calculation(principal, annual_rate, start_date, maturity_date, confirmed_interest=None):
    principal = Decimal(str(principal))
    annual_rate = Decimal(str(annual_rate))
    days = (maturity_date - start_date).days
    if days <= 0:
        raise ValueError("Matured Date must be later than the From date.")
    calculated_interest = (principal * annual_rate / Decimal("100") * Decimal(days) / Decimal("365")).quantize(Decimal("0.01"))
    taxable_interest = Decimal(str(confirmed_interest)) if confirmed_interest not in (None, "") else calculated_interest
    if taxable_interest < 0:
        raise ValueError("Confirmed expected interest cannot be negative.")
    expected_wht = (taxable_interest * INVESTMENT_WHT_RATE / Decimal("100")).quantize(Decimal("0.01"))
    return days, calculated_interest, expected_wht


def _investment_duplicate_key(bank_tin, principal, nature, start_date, maturity_date):
    raw = "|".join([str(bank_tin).strip(), str(Decimal(str(principal)).quantize(Decimal("0.01"))),
                    str(nature).strip().lower(), start_date.isoformat(), maturity_date.isoformat()])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _investment_wht_send_email(item, event_key, event_date, subject, body):
    recipients_raw = (os.environ.get("CETTP_INVESTMENT_WHT_EMAIL", "").strip() or os.environ.get("CETTP_TAX_COMPLIANCE_EMAIL", "").strip())
    recipients = [x.strip() for x in recipients_raw.replace(";", ",").split(",") if x.strip()]
    recipient_label = ", ".join(recipients) if recipients else "NOT_CONFIGURED"
    existing = InvestmentWHTEmailLog.query.filter_by(investment_id=item.id, event_key=event_key, event_date=event_date).first()
    if existing and existing.status == "sent":
        return True
    if existing is None:
        existing = InvestmentWHTEmailLog(investment_id=item.id, event_key=event_key, event_date=event_date,
            recipient=recipient_label, status="pending")
        db.session.add(existing)
        db.session.flush()
    ok, error = _central_send_email("investment_wht", event_key, subject, body, recipients=recipients, reference_id=item.id)
    existing.status = "sent" if ok else ("not_configured" if error and any(term in error.lower() for term in ("not configured", "no recipient", "incomplete")) else "failed")
    existing.sent_at = datetime.utcnow() if ok else None
    existing.error_message = error[:1900] if error else None
    db.session.commit()
    return ok


@app.route("/tax-investment-wht")
def tax_investment_wht():
    if not _tax_required(): return redirect(url_for("home"))
    rows = InvestmentWHT.query.order_by(InvestmentWHT.maturity_date.asc(), InvestmentWHT.bank_name.asc()).all()
    batches = InvestmentWHTBatch.query.order_by(InvestmentWHTBatch.uploaded_at.desc(), InvestmentWHTBatch.id.desc()).all()
    today = _investment_local_today()
    upcoming = [x for x in rows if today <= x.maturity_date <= today + timedelta(days=30)]
    matured_outstanding = [x for x in rows if x.maturity_date < today and x.outstanding_wht > 0]
    total_expected = sum((Decimal(x.expected_wht or 0) for x in rows), Decimal("0.00"))
    total_actual = sum((Decimal(x.actual_wht or 0) for x in rows), Decimal("0.00"))
    total_outstanding = sum((x.outstanding_wht for x in rows), Decimal("0.00"))
    return render_template("tax_investment_wht.html", investments=rows, batches=batches, upcoming_count=len(upcoming),
        matured_outstanding_count=len(matured_outstanding), total_expected=total_expected,
        total_actual=total_actual, total_outstanding=total_outstanding, today=today)


@app.route("/tax-investment-wht/template.xlsx")
def tax_investment_wht_template():
    if not _tax_required(): return redirect(url_for("home"))
    wb = Workbook(); ws = wb.active; ws.title = "Investment WHT Upload"
    ws.append(INVESTMENT_WHT_TEMPLATE_HEADERS)
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="123B63"); c.alignment = Alignment(wrap_text=True)
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:N{ws.max_row}"
    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(34, max(16, max(len(str(c.value or "")) for c in col) + 2))
    for row in ws.iter_rows(min_row=2):
        for idx in (5, 6, 12): row[idx-1].number_format = "yyyy-mm-dd"
        for idx in (3, 8, 9, 10): row[idx-1].number_format = '#,##0.00;[Red](#,##0.00)'
    out = BytesIO(); wb.save(out); out.seek(0)
    return send_file(out, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name="Britam_Investment_WHT_Batch_Template.xlsx")


@app.route("/tax-investment-wht/upload", methods=["POST"])
def tax_investment_wht_upload():
    if not _tax_required(): return redirect(url_for("home"))
    file = request.files.get("investment_file")
    if not file or not file.filename or not file.filename.lower().endswith(".xlsx"):
        flash("Upload an Excel .xlsx investment register.", "danger"); return redirect(url_for("tax_investment_wht"))
    try:
        wb = load_workbook(file, data_only=True, read_only=True)
        ws = wb.active
        headers = [str(c.value or "").strip() for c in ws[1]]
        required = INVESTMENT_WHT_TEMPLATE_HEADERS[:9]
        if any(h not in headers for h in required):
            raise ValueError("The workbook is missing required columns. Download and use the CETTP template.")
        positions = {h: headers.index(h) for h in headers if h}
        def val(values, name, default=None):
            idx = positions.get(name)
            return values[idx] if idx is not None and idx < len(values) else default
        batch = InvestmentWHTBatch(filename=secure_filename(file.filename)[:255] or "investment_upload.xlsx",
            uploaded_by=(session.get("actor_name") or "Tax Compliance")[:120])
        db.session.add(batch); db.session.flush()
        imported = skipped = source_rows = 0
        for row_num, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not values or not any(v not in (None, "") for v in values): continue
            source_rows += 1
            # Ignore the illustrative template row unless replaced with actual investment details.
            bank = str(val(values, "Bank Name", "") or "").strip()
            tin = str(val(values, "TIN Number", "") or "").strip()
            if not bank or not tin: raise ValueError(f"Row {row_num}: Bank Name and TIN Number are required.")
            principal = _amount(val(values, "Amount Invested"))
            rate = _amount(val(values, "Rate"))
            nature = str(val(values, "Nature of Investment", "Fixed Deposit") or "Fixed Deposit").strip()
            start_raw, maturity_raw = val(values, "From"), val(values, "Matured Date")
            def to_date(v):
                if isinstance(v, datetime): return v.date()
                if isinstance(v, date): return v
                return datetime.strptime(str(v).strip(), "%Y-%m-%d").date()
            start_date, maturity_date = to_date(start_raw), to_date(maturity_raw)
            if principal <= 0: raise ValueError(f"Row {row_num}: Amount Invested must be greater than zero.")
            if rate < 0 or rate > 100: raise ValueError(f"Row {row_num}: Rate must be between 0 and 100.")
            confirmed = val(values, "Confirmed Expected Interest (Optional)")
            if confirmed in (None, ""): confirmed = None
            elif Decimal(str(confirmed)) < 0: raise ValueError(f"Row {row_num}: Confirmed interest cannot be negative.")
            _, calculated, expected = _investment_wht_calculation(principal, rate, start_date, maturity_date, confirmed)
            duplicate_key = _investment_duplicate_key(tin, principal, nature, start_date, maturity_date)
            if InvestmentWHT.query.filter_by(duplicate_key=duplicate_key).first(): skipped += 1; continue
            actual = _amount(val(values, "Actual WHT remitted to TRA", 0) or 0)
            if actual < 0: raise ValueError(f"Row {row_num}: Actual WHT cannot be negative.")
            item = InvestmentWHT(bank_name=bank[:180], bank_tin=tin[:40], amount_invested=principal,
                nature=nature[:80], start_date=start_date, maturity_date=maturity_date, annual_rate=rate,
                calculated_interest=calculated, confirmed_interest=confirmed, expected_wht=expected,
                actual_wht=actual, wht_rate=INVESTMENT_WHT_RATE,
                certificate_reference=(str(val(values, "WHT Certificate Reference (Optional)", "") or "").strip() or None),
                certificate_date=(to_date(val(values, "WHT Certificate Date (Optional)")) if val(values, "WHT Certificate Date (Optional)") else None),
                notes=(str(val(values, "Notes (Optional)", "") or "").strip() or None),
                batch_id=batch.id, duplicate_key=duplicate_key, created_by=(session.get("actor_name") or "Tax Compliance")[:120])
            db.session.add(item); imported += 1
        batch.source_rows = source_rows; batch.imported_rows = imported; batch.skipped_rows = skipped
        db.session.commit()
        flash(f"Investment upload completed: {imported} imported, {skipped} exact duplicate(s) skipped from {source_rows} data row(s).", "success")
    except Exception as exc:
        db.session.rollback(); logger.exception("Investment WHT batch upload failed")
        flash(f"Investment upload failed. No records from this batch were saved: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/add", methods=["POST"])
def tax_investment_wht_add():
    if not _tax_required(): return redirect(url_for("home"))
    try:
        bank = request.form.get("bank_name", "").strip(); tin = request.form.get("bank_tin", "").strip()
        principal = _amount(request.form.get("amount_invested")); rate = _amount(request.form.get("annual_rate"))
        nature = request.form.get("nature", "Fixed Deposit").strip()
        start_date = datetime.strptime(request.form.get("start_date", ""), "%Y-%m-%d").date()
        maturity_date = datetime.strptime(request.form.get("maturity_date", ""), "%Y-%m-%d").date()
        confirmed_raw = request.form.get("confirmed_interest", "").strip()
        confirmed = _amount(confirmed_raw) if confirmed_raw else None
        if not bank or not tin: raise ValueError("Bank Name and TIN Number are required.")
        if principal <= 0 or rate < 0 or rate > 100: raise ValueError("Enter a positive principal and a valid annual rate between 0 and 100.")
        _, calculated, expected = _investment_wht_calculation(principal, rate, start_date, maturity_date, confirmed)
        key = _investment_duplicate_key(tin, principal, nature, start_date, maturity_date)
        if InvestmentWHT.query.filter_by(duplicate_key=key).first(): raise ValueError("This investment appears to be an exact duplicate already registered.")
        item = InvestmentWHT(bank_name=bank[:180], bank_tin=tin[:40], amount_invested=principal, nature=nature[:80],
            start_date=start_date, maturity_date=maturity_date, annual_rate=rate, calculated_interest=calculated,
            confirmed_interest=confirmed, expected_wht=expected, actual_wht=Decimal("0"), wht_rate=INVESTMENT_WHT_RATE,
            duplicate_key=key, created_by=(session.get("actor_name") or "Tax Compliance")[:120])
        db.session.add(item); db.session.commit(); flash("Investment registered and expected WHT calculated.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Investment was not saved: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/<int:investment_id>/edit", methods=["POST"])
def tax_investment_wht_edit(investment_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = InvestmentWHT.query.get_or_404(investment_id)
    try:
        bank = request.form.get("bank_name", "").strip()
        tin = request.form.get("bank_tin", "").strip()
        principal = _amount(request.form.get("amount_invested"))
        rate = _amount(request.form.get("annual_rate"))
        nature = request.form.get("nature", "Fixed Deposit").strip()
        start_date = datetime.strptime(request.form.get("start_date", ""), "%Y-%m-%d").date()
        maturity_date = datetime.strptime(request.form.get("maturity_date", ""), "%Y-%m-%d").date()
        confirmed_raw = request.form.get("confirmed_interest", "").strip()
        confirmed = _amount(confirmed_raw) if confirmed_raw else None
        if not bank or not tin: raise ValueError("Bank Name and TIN Number are required.")
        if principal <= 0 or rate < 0 or rate > 100: raise ValueError("Enter a positive principal and annual rate between 0 and 100.")
        _, calculated, expected = _investment_wht_calculation(principal, rate, start_date, maturity_date, confirmed)
        key = _investment_duplicate_key(tin, principal, nature, start_date, maturity_date)
        duplicate = InvestmentWHT.query.filter(InvestmentWHT.duplicate_key == key, InvestmentWHT.id != item.id).first()
        if duplicate: raise ValueError("Another investment already has the same registration details.")
        item.bank_name=bank[:180]; item.bank_tin=tin[:40]; item.amount_invested=principal; item.nature=nature[:80]
        item.start_date=start_date; item.maturity_date=maturity_date; item.annual_rate=rate
        item.calculated_interest=calculated; item.confirmed_interest=confirmed; item.expected_wht=expected; item.duplicate_key=key
        db.session.commit(); flash("Investment registration updated. Existing reconciliation and certificate records were retained.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Investment was not updated: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/<int:investment_id>/delete", methods=["POST"])
def tax_investment_wht_delete(investment_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = InvestmentWHT.query.get_or_404(investment_id)
    try:
        InvestmentWHTEmailLog.query.filter_by(investment_id=item.id).delete(synchronize_session=False)
        PortalEmailLog.query.filter_by(module="investment_wht", reference_id=item.id).delete(synchronize_session=False)
        if item.batch_id:
            batch = db.session.get(InvestmentWHTBatch, item.batch_id)
            if batch: batch.imported_rows = max(0, (batch.imported_rows or 0) - 1)
        db.session.delete(item); db.session.commit()
        flash("Investment and its associated reminder email logs were deleted. Other registrations and batches were preserved.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Investment could not be deleted: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/batch/<int:batch_id>/delete", methods=["POST"])
def tax_investment_wht_delete_batch(batch_id):
    if not _tax_required(): return redirect(url_for("home"))
    batch = InvestmentWHTBatch.query.get_or_404(batch_id)
    try:
        batch_items = InvestmentWHT.query.filter_by(batch_id=batch.id).all()
        ids = [x.id for x in batch_items]
        if ids:
            InvestmentWHTEmailLog.query.filter(InvestmentWHTEmailLog.investment_id.in_(ids)).delete(synchronize_session=False)
            PortalEmailLog.query.filter(PortalEmailLog.module == "investment_wht", PortalEmailLog.reference_id.in_(ids)).delete(synchronize_session=False)
            InvestmentWHT.query.filter(InvestmentWHT.id.in_(ids)).delete(synchronize_session=False)
        db.session.delete(batch); db.session.commit()
        flash(f"Imported batch deleted, including {len(ids)} investment(s) and their reminder logs. Manual registrations and other batches were preserved.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Batch could not be deleted: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/<int:investment_id>/reconcile", methods=["POST"])
def tax_investment_wht_reconcile(investment_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = InvestmentWHT.query.get_or_404(investment_id)
    try:
        actual = _amount(request.form.get("actual_wht"))
        if actual < 0: raise ValueError("Actual WHT cannot be negative.")
        item.actual_wht = actual
        item.certificate_reference = request.form.get("certificate_reference", "").strip()[:150] or None
        cert_date = request.form.get("certificate_date", "").strip()
        item.certificate_date = datetime.strptime(cert_date, "%Y-%m-%d").date() if cert_date else None
        item.notes = request.form.get("notes", "").strip() or item.notes
        uploaded = request.files.get("certificate_file")
        if uploaded and uploaded.filename:
            name = secure_filename(uploaded.filename)
            ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
            if ext not in {"pdf", "png", "jpg", "jpeg"}: raise ValueError("WHT certificate must be PDF, JPG or PNG.")
            content = uploaded.read(5 * 1024 * 1024 + 1)
            if len(content) > 5 * 1024 * 1024: raise ValueError("WHT certificate exceeds 5 MB.")
            item.certificate_filename = name[:255]; item.certificate_content_type = uploaded.mimetype or "application/octet-stream"; item.certificate_data = content
        db.session.commit(); flash("Actual WHT and certificate details updated. Outstanding WHT has been recalculated.", "success")
    except Exception as exc:
        db.session.rollback(); flash(f"Reconciliation was not saved: {exc}", "danger")
    return redirect(url_for("tax_investment_wht"))


@app.route("/tax-investment-wht/<int:investment_id>/certificate")
def tax_investment_wht_certificate(investment_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = InvestmentWHT.query.get_or_404(investment_id)
    if not item.certificate_data: abort(404)
    return send_file(BytesIO(item.certificate_data), mimetype=item.certificate_content_type or "application/octet-stream",
        as_attachment=True, download_name=item.certificate_filename or "WHT_Certificate", max_age=0)


@app.route("/tax-investment-wht/export.xlsx")
def tax_investment_wht_export():
    if not _tax_required(): return redirect(url_for("home"))
    wb = Workbook(); ws = wb.active; ws.title = "Investment WHT Register"
    headers = INVESTMENT_WHT_TEMPLATE_HEADERS + ["Calculated Interest", "Days Invested", "Outstanding WHT", "Status", "Certificate Status"]
    ws.append(headers)
    for x in InvestmentWHT.query.order_by(InvestmentWHT.maturity_date.asc()).all():
        ws.append([x.bank_name, x.bank_tin, float(x.amount_invested), x.nature, x.start_date, x.maturity_date,
            float(x.annual_rate), float(x.expected_wht), float(x.actual_wht),
            float(x.confirmed_interest) if x.confirmed_interest is not None else None,
            x.certificate_reference, x.certificate_date, x.notes, float(x.calculated_interest), x.days_invested,
            float(x.outstanding_wht), x.status, "Received" if x.certificate_data else "Pending"])
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="123B63"); c.alignment = Alignment(wrap_text=True)
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for col in ws.columns: ws.column_dimensions[get_column_letter(col[0].column)].width = min(32, max(14, max(len(str(c.value or "")) for c in col) + 2))
    for row in ws.iter_rows(min_row=2):
        for idx in (5, 6, 12): row[idx-1].number_format = "yyyy-mm-dd"
        for idx in (3, 8, 9, 10, 14, 16):
            if idx <= len(row): row[idx-1].number_format = '#,##0.00;[Red](#,##0.00)'
    out = BytesIO(); wb.save(out); out.seek(0)
    return send_file(out, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name="Britam_Investment_WHT_Register.xlsx")


@app.route("/tax-investment-wht/reminders/run", methods=["POST"])
def tax_investment_wht_run_reminders():
    """Scheduled external cron endpoint. Requires INVESTMENT_WHT_CRON_TOKEN."""
    token = os.environ.get("INVESTMENT_WHT_CRON_TOKEN", "")
    supplied = request.headers.get("X-CETTP-CRON-TOKEN", "")
    if not token or not supplied or not hmac.compare_digest(token, supplied):
        abort(403)
    today = _investment_local_today(); sent = failed = skipped = 0
    for item in InvestmentWHT.query.all():
        maturity = item.maturity_date
        if maturity - timedelta(days=5) == today:
            event = "maturity_5_days_before"; subject = f"CETTP: Fixed deposit maturity in 5 days – {item.bank_name}"
            body = f"Investment maturity reminder\nBank: {item.bank_name}\nTIN: {item.bank_tin}\nPrincipal: TZS {item.amount_invested:,.2f}\nMaturity: {maturity:%d %b %Y}\nExpected interest: TZS {item.interest_for_wht:,.2f}\nExpected WHT (10%): TZS {item.expected_wht:,.2f}\nPlease confirm the bank's maturity arrangements and expected WHT deduction."
            ok = _investment_wht_send_email(item, event, today, subject, body); sent += int(ok); failed += int(not ok)
        if maturity == today:
            event = "maturity_due_date"; subject = f"CETTP: Fixed deposit matures today – {item.bank_name}"
            body = f"Investment maturity is today.\nBank: {item.bank_name}\nTIN: {item.bank_tin}\nPrincipal: TZS {item.amount_invested:,.2f}\nExpected interest: TZS {item.interest_for_wht:,.2f}\nExpected WHT (10%): TZS {item.expected_wht:,.2f}\nPlease verify the bank's WHT deduction and update the investment reconciliation in CETTP."
            ok = _investment_wht_send_email(item, event, today, subject, body); sent += int(ok); failed += int(not ok)
        next_month = date(maturity.year + (1 if maturity.month == 12 else 0), 1 if maturity.month == 12 else maturity.month + 1, 1)
        wht_due = date(next_month.year, next_month.month, 7)
        if today == wht_due + timedelta(days=1) and (item.outstanding_wht > 0 or not item.certificate_data):
            event = "certificate_followup_after_wht_deadline"; subject = f"CETTP: Verify TRA WHT certificate – {item.bank_name}"
            body = f"The WHT filing deadline (7th of the month following maturity) has passed. Please follow up with {item.bank_name} and verify the TRA WHT certificate.\nMaturity date: {maturity:%d %b %Y}\nExpected WHT: TZS {item.expected_wht:,.2f}\nActual WHT recorded: TZS {item.actual_wht:,.2f}\nOutstanding WHT receivable: TZS {item.outstanding_wht:,.2f}\nUpdate the actual deduction and upload the TRA certificate in CETTP."
            ok = _investment_wht_send_email(item, event, today, subject, body); sent += int(ok); failed += int(not ok)
    return jsonify({"date": today.isoformat(), "sent": sent, "failed_or_not_configured": failed, "message": "Reminder run completed; sent events are de-duplicated."})


# VAT Control Account – Tax Compliance Workspace
# ---------------------------------------------------------------------------
VAT_LEDGER_CLASSIFICATIONS = {
    "OUTPUT_VAT": "Output VAT",
    "INPUT_VAT": "Input VAT credit",
    "VAT_PAYMENT": "VAT payment",
    "INCREASING_ADJUSTMENT": "Increasing adjustment",
    "DECREASING_ADJUSTMENT": "Decreasing adjustment",
    "IMPORTED_SERVICE_OUTPUT_VAT": "Imported services – output VAT",
    "IMPORTED_SERVICE_INPUT_VAT": "Imported services – input VAT credit",
    "IMPORT_VAT_CREDIT": "Import VAT credit",
    "UNCLASSIFIED": "Unclassified – review required",
    "EXCLUDE_NON_VAT": "Exclude from VAT account (reconcile separately)",
}


def _vat_actor_name():
    return (session.get("actor_name") or "Tax Compliance").strip()[:120]


def _vat_text(value, max_length=255):
    if value is None:
        return None
    text = str(value).replace("\xa0", " ").strip()
    return text[:max_length] or None


def _vat_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str) and value.strip():
        for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _vat_decimal(value):
    if value is None or value == "":
        return None
    if isinstance(value, str):
        raw = value.replace(",", "").strip()
        if raw in ("*****", "-", "—"):
            return None
        if raw.startswith("(") and raw.endswith(")"):
            raw = "-" + raw[1:-1]
        value = raw
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError, TypeError):
        return None


def _vat_default_classification(account, description, batch_name, transaction_type=None):
    # The supplier ledger can contain ordinary supplier-payment wording. Keep
    # payment detection limited to VAT-related movements in 330101.
    text = " ".join(str(x or "") for x in (description, batch_name)).lower()
    if "imported service" in text or "imported services" in text or "reverse charge" in text:
        return "IMPORTED_SERVICE_INPUT_VAT" if account == "330107" or "input" in text else "IMPORTED_SERVICE_OUTPUT_VAT"
    if "import vat" in text or "customs vat" in text:
        return "IMPORT_VAT_CREDIT"
    if any(word in text for word in ("input", "recovery", "recoverable", "claim")):
        if "reversal" in text or "reverse" in text:
            return "INCREASING_ADJUSTMENT"
        return "INPUT_VAT"
    if account == "330101" and any(word in text for word in ("payment", "paid", "settlement", "instalment", "installment")) and any(word in text for word in ("vat", "mainland", "znz", "zra", "tra")):
        return "VAT_PAYMENT"
    if any(word in text for word in ("increasing adjustment", "under-declar", "underdeclar", "short declared")):
        return "INCREASING_ADJUSTMENT"
    if any(word in text for word in ("decreasing adjustment", "credit note", "over-declar", "overdeclared", "output reversal")):
        return "DECREASING_ADJUSTMENT"
    if account == "330101" and "adjustment" in text:
        return "UNCLASSIFIED"
    # 330101 is the ERP output VAT account and 330107 is the VAT recovery account.
    # Ambiguous manual journal descriptions are left for Tax Compliance review.
    if account == "330101" and "vat" in text and not any(x in text for x in ("output", "premium", "salvage", "facultative")):
        return "UNCLASSIFIED"
    return "OUTPUT_VAT" if account == "330101" else "INPUT_VAT"


def _parse_vat_ledger_workbook(content):
    workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    required = {"330101", "330107"}
    available = {str(name).strip() for name in workbook.sheetnames}
    if not required.issubset(available):
        raise ValueError("The ERP workbook must contain both worksheets named 330101 and 330107.")
    all_entries, all_balances = [], []
    counts = {"330101": 0, "330107": 0}
    for account in ("330101", "330107"):
        sheet = workbook[account]
        current_period = None
        pending_opening = False
        for row in sheet.iter_rows(values_only=True):
            first = str(row[0] or "").replace("\xa0", " ").strip().lower() if row else ""
            if first.startswith("period") and len(row) > 1:
                period_date = _vat_date(row[1])
                if period_date:
                    current_period = period_date.strftime("%Y-%m")
                    pending_opening = False
                continue
            if first.startswith("opening"):
                pending_opening = True
                continue
            if pending_opening:
                opening = _vat_decimal(row[43] if len(row) > 43 else None)
                if opening is not None and current_period:
                    all_balances.append({"account": account, "period": current_period, "opening": opening, "closing": None})
                    pending_opening = False
                    continue
            if first.startswith("closing") and current_period:
                closing = _vat_decimal(row[43] if len(row) > 43 else None)
                for balance in reversed(all_balances):
                    if balance["account"] == account and balance["period"] == current_period:
                        balance["closing"] = closing
                        break
                continue
            if first == "gl date":
                continue
            gl_date = _vat_date(row[0] if row else None)
            amount = _vat_decimal(row[43] if len(row) > 43 else None)
            if not current_period or not gl_date or amount is None:
                continue
            # ERP report fields are at fixed columns in the supplied Detailed Account Analysis export.
            get = lambda idx: row[idx] if len(row) > idx else None
            txn_type = _vat_text(get(32))
            desc = _vat_text(get(35), 4000)
            batch = _vat_text(get(22))
            all_entries.append({
                "account": account, "period": current_period, "gl_date": gl_date,
                "transaction_number": _vat_text(get(5)), "transaction_date": _vat_date(get(7)),
                "creation_date": _vat_date(get(10)), "posting_date": _vat_date(get(12)),
                "document_number": _vat_text(get(14)), "batch_name": batch,
                "counterparty": _vat_text(get(26)), "transaction_source": _vat_text(get(29)),
                "transaction_type": txn_type, "natural_account_description": _vat_text(get(2)),
                "transaction_description": desc, "entered_amount": _vat_decimal(get(37)),
                "entered_currency": _vat_text(get(40)), "accounted_amount": amount,
                "accounted_currency": _vat_text(get(46)), "initiator": _vat_text(get(49)),
                "classification": _vat_default_classification(account, desc, batch),
            })
            counts[account] += 1
    workbook.close()
    if not all_entries:
        raise ValueError("No ledger transactions were found. Check that this is the standard ERP Detailed Account Analysis export.")
    if not all_balances:
        raise ValueError("No monthly opening balances were found. Check the ERP workbook's monthly report sections.")
    periods_by_account = {account: {b["period"] for b in all_balances if b["account"] == account} for account in ("330101", "330107")}
    if not periods_by_account["330101"] or not periods_by_account["330107"]:
        raise ValueError("Both ledger worksheets must contain monthly opening balances.")
    if periods_by_account["330101"] != periods_by_account["330107"]:
        raise ValueError("The 330101 and 330107 worksheets must cover the same monthly reporting periods.")
    return all_entries, all_balances, counts


def _vat_liability_effect(amount):
    # ERP signs: a credit balance in output VAT (330101) is negative; a debit
    # balance in recoverable VAT (330107) is positive. The liability movement
    # for either ledger is therefore the negative of its signed accounted amount.
    return -Decimal(str(amount or 0))


def _vat_manual_effect(item):
    multiplier = VAT_MANUAL_CATEGORIES.get(item.category, ("", 0))[1]
    return Decimal(str(item.amount or 0)) * Decimal(str(multiplier))


def _vat_period_summary(upload, periods=None):
    entries = VatLedgerEntry.query.filter_by(upload_id=upload.id).all()
    balances = VatLedgerPeriodBalance.query.filter_by(upload_id=upload.id).all()
    manual = VatManualMovement.query.all()
    returns = {r.tax_period: r for r in VatReturnRecord.query.all()}
    balance_map = {(b.ledger_account, b.tax_period): b for b in balances}
    entry_map = {}
    for entry in entries:
        entry_map.setdefault(entry.tax_period, []).append(entry)
    manual_map = {}
    for item in manual:
        manual_map.setdefault(item.tax_period, []).append(item)
    all_periods = sorted(set([x[1] for x in balance_map] + list(entry_map) + list(manual_map)))
    if periods:
        all_periods = [p for p in all_periods if p in periods]
    output = []
    for period in all_periods:
        b_out = balance_map.get(("330101", period))
        b_in = balance_map.get(("330107", period))
        opening_raw = (Decimal(str(b_out.opening_balance or 0)) if b_out else Decimal("0")) + (Decimal(str(b_in.opening_balance or 0)) if b_in else Decimal("0"))
        opening = -opening_raw if b_out and b_in and b_out.opening_balance is not None and b_in.opening_balance is not None else None
        rows = entry_map.get(period, [])
        by_class = {}
        unclassified_count = 0
        excluded_count = 0
        for entry in rows:
            effect = _vat_liability_effect(entry.accounted_amount)
            by_class[entry.classification] = by_class.get(entry.classification, Decimal("0")) + effect
            if entry.classification == "UNCLASSIFIED": unclassified_count += 1
            if entry.classification == "EXCLUDE_NON_VAT": excluded_count += 1
        ledger_effect = sum((v for k, v in by_class.items() if k != "EXCLUDE_NON_VAT"), Decimal("0"))
        manual_rows = manual_map.get(period, [])
        manual_effect = sum((_vat_manual_effect(x) for x in manual_rows), Decimal("0"))
        manual_tax_effect = sum((_vat_manual_effect(x) for x in manual_rows if x.category != "VAT_PAYMENT"), Decimal("0"))
        closing = (opening + ledger_effect + manual_effect) if opening is not None else None
        source_closing = None
        if b_out and b_in and b_out.closing_balance is not None and b_in.closing_balance is not None:
            source_closing = -(Decimal(str(b_out.closing_balance)) + Decimal(str(b_in.closing_balance)))
        expected_from_gl = (source_closing + manual_effect) if source_closing is not None else None
        variance = (closing - expected_from_gl) if closing is not None and expected_from_gl is not None else None
        period_net_tax = sum((v for k, v in by_class.items() if k != "VAT_PAYMENT" and k != "EXCLUDE_NON_VAT"), Decimal("0")) + manual_tax_effect
        ret = returns.get(period)
        return_variance = (period_net_tax - Decimal(str(ret.declared_net_tax or 0))) if ret else None
        output.append({"period": period, "opening": opening, "output_vat": by_class.get("OUTPUT_VAT", Decimal("0")),
            "input_vat": by_class.get("INPUT_VAT", Decimal("0")), "payments": by_class.get("VAT_PAYMENT", Decimal("0")),
            "increasing": by_class.get("INCREASING_ADJUSTMENT", Decimal("0")),
            "decreasing": by_class.get("DECREASING_ADJUSTMENT", Decimal("0")),
            "imported_output": by_class.get("IMPORTED_SERVICE_OUTPUT_VAT", Decimal("0")),
            "imported_input": by_class.get("IMPORTED_SERVICE_INPUT_VAT", Decimal("0")),
            "import_vat": by_class.get("IMPORT_VAT_CREDIT", Decimal("0")),
            "unclassified": by_class.get("UNCLASSIFIED", Decimal("0")),
            "excluded": by_class.get("EXCLUDE_NON_VAT", Decimal("0")),
            "ledger_effect": ledger_effect, "manual_effect": manual_effect, "manual_tax_effect": manual_tax_effect, "closing": closing,
            "source_closing": source_closing, "variance": variance, "period_net_tax": period_net_tax,
            "return_record": ret, "return_variance": return_variance,
            "unclassified_count": unclassified_count, "excluded_count": excluded_count,
            "manual_count": len(manual_rows), "entry_count": len(rows)})
    return output


@app.route("/tax-vat-control", methods=["GET"])
def tax_vat_control():
    if not _tax_required(): return redirect(url_for("home"))
    uploads = VatLedgerUpload.query.order_by(VatLedgerUpload.uploaded_at.desc()).limit(20).all()
    selected_id = request.args.get("upload_id", type=int)
    upload = VatLedgerUpload.query.get(selected_id) if selected_id else (uploads[0] if uploads else None)
    summaries = _vat_period_summary(upload) if upload else []
    selected_period = request.args.get("period", "").strip()
    if not selected_period and summaries:
        selected_period = summaries[-1]["period"]
    selected_summary = next((x for x in summaries if x["period"] == selected_period), None)
    entries_query = VatLedgerEntry.query.filter_by(upload_id=upload.id) if upload else VatLedgerEntry.query.filter(VatLedgerEntry.id == -1)
    if selected_period: entries_query = entries_query.filter_by(tax_period=selected_period)
    classification_filter = request.args.get("classification", "").strip()
    if classification_filter in VAT_LEDGER_CLASSIFICATIONS:
        entries_query = entries_query.filter_by(classification=classification_filter)
    entries = entries_query.order_by(VatLedgerEntry.gl_date.desc(), VatLedgerEntry.id.desc()).limit(300).all()
    movements = VatManualMovement.query.filter_by(tax_period=selected_period).order_by(VatManualMovement.movement_date.desc()).all() if selected_period else []
    return_records = VatReturnRecord.query.order_by(VatReturnRecord.tax_period.desc()).limit(24).all()
    selected_return = VatReturnRecord.query.filter_by(tax_period=selected_period).first() if selected_period else None
    return_summary_map = {x["period"]: x for x in summaries}
    return render_template("tax_vat_control.html", uploads=uploads, upload=upload, summaries=summaries, return_summary_map=return_summary_map, selected_return=selected_return,
        selected_period=selected_period, selected_summary=selected_summary, entries=entries,
        classifications=VAT_LEDGER_CLASSIFICATIONS, classification_filter=classification_filter,
        movements=movements, manual_categories=VAT_MANUAL_CATEGORIES, return_records=return_records)


@app.route("/tax-vat-control/upload", methods=["POST"])
def tax_vat_control_upload():
    if not _tax_required(): return redirect(url_for("home"))
    f = request.files.get("ledger_file")
    if not f or not f.filename:
        flash("Select the ERP Excel workbook containing both 330101 and 330107 worksheets.", "warning")
        return redirect(url_for("tax_vat_control"))
    filename = secure_filename(f.filename) or "ERP_VAT_Ledgers.xlsx"
    if not filename.lower().endswith(".xlsx"):
        flash("Upload the ERP ledger workbook in .xlsx format.", "danger")
        return redirect(url_for("tax_vat_control"))
    content = f.read()
    if not content or len(content) > 30 * 1024 * 1024:
        flash("The workbook is empty or exceeds the 30 MB upload limit.", "danger")
        return redirect(url_for("tax_vat_control"))
    digest = hashlib.sha256(content).hexdigest()
    if VatLedgerUpload.query.filter_by(file_sha256=digest).first():
        flash("This exact ERP workbook has already been uploaded. The existing batch has been retained; no duplicate rows were imported.", "warning")
        return redirect(url_for("tax_vat_control"))
    try:
        parsed, balances, counts = _parse_vat_ledger_workbook(content)
        periods = sorted(set([x["period"] for x in parsed] + [x["period"] for x in balances]))
        upload = VatLedgerUpload(filename=filename, file_sha256=digest, file_data=content,
            output_rows=counts["330101"], input_rows=counts["330107"],
            period_from=periods[0], period_to=periods[-1], uploaded_by=_tax_actor_name())
        db.session.add(upload); db.session.flush()
        db.session.add(VatAuditLog(actor=_vat_actor_name(), action="ERP ledgers uploaded", record_type="upload", record_id=upload.id, details=f"{counts['330101']} rows in 330101; {counts['330107']} rows in 330107; {len(periods)} periods."))
        for item in parsed:
            db.session.add(VatLedgerEntry(upload_id=upload.id, ledger_account=item["account"], tax_period=item["period"],
                gl_date=item["gl_date"], transaction_number=item["transaction_number"], transaction_date=item["transaction_date"],
                creation_date=item["creation_date"], posting_date=item["posting_date"], document_number=item["document_number"],
                batch_name=item["batch_name"], counterparty=item["counterparty"], transaction_source=item["transaction_source"],
                transaction_type=item["transaction_type"], natural_account_description=item["natural_account_description"],
                transaction_description=item["transaction_description"], entered_amount=item["entered_amount"],
                entered_currency=item["entered_currency"], accounted_amount=item["accounted_amount"],
                accounted_currency=item["accounted_currency"], initiator=item["initiator"], classification=item["classification"]))
        for item in balances:
            db.session.add(VatLedgerPeriodBalance(upload_id=upload.id, ledger_account=item["account"], tax_period=item["period"],
                opening_balance=item["opening"], closing_balance=item["closing"]))
        db.session.commit()
        flash(f"ERP ledgers imported successfully: {counts['330101']:,} output-ledger rows and {counts['330107']:,} recoverable-ledger rows across {len(periods)} periods. Review unclassified transactions before relying on the final account.", "success")
        return redirect(url_for("tax_vat_control", upload_id=upload.id, period=periods[-1]))
    except Exception as exc:
        db.session.rollback()
        logger.exception("VAT ledger workbook import failed")
        flash(f"VAT ledger import failed: {str(exc)[:350]}", "danger")
        return redirect(url_for("tax_vat_control"))


@app.route("/tax-vat-control/upload/<int:upload_id>/delete", methods=["POST"])
def tax_vat_control_delete_upload(upload_id):
    if not _tax_required():
        return redirect(url_for("home"))
    upload = VatLedgerUpload.query.get_or_404(upload_id)
    # Explicitly remove only rows belonging to this imported workbook; VAT returns and manual movements are retained.
    entry_count = VatLedgerEntry.query.filter_by(upload_id=upload.id).count()
    balance_count = VatLedgerPeriodBalance.query.filter_by(upload_id=upload.id).count()
    filename = upload.filename
    db.session.add(VatAuditLog(actor=_vat_actor_name(), action="VAT ERP upload deleted", record_type="upload", record_id=upload.id,
        details=f"Deleted upload {filename}; {entry_count} transaction rows and {balance_count} monthly balances removed."))
    VatLedgerEntry.query.filter_by(upload_id=upload.id).delete(synchronize_session=False)
    VatLedgerPeriodBalance.query.filter_by(upload_id=upload.id).delete(synchronize_session=False)
    db.session.delete(upload)
    db.session.commit()
    flash(f"VAT ERP import batch #{upload_id} ({filename}) deleted, including its imported ledger rows and monthly balances. Manual movements and TRA return records were preserved.", "success")
    return redirect(url_for("tax_vat_control"))



@app.route("/tax-vat-control/entry/<int:entry_id>/classify", methods=["POST"])
def tax_vat_control_classify(entry_id):
    if not _tax_required(): return redirect(url_for("home"))
    entry = VatLedgerEntry.query.get_or_404(entry_id)
    classification = request.form.get("classification", "")
    if classification not in VAT_LEDGER_CLASSIFICATIONS:
        flash("Select a valid VAT transaction classification.", "danger")
    else:
        entry.classification = classification
        entry.review_notes = request.form.get("review_notes", "").strip()[:2000] or None
        entry.reviewed_by = _tax_actor_name()
        entry.reviewed_at = datetime.utcnow()
        db.session.add(VatAuditLog(actor=_vat_actor_name(), action="Ledger transaction reclassified", record_type="ledger_entry", record_id=entry.id, details=f"Classification set to {classification}. {entry.review_notes or ''}"))
        db.session.commit()
        flash("VAT ledger transaction classification updated.", "success")
    return redirect(url_for("tax_vat_control", upload_id=entry.upload_id, period=entry.tax_period, classification=request.args.get("classification", "")))


@app.route("/tax-vat-control/movement", methods=["POST"])
def tax_vat_control_add_movement():
    if not _tax_required(): return redirect(url_for("home"))
    try:
        movement_date = date.fromisoformat(request.form.get("movement_date", ""))
        category = request.form.get("category", "")
        amount = _amount(request.form.get("amount", "0"))
        if category not in VAT_MANUAL_CATEGORIES or amount <= 0:
            raise ValueError("Choose a valid movement category and enter an amount greater than zero.")
        f = request.files.get("supporting_file")
        file_data = f.read() if f and f.filename else None
        if file_data and len(file_data) > 12 * 1024 * 1024:
            raise ValueError("Supporting documents must not exceed 12 MB.")
        if file_data and secure_filename(f.filename).rsplit(".", 1)[-1].lower() not in {"pdf", "png", "jpg", "jpeg", "xlsx", "xls", "doc", "docx", "csv"}:
            raise ValueError("Unsupported supporting-document type. Upload PDF, image, Excel, Word or CSV files.")
        supply_value_raw = request.form.get("supply_value", "").strip()
        supply_value = _amount(supply_value_raw) if supply_value_raw else None
        if supply_value is not None and supply_value < 0:
            raise ValueError("Supply value must be zero or positive.")
        item = VatManualMovement(tax_period=movement_date.strftime("%Y-%m"), movement_date=movement_date,
            category=category, amount=amount, supply_value=supply_value,
            counterparty=request.form.get("counterparty", "").strip()[:255] or None,
            document_number=request.form.get("document_number", "").strip()[:180] or None,
            reference=request.form.get("reference", "").strip()[:180] or None,
            notes=request.form.get("notes", "").strip()[:4000] or None,
            filename=secure_filename(f.filename) if file_data else None, content_type=(f.mimetype or "application/octet-stream") if file_data else None,
            file_data=file_data, created_by=_tax_actor_name())
        db.session.add(item); db.session.flush()
        db.session.add(VatAuditLog(actor=_vat_actor_name(), action="Manual VAT movement added", record_type="manual_movement", record_id=item.id, details=f"{category} TZS {amount} for {item.tax_period}; reference {item.reference or 'not provided'}."))
        db.session.commit()
        flash("VAT control movement recorded. It will be included in the selected period's final account.", "success")
        return redirect(url_for("tax_vat_control", period=item.tax_period))
    except Exception as exc:
        db.session.rollback(); flash(f"Could not record VAT movement: {str(exc)[:250]}", "danger")
        return redirect(url_for("tax_vat_control"))


@app.route("/tax-vat-control/movement/<int:movement_id>/delete", methods=["POST"])
def tax_vat_control_delete_movement(movement_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = VatManualMovement.query.get_or_404(movement_id)
    period = item.tax_period
    db.session.add(VatAuditLog(actor=_vat_actor_name(), action="Manual VAT movement deleted", record_type="manual_movement", record_id=item.id, details=f"Deleted {item.category} TZS {item.amount} for {period}; reference {item.reference or 'not provided'}."))
    db.session.delete(item); db.session.commit()
    flash("Manual VAT movement deleted.", "success")
    return redirect(url_for("tax_vat_control", period=period))


@app.route("/tax-vat-control/return", methods=["POST"])
def tax_vat_control_save_return():
    if not _tax_required(): return redirect(url_for("home"))
    try:
        period = request.form.get("tax_period", "").strip()
        try:
            datetime.strptime(period, "%Y-%m")
        except ValueError:
            raise ValueError("Select a valid tax period in YYYY-MM format.")
        submission_date = date.fromisoformat(request.form["submission_date"]) if request.form.get("submission_date") else None
        def val(name):
            result = _amount(request.form.get(name, "0"))
            if result < 0: raise ValueError("VAT return amounts must be zero or positive.")
            return result
        output_tax, input_tax = val("output_tax"), val("input_tax")
        increasing, decreasing = val("increasing_adjustments"), val("decreasing_adjustments")
        declared = _amount(request.form.get("declared_net_tax")) if request.form.get("declared_net_tax", "").strip() else output_tax - input_tax + increasing - decreasing
        f = request.files.get("return_file")
        file_data = f.read() if f and f.filename else None
        if file_data and len(file_data) > 12 * 1024 * 1024: raise ValueError("Return evidence must not exceed 12 MB.")
        if file_data and secure_filename(f.filename).rsplit(".", 1)[-1].lower() not in {"pdf", "png", "jpg", "jpeg", "xlsx", "xls", "doc", "docx", "csv"}:
            raise ValueError("Unsupported return-evidence type. Upload PDF, image, Excel, Word or CSV files.")
        item = VatReturnRecord.query.filter_by(tax_period=period).first()
        if not item:
            item = VatReturnRecord(tax_period=period, updated_by=_tax_actor_name()); db.session.add(item)
        item.submission_date=submission_date; item.return_reference=request.form.get("return_reference", "").strip()[:150] or None
        item.output_tax=output_tax; item.input_tax=input_tax; item.increasing_adjustments=increasing
        item.decreasing_adjustments=decreasing; item.declared_net_tax=declared
        item.notes=request.form.get("return_notes", "").strip()[:4000] or None; item.updated_by=_tax_actor_name()
        if file_data:
            item.filename=secure_filename(f.filename); item.content_type=f.mimetype or "application/octet-stream"; item.file_data=file_data
        db.session.flush()
        db.session.add(VatAuditLog(actor=_vat_actor_name(), action="TRA VAT return saved", record_type="vat_return", record_id=item.id, details=f"Return figures saved for {period}; declared net VAT TZS {declared}."))
        db.session.commit()
        flash("TRA VAT return figures saved for reconciliation.", "success")
        return redirect(url_for("tax_vat_control", period=period))
    except Exception as exc:
        db.session.rollback(); flash(f"Could not save VAT return: {str(exc)[:250]}", "danger")
        return redirect(url_for("tax_vat_control"))


@app.route("/tax-vat-control/upload/<int:upload_id>/source")
def tax_vat_control_source_workbook(upload_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = VatLedgerUpload.query.get_or_404(upload_id)
    return send_file(BytesIO(item.file_data), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=item.filename or "ERP_VAT_Ledgers.xlsx")


@app.route("/tax-vat-control/movement/<int:movement_id>/attachment")
def tax_vat_control_movement_attachment(movement_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = VatManualMovement.query.get_or_404(movement_id)
    if not item.file_data: abort(404)
    return send_file(BytesIO(item.file_data), mimetype=item.content_type or "application/octet-stream", as_attachment=True, download_name=item.filename or "VAT_supporting_document")


@app.route("/tax-vat-control/return/<int:return_id>/attachment")
def tax_vat_control_return_attachment(return_id):
    if not _tax_required(): return redirect(url_for("home"))
    item = VatReturnRecord.query.get_or_404(return_id)
    if not item.file_data: abort(404)
    return send_file(BytesIO(item.file_data), mimetype=item.content_type or "application/octet-stream", as_attachment=True, download_name=item.filename or "TRA_VAT_return_evidence")


@app.route("/tax-vat-control/export.xlsx")
def tax_vat_control_export():
    if not _tax_required(): return redirect(url_for("home"))
    upload_id = request.args.get("upload_id", type=int)
    upload = VatLedgerUpload.query.get_or_404(upload_id) if upload_id else VatLedgerUpload.query.order_by(VatLedgerUpload.uploaded_at.desc()).first_or_404()
    summaries = _vat_period_summary(upload)
    entries = VatLedgerEntry.query.filter_by(upload_id=upload.id).order_by(VatLedgerEntry.tax_period, VatLedgerEntry.gl_date, VatLedgerEntry.id).all()
    movements = VatManualMovement.query.order_by(VatManualMovement.tax_period, VatManualMovement.movement_date).all()
    returns = VatReturnRecord.query.order_by(VatReturnRecord.tax_period).all()
    wb = Workbook(); ws = wb.active; ws.title = "VAT Control Account"
    ws.append(["BRITAM – VAT CONTROL ACCOUNT"]); ws.append(["ERP source workbook", upload.filename]); ws.append(["Uploaded by", upload.uploaded_by]); ws.append(["Uploaded at", upload.uploaded_at.strftime("%Y-%m-%d %H:%M")]); ws.append([])
    headers=["Tax period","Opening VAT payable/(credit)","Output VAT movement","Input VAT movement (liability effect)","VAT payments (liability effect)","Increasing adjustments","Decreasing adjustments","Imported services output VAT","Imported services input VAT","Import VAT credit","Unclassified movement","Excluded movement","Manual movements","Closing VAT payable/(credit)","ERP closing VAT payable/(credit)","Reconciliation variance","VAT return declared net tax","Return variance","Review rows"]
    ws.append(headers)
    for x in summaries:
        ws.append([x["period"],float(x["opening"]) if x["opening"] is not None else None,float(x["output_vat"]),float(x["input_vat"]),float(x["payments"]),float(x["increasing"]),float(x["decreasing"]),float(x["imported_output"]),float(x["imported_input"]),float(x["import_vat"]),float(x["unclassified"]),float(x["excluded"]),float(x["manual_effect"]),float(x["closing"]) if x["closing"] is not None else None,float(x["source_closing"]) if x["source_closing"] is not None else None,float(x["variance"]) if x["variance"] is not None else None,float(x["return_record"].declared_net_tax) if x["return_record"] else None,float(x["return_variance"]) if x["return_variance"] is not None else None,x["unclassified_count"]])
    ws.freeze_panes="A7"; ws.auto_filter.ref=ws.dimensions
    tx=wb.create_sheet("ERP Transactions")
    tx.append(["Tax period","Ledger account","GL date","Transaction number","Transaction date","Posting date","Document number","Batch name","Supplier/customer","Source","Transaction","Description","Entered amount","Entered currency","Accounted amount (TZS)","Classification","Reviewed by","Review notes"])
    for e in entries:
        tx.append([e.tax_period,e.ledger_account,e.gl_date.isoformat() if e.gl_date else None,e.transaction_number,e.transaction_date.isoformat() if e.transaction_date else None,e.posting_date.isoformat() if e.posting_date else None,e.document_number,e.batch_name,e.counterparty,e.transaction_source,e.transaction_type,e.transaction_description,float(e.entered_amount) if e.entered_amount is not None else None,e.entered_currency,float(e.accounted_amount),VAT_LEDGER_CLASSIFICATIONS.get(e.classification,e.classification),e.reviewed_by,e.review_notes])
    mv=wb.create_sheet("Manual Movements")
    mv.append(["Tax period","Date","Category","Supplier / counterparty","Source document number","Supply value (TZS)","VAT amount (TZS)","Liability effect (TZS)","Payment/control reference","Notes","Recorded by"])
    for m in movements:
        mv.append([m.tax_period,m.movement_date.isoformat(),VAT_MANUAL_CATEGORIES.get(m.category,(m.category,0))[0],m.counterparty,m.document_number,float(m.supply_value) if m.supply_value is not None else None,float(m.amount),float(_vat_manual_effect(m)),m.reference,m.notes,m.created_by])
    rt=wb.create_sheet("TRA VAT Returns")
    rt.append(["Tax period","Submission date","Return reference","Output tax","Input tax","Increasing adjustments","Decreasing adjustments","Declared net tax","Notes"])
    for r in returns:
        rt.append([r.tax_period,r.submission_date.isoformat() if r.submission_date else None,r.return_reference,float(r.output_tax),float(r.input_tax),float(r.increasing_adjustments),float(r.decreasing_adjustments),float(r.declared_net_tax),r.notes])
    audit=wb.create_sheet("VAT Audit Trail")
    audit.append(["Date/time (UTC)","Actor","Action","Record type","Record ID","Details"])
    for a in VatAuditLog.query.order_by(VatAuditLog.created_at).all():
        audit.append([a.created_at.strftime("%Y-%m-%d %H:%M:%S"),a.actor,a.action,a.record_type,a.record_id,a.details])
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2" if sheet.title != "VAT Control Account" else "A7"
        header_row = 6 if sheet.title == "VAT Control Account" else 1
        for cell in sheet[header_row]:
            cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="123B66"); cell.alignment=Alignment(wrap_text=True,vertical="center")
        if sheet.max_row > 1:
            for cell in sheet[1]: cell.alignment=Alignment(wrap_text=True,vertical="center")
        for col in sheet.columns:
            letter=get_column_letter(col[0].column)
            width=min(max(max(len(str(c.value or "")) for c in col[:250])+2,12),42)
            sheet.column_dimensions[letter].width=width
        if sheet.max_row > 1:
            if sheet.title == "VAT Control Account":
                sheet.auto_filter.ref = f"A6:{get_column_letter(sheet.max_column)}{sheet.max_row}"
            else:
                sheet.auto_filter.ref = sheet.dimensions
    # Financial figures are exported with two decimal places.
    for row in ws.iter_rows(min_row=7, min_col=2, max_col=18):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0.00;[Red](#,##0.00)'
    data=BytesIO(); wb.save(data); data.seek(0)
    return send_file(data,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=f"CETTP_VAT_Control_Account_{upload.period_from}_{upload.period_to}.xlsx")


@app.route("/health")
def health():
    return jsonify(status="ok", application="CETTP Tax Compliance & Cancellation Tracking Portal", version="3.12.0-intelligent-carryforward-reconciliation")



# ---------------------------------------------------------------------------
# V3.9.0 — Bank Reconciliation (additive schema only)
# ---------------------------------------------------------------------------
from sqlalchemy import Numeric, ForeignKey, UniqueConstraint
from sqlalchemy.orm import relationship
from werkzeug.utils import secure_filename
from datetime import date as _date
from decimal import Decimal as _Decimal
from difflib import SequenceMatcher
from collections import defaultdict

class BankReconAccount(db.Model):
    __tablename__ = "bank_recon_accounts"
    id = db.Column(db.Integer, primary_key=True)
    account_code = db.Column(db.String(40), unique=True, nullable=False, index=True)
    account_number = db.Column(db.String(80), nullable=False, index=True)
    account_name = db.Column(db.String(180), nullable=False)
    responsible_officer = db.Column(db.String(160), nullable=False, default="Filbert")
    bank_name = db.Column(db.String(120))
    gl_account_code = db.Column(db.String(80))
    active = db.Column(db.Boolean, nullable=False, default=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconPeriod(db.Model):
    __tablename__ = "bank_recon_periods"
    id = db.Column(db.Integer, primary_key=True)
    account_id = db.Column(db.Integer, ForeignKey("bank_recon_accounts.id"), nullable=False, index=True)
    period = db.Column(db.String(7), nullable=False, index=True)
    status = db.Column(db.String(40), nullable=False, default="Not Started")
    date_tolerance = db.Column(db.Integer, nullable=False, default=3)
    bank_opening = db.Column(Numeric(18,2), nullable=True)
    bank_closing = db.Column(Numeric(18,2), nullable=True)
    book_opening = db.Column(Numeric(18,2), nullable=True)
    book_closing = db.Column(Numeric(18,2), nullable=True)
    prepared_by = db.Column(db.String(160))
    reviewed_by = db.Column(db.String(160))
    approved_by = db.Column(db.String(160))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)
    __table_args__ = (UniqueConstraint("account_id", "period", name="uq_bank_recon_account_period"),)

class BankReconBatch(db.Model):
    __tablename__ = "bank_recon_batches"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    source_type = db.Column(db.String(30), nullable=False) # BANK / GL / CASHBOOK
    filename = db.Column(db.String(255), nullable=False)
    uploaded_by = db.Column(db.String(160))
    uploaded_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    row_count = db.Column(db.Integer, nullable=False, default=0)

class BankReconTransaction(db.Model):
    __tablename__ = "bank_recon_transactions"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    batch_id = db.Column(db.Integer, ForeignKey("bank_recon_batches.id"), nullable=False, index=True)
    source_type = db.Column(db.String(20), nullable=False)
    transaction_date = db.Column(db.Date, nullable=False, index=True)
    value_date = db.Column(db.Date)
    reference = db.Column(db.String(180))
    normalized_reference = db.Column(db.String(180), index=True)
    cheque_number = db.Column(db.String(100), index=True)
    counterparty = db.Column(db.String(240), index=True)
    description = db.Column(db.String(1000))
    debit = db.Column(Numeric(18,2), nullable=False, default=0)
    credit = db.Column(Numeric(18,2), nullable=False, default=0)
    amount = db.Column(Numeric(18,2), nullable=False)
    running_balance = db.Column(Numeric(18,2))
    currency = db.Column(db.String(10), default="TZS")
    match_status = db.Column(db.String(30), nullable=False, default="Unmatched")
    is_opening_item = db.Column(db.Boolean, nullable=False, default=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    recon_period = db.relationship("BankReconPeriod")

class BankReconMatch(db.Model):
    __tablename__ = "bank_recon_matches"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    match_type = db.Column(db.String(30), nullable=False, default="one-to-one")
    method = db.Column(db.String(255), nullable=False)
    confidence = db.Column(db.String(30), nullable=False)
    amount = db.Column(Numeric(18,2), nullable=False)
    created_by = db.Column(db.String(160))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconMatchItem(db.Model):
    __tablename__ = "bank_recon_match_items"
    id = db.Column(db.Integer, primary_key=True)
    match_id = db.Column(db.Integer, ForeignKey("bank_recon_matches.id"), nullable=False, index=True)
    transaction_id = db.Column(db.Integer, ForeignKey("bank_recon_transactions.id"), nullable=False, unique=True, index=True)

class BankReconException(db.Model):
    __tablename__ = "bank_recon_exceptions"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    transaction_id = db.Column(db.Integer, ForeignKey("bank_recon_transactions.id"), nullable=True, index=True)
    category = db.Column(db.String(80), nullable=False, default="Unidentified Transactions")
    explanation = db.Column(db.Text)
    responsible_officer = db.Column(db.String(160))
    expected_resolution_date = db.Column(db.Date)
    status = db.Column(db.String(30), nullable=False, default="Open")
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconApproval(db.Model):
    __tablename__ = "bank_recon_approvals"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    action = db.Column(db.String(30), nullable=False)
    comments = db.Column(db.Text)
    actor = db.Column(db.String(160))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconAuditLog(db.Model):
    __tablename__ = "bank_recon_audit_logs"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=True, index=True)
    action = db.Column(db.String(100), nullable=False)
    details = db.Column(db.Text)
    actor = db.Column(db.String(160))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconAIAnalysis(db.Model):
    """Audit header for internal matching runs and optional external-AI runs."""
    __tablename__ = "bank_recon_ai_analyses"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    engine = db.Column(db.String(40), nullable=False, default="CETTP Internal")
    status = db.Column(db.String(30), nullable=False, default="Completed")
    examined_count = db.Column(db.Integer, nullable=False, default=0)
    suggestion_count = db.Column(db.Integer, nullable=False, default=0)
    summary = db.Column(db.Text)
    created_by = db.Column(db.String(160))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class BankReconAISuggestion(db.Model):
    """A proposal only; never a posted/confirmed reconciliation match."""
    __tablename__ = "bank_recon_ai_suggestions"
    id = db.Column(db.Integer, primary_key=True)
    analysis_id = db.Column(db.Integer, ForeignKey("bank_recon_ai_analyses.id"), nullable=False, index=True)
    period_id = db.Column(db.Integer, ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    bank_transaction_id = db.Column(db.Integer, ForeignKey("bank_recon_transactions.id"), nullable=False, index=True)
    book_transaction_id = db.Column(db.Integer, ForeignKey("bank_recon_transactions.id"), nullable=False, index=True)
    confidence = db.Column(db.Numeric(5,2), nullable=False, default=0)
    source = db.Column(db.String(30), nullable=False, default="Internal")
    classification = db.Column(db.String(40), nullable=False, default="Review")
    rationale = db.Column(db.Text)
    status = db.Column(db.String(30), nullable=False, default="Pending Review", index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    decided_at = db.Column(db.DateTime)
    decided_by = db.Column(db.String(160))

BANK_RECON_SEED = [
    ("108505487100","108505487100","STANDARD CHARTERED BANK (MAIN)","Filbert"),
    ("007008-AIRTEL","007008","EAZY BIMA AIRTEL","Filbert"),
    ("007008-VODACOM","007008","EAZY BIMA VODACOM","Filbert"),
    ("007008-YAS","007008","EAZY BIMA TIGO (YAS)","Filbert"),
    ("007008-HALOTEL","007008","EAZYBIMA HALOTEL","Filbert"),
    ("921417","921417","VODABIMA","Filbert"),
    ("60306065","60306065","SELCOM AC","Filbert"),
    ("052339200009","052339200009","BOA BANK","Filbert"),
]
BANK_RECON_EXCEPTION_CATEGORIES = [
    "Deposits in Transit","Outstanding Cheques","Bank Charges","VAT on Bank Charges","Direct Bank Credits",
    "Direct Bank Debits","Interest Income","Returned Cheques","Bank Errors",
    "GL / Cashbook Errors","Unidentified Transactions","Other Timing Differences"
]

def _bank_recon_access():
    if session.get("role") not in ("tax", "admin") and not session.get("is_admin"):
        abort(403)

def _bank_recon_admin():
    _bank_recon_access()
    if not session.get("is_admin"):
        abort(403)

def _bank_recon_audit(period_id, action, details=""):
    db.session.add(BankReconAuditLog(period_id=period_id, action=action,
        details=(details or "")[:4000], actor=session.get("actor_name","Unknown")))

def _bank_recon_normalize_ref(value):
    return re.sub(r"[^A-Z0-9]", "", (value or "").strip().upper())

def _bank_recon_parse_date(value):
    """Accept native Excel dates, Excel serials and common bank/ERP date strings."""
    if isinstance(value, datetime): return value.date()
    if isinstance(value, _date): return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel's 1900 date system; reject implausible serials.
        if 1 <= float(value) <= 100000:
            from openpyxl.utils.datetime import from_excel
            converted = from_excel(value)
            return converted.date() if isinstance(converted, datetime) else converted
    if value is None or str(value).strip()=="": raise ValueError("Transaction date is required")
    s=str(value).strip()
    formats=("%Y-%m-%d","%d/%m/%Y","%d-%m-%Y","%m/%d/%Y","%d.%m.%Y",
             "%d-%b-%y","%d-%b-%Y","%d %b %Y","%d %B %Y","%Y/%m/%d",
             "%d.%m.%y","%Y%m%d","%d-%m-%y")
    for fmt in formats:
        try: return datetime.strptime(s,fmt).date()
        except ValueError: pass
    try: return datetime.fromisoformat(s.replace("Z","+00:00")).date()
    except Exception: raise ValueError(f"Invalid date: {s}")

def _bank_recon_money(value):
    if value is None or str(value).strip()=="": return _Decimal("0.00")
    s=str(value).strip().replace(",","").replace("TZS","").replace(" ","")
    if s.startswith("(") and s.endswith(")"): s="-"+s[1:-1]
    return _Decimal(s).quantize(_Decimal("0.01"))

def _bank_recon_period(account_id, period):
    obj=BankReconPeriod.query.filter_by(account_id=account_id,period=period).first()
    if not obj:
        obj=BankReconPeriod(account_id=account_id,period=period,prepared_by=session.get("actor_name"))
        db.session.add(obj); db.session.flush()
    return obj

class _BankReconImportRows(list):
    """Transaction rows plus optional balances extracted from an ERP report."""
    def __init__(self, *args, opening_balance=None, closing_balance=None):
        super().__init__(*args)
        self.opening_balance = opening_balance
        self.closing_balance = closing_balance


def _bank_recon_read_file(file_storage):
    """Read CSV/XLSX exports, including the BR Detailed Account Analysis GL layout."""
    filename=secure_filename(file_storage.filename or "")
    ext=filename.rsplit(".",1)[-1].lower() if "." in filename else ""
    raw=file_storage.read()
    if ext=="csv":
        import io
        textdata=raw.decode("utf-8-sig", errors="replace")
        sample=textdata[:8192]
        try: dialect=csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except Exception: dialect=csv.excel
        matrix=list(csv.reader(io.StringIO(textdata), dialect))
    elif ext=="xlsx":
        wb=load_workbook(BytesIO(raw),read_only=True,data_only=True)
        matrix=[]; best_score=-1
        for ws in wb.worksheets:
            candidate=[list(r) for r in ws.iter_rows(max_row=40, values_only=True)]
            score=max((_bank_recon_header_row_score(r) for r in candidate), default=0)
            if score>best_score:
                best_score=score
                matrix=[list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        raise ValueError("Upload an Excel (.xlsx) or CSV (.csv) export. PDF and scanned-statement recognition are not enabled in this release.")
    if not matrix: return _BankReconImportRows()

    # Oracle/BR Detailed Account Analysis reports use merged cells, report
    # parameters above the table, and separate opening/closing balance rows.
    gl_header_index=None; gl_headers=[]
    for i,row in enumerate(matrix[:40]):
        normalized=[_bank_recon_header_key(v) for v in row]
        if "accountedamount" in normalized and "postingdate" in normalized and "gldate" in normalized:
            gl_header_index=i; gl_headers=normalized; break
    if gl_header_index is not None:
        def col(*names):
            return next((gl_headers.index(n) for n in names if n in gl_headers), None)
        ix={
            "gl_date":col("gldate"), "transaction_date":col("transactiondate"),
            "posting_date":col("postingdate"), "transaction_number":col("transactionnumber"),
            "document_number":col("documentnumber"), "batch_name":col("batchname"),
            "counterparty":col("suppliercustomername"), "transaction":col("transaction"),
            "description":col("transactiondescription"), "amount":col("accountedamount"),
            "currency":col("accountedcurrency"),
        }
        def cell(row,key):
            j=ix.get(key)
            return row[j] if j is not None and j<len(row) else None
        opening=closing=None; report_period=None
        for row in matrix[:gl_header_index+1]:
            label=str(row[0] or "").strip().lower() if row else ""
            if label.startswith("period") and len(row)>1 and row[1] not in (None, ""):
                try: report_period=_bank_recon_parse_date(row[1]).strftime("%Y-%m")
                except Exception: pass
        for row_index,row in enumerate(matrix[:gl_header_index+1]):
            label=str(row[0] or "").lower() if row else ""
            if "opening" in label and "balance" in label:
                # This export places the opening-balance label and its value
                # on two consecutive rows, with the value under Accounted Amount.
                candidates=[row]
                if row_index+1 < len(matrix): candidates.append(matrix[row_index+1])
                amount_col=ix.get("amount")
                for candidate in candidates:
                    values=([candidate[amount_col]] if amount_col is not None and amount_col<len(candidate) else []) + list(candidate[1:])
                    for v in values:
                        if v not in (None, ""):
                            try: opening=_bank_recon_money(v); break
                            except Exception: pass
                    if opening is not None: break
        out=[]
        for row in matrix[gl_header_index+1:]:
            label=str(row[0] or "").lower() if row else ""
            if "closing" in label and "balance" in label:
                # Closing balance is in the Accounted Amount column in this report.
                closing_value=cell(row,"amount")
                if closing_value in (None, ""):
                    for v in reversed(row):
                        if v not in (None, ""):
                            try: closing_value=v; break
                            except Exception: pass
                if closing_value not in (None, ""):
                    try: closing=_bank_recon_money(closing_value)
                    except Exception: pass
                continue
            if "report total" in label or "opening" in label or "closing" in label:
                continue
            # A transaction row must have a posting/effective date and a real
            # accounted amount. This excludes secondary headers and report totals.
            posting=cell(row,"posting_date")
            gl_date=cell(row,"gl_date")
            transaction_date=cell(row,"transaction_date")
            # Prefer GL Date when it belongs to the report month. Some Oracle
            # rows carry an old source GL Date but were posted in the report
            # month; for those, use Posting Date so the entry is not lost.
            tx_date=gl_date or posting or transaction_date
            if report_period:
                candidates=[gl_date,posting,transaction_date]
                tx_date=next((v for v in candidates if v not in (None, "") and
                    _bank_recon_parse_date(v).strftime("%Y-%m")==report_period), tx_date)
            raw_amount=cell(row,"amount")
            if tx_date in (None, "") or raw_amount in (None, ""):
                continue
            try:
                parsed_date=_bank_recon_parse_date(tx_date)
                accounted=_bank_recon_money(raw_amount)
            except Exception:
                continue
            if accounted==0: continue
            batch=cell(row,"batch_name")
            narrative=cell(row,"description")
            counterparty=cell(row,"counterparty")
            txn_type=cell(row,"transaction")
            description=" | ".join(str(v).strip() for v in (narrative,batch,counterparty,txn_type) if v not in (None, "") and str(v).strip())
            reference=cell(row,"transaction_number") or cell(row,"document_number") or batch or ""
            # This report is for the bank GL account: positive Accounted
            # Amount is a debit/increase in cash; negative is a credit/decrease.
            # Preserve the sign so bank withdrawals and GL credits are both
            # represented as negative cash impact.
            out.append({
                "GL Date":parsed_date, "Reference":str(reference),
                "Transaction Description":description,
                "Supplier/Customer Name":str(counterparty or "").strip(),
                "Counterparty":str(counterparty or "").strip(),
                "Amount":accounted,
                "Currency":cell(row,"currency") or "TZS",
            })
        if not out:
            raise ValueError("The BR Detailed Account Analysis headings were recognised, but no dated non-zero Accounted Amount transaction rows were found.")
        return _BankReconImportRows(out, opening_balance=opening, closing_balance=closing)

    header_index=max(range(min(len(matrix),40)), key=lambda i:_bank_recon_header_row_score(matrix[i]))
    headers=[str(v or "").strip() for v in matrix[header_index]]
    if _bank_recon_header_row_score(matrix[header_index]) < 2:
        raise ValueError("Could not confidently identify the transaction table headings. Use Assisted/Manual Mapping or check that the file contains a transaction table.")
    rows=[]
    summary_markers=(
        "total of entries", "report total", "grand total", "statement total",
        "total transactions", "closing balance", "opening balance",
        "balance brought forward", "balance carried forward", "balance b/f", "balance c/f",
    )
    for row in matrix[header_index+1:]:
        if not any(v is not None and str(v).strip() for v in row): continue
        if _bank_recon_header_row_score(row) >= 2: continue
        # Bank statements commonly append totals and closing-balance lines
        # below the transaction table. They are not transactions and often
        # intentionally have no transaction date.
        row_text=" ".join(str(v).strip().lower() for v in row if v is not None and str(v).strip())
        if any(marker in row_text for marker in summary_markers): continue
        rows.append({headers[i] if i<len(headers) and headers[i] else f"Column {i+1}": (row[i] if i<len(row) else None) for i in range(len(headers))})
    return _BankReconImportRows(rows)


def _bank_recon_header_row_score(values):
    text=" ".join(_bank_recon_header_key(v) for v in values if v is not None)
    groups=(
        ("date",("date","postingdate","transactiondate","valuedate","documentdate")),
        ("amount",("amount","debit","credit","withdrawal","deposit","paidin","paidout")),
        ("narrative",("description","narration","particulars","details","remarks","transaction")),
        ("reference",("reference","refno","documentno","voucherno","transactionid")),
        ("balance",("balance","runningbalance","closingbalance")),
    )
    score=0
    for _, aliases in groups:
        if any(a in text for a in aliases): score+=1
    return score

def _bank_recon_header_key(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())

def _bank_recon_pick(row, aliases):
    """Pick the first populated value from a list of normalized column aliases.

    Skipping blank cells is important for bank exports that contain both an
    operational date and a value date: use the preferred operational date,
    but fall back cleanly when that cell is blank.
    """
    lowered={_bank_recon_header_key(k):v for k,v in row.items()}
    for alias in aliases:
        key=_bank_recon_header_key(alias)
        if key in lowered:
            value=lowered[key]
            if value is not None and str(value).strip() != "":
                return value
    return None

def _bank_recon_signed_amount(tx):
    """Canonical cash impact: increases to cash are positive on both sources.
    Bank statement: credit/deposit positive, debit/withdrawal negative.
    GL/Cashbook: debit/increase positive, credit/decrease negative.
    """
    debit=_Decimal(str(getattr(tx, "debit", 0) or 0))
    credit=_Decimal(str(getattr(tx, "credit", 0) or 0))
    if debit != 0 or credit != 0:
        return (credit-debit) if tx.source_type == "BANK" else (debit-credit)
    return _Decimal(str(getattr(tx, "amount", 0) or 0))


def _bank_recon_import_rows(period, source_type, filename, rows, is_opening_item=False):
    aliases={
      # Prefer the bank's operational/transaction date. Value Date is a
      # fallback only, because it can legitimately differ from the date the
      # transaction was processed (and may fall in another reconciliation month).
      "date":["Operation Date","Oper. Date","Oper Date","Operational Date","Transaction Date","Transaction Dt","Trans Date","Trans. Date","Trans Dt","Txn Date","Date","GL Date","Accounting Date","Posting Date","Document Date","Journal Date","Effective Date","TransactionDate","PostingDate","Value Dt","Value Date","Entry Date","Created Date"],
      "value_date":["Value Date","Value date","ValueDate","Value Dt","Value Dt."],
      "reference":["Reference Number","Reference","Transaction Number","Document Number","Receipt Number","Voucher Number","Journal Number","Transaction ID","Bank Reference","Bank Ref","Ref No","Ref","Cheque No","Chq No","Batch Reference","External Reference"],
      "description":["Transaction Description","Description","Narration","Narrative","Batch Name","Supplier / Customer Name","Details","Particulars","Transaction Details","Remarks","Transaction Particulars","Payment Details","Beneficiary","Payer","Payee","Transaction Narrative"],
      "debit":["Debit","Dr","Debit Amount","Debit (TZS)","Debit Amount (TZS)","DR Amount","Withdrawal","Withdrawals","Paid Out","Payment","Money Out"],
      "credit":["Credit","Cr","Credit Amount","Credit (TZS)","Credit Amount (TZS)","CR Amount","Deposit","Deposits","Paid In","Receipt","Money In"],
      "amount":["Amount","Signed Amount","SignedAmount","Accounted Amount","AccountedAmount","Transaction Amount","Local Amount","LCY Amount","Net Amount","Value","Txn Amount","Trans Amount"],
      "balance":["Running Balance","Balance","Closing Balance","Available Balance","Ledger Balance","Book Balance"],
      "currency":["Currency"],
    }
    if not rows: raise ValueError("The uploaded file contains no transaction rows.")
    batch=BankReconBatch(period_id=period.id,source_type=source_type,filename=filename,
        uploaded_by=session.get("actor_name"),row_count=len(rows))
    db.session.add(batch); db.session.flush()
    count=0
    for idx,row in enumerate(rows, start=2):
        try:
            date_value=_bank_recon_pick(row,aliases["date"])
            if date_value in (None, ""):
                date_value=_bank_recon_pick(row,aliases["value_date"])
            d=_bank_recon_parse_date(date_value)
            if not is_opening_item and d.strftime("%Y-%m") != period.period:
                raise ValueError(f"Transaction date {d} is outside reconciliation month {period.period}. For older unresolved items, select Import as opening outstanding items.")
            debit=_bank_recon_money(_bank_recon_pick(row,aliases["debit"]))
            credit=_bank_recon_money(_bank_recon_pick(row,aliases["credit"]))
            amount_raw=_bank_recon_pick(row,aliases["amount"])
            # Canonical cash-impact convention: bank credits and GL debits are positive.
            indicator=str(_bank_recon_pick(row,["Dr/Cr","Debit/Credit","D/C","Transaction Type","Entry Type","Indicator","DC Indicator"]) or "").strip().lower()
            if debit != 0 or credit != 0:
                amount=(credit-debit) if source_type=="BANK" else (debit-credit)
            elif amount_raw not in (None,""):
                raw_amount=_bank_recon_money(amount_raw)
                if indicator in ("dr","debit","d","withdrawal","payment"):
                    amount=-abs(raw_amount) if source_type=="BANK" else abs(raw_amount)
                    debit=abs(raw_amount)
                elif indicator in ("cr","credit","c","deposit","receipt"):
                    amount=abs(raw_amount) if source_type=="BANK" else -abs(raw_amount)
                    credit=abs(raw_amount)
                else:
                    # Amount-only source convention supplied by the user:
                    # - Bank statement: positive = credit/deposit (cash increases);
                    #   negative = debit/withdrawal (cash decreases).
                    # - GL/Cashbook: positive = debit (cash increases);
                    #   negative = credit (cash decreases).
                    # Both are already expressed as canonical cash impact; preserve sign.
                    amount=raw_amount
                    if amount > 0:
                        if source_type=="BANK":
                            credit=abs(amount)
                        else:
                            debit=abs(amount)
                    elif amount < 0:
                        if source_type=="BANK":
                            debit=abs(amount)
                        else:
                            credit=abs(amount)
            else:
                amount=(credit-debit) if source_type=="BANK" else (debit-credit)
            if amount==0 and debit==0 and credit==0: continue
            ref=str(_bank_recon_pick(row,aliases["reference"]) or "").strip()
            desc=str(_bank_recon_pick(row,aliases["description"]) or "").strip()
            cheque=str(_bank_recon_pick(row,["Cheque Number","Cheque No","Cheque #","Chq No","Chq Number","Check Number","Check No"]) or "").strip()
            counterparty=str(_bank_recon_pick(row,["Counterparty","Counter Party","Beneficiary Name","Payer Name","Payee Name","Customer Name","Supplier Name","Supplier / Customer Name","Supplier/Customer Name","Vendor Name","Party Name","Account Name"]) or "").strip()
            if source_type=="BANK" and not counterparty:
                counterparty=_bank_recon_extract_payee(desc)
            tx=BankReconTransaction(period_id=period.id,batch_id=batch.id,source_type=source_type,
                transaction_date=d,value_date=(_bank_recon_parse_date(_bank_recon_pick(row,aliases["value_date"])) if _bank_recon_pick(row,aliases["value_date"]) else None),
                reference=ref,normalized_reference=_bank_recon_normalize_ref(ref),cheque_number=cheque,counterparty=counterparty,description=desc,
                debit=debit,credit=credit,amount=amount,
                running_balance=(_bank_recon_money(_bank_recon_pick(row,aliases["balance"])) if _bank_recon_pick(row,aliases["balance"]) not in (None,"") else None),
                currency=str(_bank_recon_pick(row,aliases["currency"]) or "TZS"),
                is_opening_item=bool(is_opening_item))
            db.session.add(tx); count+=1
        except Exception as exc:
            raise ValueError(f"Row {idx}: {exc}")
    batch.row_count=count
    period.status="Data Imported"
    _bank_recon_audit(period.id,"Import",f"{source_type}: {filename}; {count} transactions")
    return count


@app.route("/bank-reconciliation/period/<int:period_id>/transfer-detection", methods=["GET", "POST"])
def bank_recon_transfer_detection(period_id):
    _bank_recon_access()
    period = BankReconPeriod.query.get_or_404(period_id)
    if request.method == "POST":
        item = BankReconTransferDetection.query.filter_by(id=request.form.get("detection_id", type=int), period_id=period_id).first_or_404()
        decision = (request.form.get("decision") or "").strip()
        if decision not in {"Confirmed Reversal", "Confirmed Transfer", "Possible Duplicate", "Dismissed"}:
            flash("Please select a valid review decision.", "warning")
            return redirect(url_for("bank_recon_transfer_detection", period_id=period_id))
        item.review_status = decision
        item.reviewer = session.get("user_email") or session.get("username") or "Current user"
        item.reviewer_comment = (request.form.get("comment") or "").strip()[:4000]
        item.reviewed_at = datetime.utcnow()
        db.session.add(BankReconAuditLog(period_id=period_id, action="GL transfer/reversal review", details=f"Detection {item.id}: {decision}; {item.reviewer_comment}", actor=item.reviewer))
        db.session.commit()
        flash("Detection review decision saved to the reconciliation audit trail.", "success")
        return redirect(url_for("bank_recon_transfer_detection", period_id=period_id))
    # GL/CASHBOOK transactions only; detection proposes links, never reconciles or posts.
    entries = BankReconTransaction.query.filter_by(period_id=period_id).filter(BankReconTransaction.source_type.in_(["GL", "CASHBOOK"])).order_by(BankReconTransaction.transaction_date, BankReconTransaction.id).all()
    found = []
    for a in entries:
        for b in entries:
            if b.id <= a.id or a.currency != b.currency:
                continue
            amt_a, amt_b = abs(float(a.amount or 0)), abs(float(b.amount or 0))
            if not amt_a or abs(amt_a-amt_b) > 0.01:
                continue
            da = (a.description or "").lower()
            dbb = (b.description or "").lower()
            ra = (a.reference or "").strip().lower()
            rb = (b.reference or "").strip().lower()
            reversal_terms = ("reverse", "reversal", "failed transfer", "transfer return", "returned transfer")
            ref_link = bool(ra and ra in dbb) or bool(rb and rb in da)
            reversal_text = any(t in da or t in dbb for t in reversal_terms)
            days = abs((b.transaction_date-a.transaction_date).days)
            opposite = (float(a.debit or 0) > 0 and float(b.credit or 0) > 0) or (float(a.credit or 0) > 0 and float(b.debit or 0) > 0)
            same_direction = (float(a.debit or 0) > 0 and float(b.debit or 0) > 0) or (float(a.credit or 0) > 0 and float(b.credit or 0) > 0)
            score = (45 if ref_link else 0) + (25 if reversal_text else 0) + (20 if opposite else 10 if same_direction else 0) + (10 if days <= 14 else 5 if days <= 60 else 0)
            if score < 35:
                continue
            classification = "Likely Reversal" if (opposite and (ref_link or reversal_text)) else "Possible Duplicate / Incorrect Reversal" if same_direction else "Transfer Relationship – Review"
            explanation = f"Same absolute amount and currency; date gap {days} day(s); reference link={'yes' if ref_link else 'no'}; reversal wording={'yes' if reversal_text else 'no'}; debit/credit direction={'opposite' if opposite else 'same' if same_direction else 'unclear'}. This is a candidate only; verify statement movement."
            item = BankReconTransferDetection.query.filter_by(period_id=period_id, original_gl_id=a.id, related_gl_id=b.id).first()
            if not item:
                item = BankReconTransferDetection(period_id=period_id, original_gl_id=a.id, related_gl_id=b.id, classification=classification, confidence_score=score, explanation=explanation)
                db.session.add(item)
            else:
                item.classification, item.confidence_score, item.explanation = classification, score, explanation
            found.append(item)
    db.session.commit()
    return render_template("bank_recon_transfer_detection.html", period=period, account=BankReconAccount.query.get(period.account_id), detections=found)


class BankReconTransferDetection(db.Model):
    """Auditable, user-reviewed relationship between GL transfer/reversal entries."""
    __tablename__ = "bank_recon_transfer_detections"
    id = db.Column(db.Integer, primary_key=True)
    period_id = db.Column(db.Integer, db.ForeignKey("bank_recon_periods.id"), nullable=False, index=True)
    original_gl_id = db.Column(db.Integer, nullable=False, index=True)
    related_gl_id = db.Column(db.Integer, nullable=False, index=True)
    classification = db.Column(db.String(50), nullable=False, default="Review")
    confidence_score = db.Column(db.Integer, nullable=False, default=0)
    explanation = db.Column(db.Text, nullable=False)
    review_status = db.Column(db.String(30), nullable=False, default="Pending")
    reviewer = db.Column(db.String(160))
    reviewer_comment = db.Column(db.Text)
    reviewed_at = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    __table_args__ = (UniqueConstraint("period_id", "original_gl_id", "related_gl_id", name="uq_transfer_detection_pair"),)

@app.route("/bank-reconciliation")
def bank_recon_home():
    _bank_recon_access()
    month=request.args.get("month") or datetime.utcnow().strftime("%Y-%m")
    accounts=BankReconAccount.query.filter_by(active=True).order_by(BankReconAccount.account_name).all()
    periods=BankReconPeriod.query.filter_by(period=month).all()
    period_map={p.account_id:p for p in periods}
    period_ids=[p.id for p in periods]
    month_txs=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(period_ids)).all() if period_ids else []
    matched_lines=sum(1 for t in month_txs if t.match_status=="Matched")
    pending_review=sum(1 for t in month_txs if t.match_status=="Pending Review")
    unmatched=sum(1 for t in month_txs if t.match_status in ("Unmatched","Exception"))
    total_lines=len(month_txs)
    open_exceptions=BankReconException.query.filter(BankReconException.period_id.in_(period_ids),BankReconException.status.notin_(["Resolved","Included in Reconciliation"])).count() if period_ids else 0
    stats={"accounts":len(accounts),"reconciled":sum(1 for p in periods if p.status in ("Reconciled","Approved","Locked")),
           "pending":sum(1 for p in periods if p.status not in ("Reconciled","Approved","Locked")),
           "differences":sum(1 for p in periods if p.status=="Unreconciled"),
           "unmatched":unmatched,"suggested":pending_review,"matched":matched_lines,
           "match_rate":round((matched_lines/total_lines)*100,1) if total_lines else 0,
           "open_exceptions":open_exceptions,"transactions":total_lines}
    attention_accounts=[a for a in accounts if (period_map.get(a.id) and period_map[a.id].status not in ("Reconciled","Approved","Locked"))][:4]
    return render_template("bank_recon_home.html",accounts=accounts,period_map=period_map,month=month,stats=stats,attention_accounts=attention_accounts)

@app.route("/bank-reconciliation/seed", methods=["POST"])
def bank_recon_seed():
    _bank_recon_admin()
    for code,number,name,officer in BANK_RECON_SEED:
        if not BankReconAccount.query.filter_by(account_code=code).first():
            db.session.add(BankReconAccount(account_code=code,account_number=number,account_name=name,responsible_officer=officer))
    db.session.commit(); flash("Bank and collection account master checked; existing accounts were preserved.","success")
    return redirect(url_for("bank_recon_home"))

@app.route("/bank-reconciliation/accounts", methods=["POST"])
def bank_recon_account_add():
    _bank_recon_admin()
    code=request.form.get("account_code","").strip()
    number=request.form.get("account_number","").strip()
    name=request.form.get("account_name","").strip()
    if not code or not number or not name or BankReconAccount.query.filter_by(account_code=code).first():
        flash("Provide a unique account code, account number and account name.","danger")
    else:
        db.session.add(BankReconAccount(account_code=code,account_number=number,account_name=name,
            responsible_officer=request.form.get("responsible_officer","").strip() or "Filbert",
            gl_account_code=request.form.get("gl_account_code","").strip()))
        db.session.commit(); flash("Account added.","success")
    return redirect(url_for("bank_recon_home"))

@app.route("/bank-reconciliation/opening-items-template/<source_type>")
def bank_recon_opening_items_template(source_type):
    """Download a source-specific Excel template for first-time opening items."""
    _bank_recon_access()
    source_type=source_type.upper()
    if source_type not in ("BANK", "GL", "CASHBOOK"):
        abort(404)
    wb=Workbook()
    ws=wb.active
    ws.title="Opening Outstanding Items"
    headers=["Transaction Date","Reference Number","Cheque Number","Transaction Description","Counterparty","Debit","Credit","Signed Amount","Currency","Running Balance"]
    ws.append(headers)
    ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:J501"
    header_fill=PatternFill("solid", fgColor="17365D")
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=header_fill
        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    widths=[19,23,18,42,28,18,18,20,14,20]
    for i,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=width
    for row in range(2,502):
        ws.cell(row,1).number_format="DD-MMM-YYYY"
        for col in (6,7,8,10): ws.cell(row,col).number_format='#,##0.00;[Red](#,##0.00);-'
    ws.row_dimensions[1].height=32
    info=wb.create_sheet("Instructions")
    info.append(["CETTP – FIRST-TIME OPENING OUTSTANDING ITEMS"])
    info.append([f"Source selected for this template: {source_type}"])
    info.append(["Purpose","Load prior-period transactions that were still unresolved at the start of the reconciliation period."])
    info.append(["1. Transaction Date","Enter the original transaction date, not the date of import. Use an Excel date or DD-MMM-YYYY (e.g. 03-Nov-2026)."])
    info.append(["2. Source","This workbook is specific to the source shown above. Choose the same source in CETTP when uploading it."])
    info.append(["3. Debit / Credit","Enter amounts in the appropriate Debit or Credit column. Do not enter both for one transaction."])
    if source_type=="BANK":
        info.append(["4. Signed Amount (recommended)","Optional. If used, enter bank credits as positive and bank debits as negative. If blank, CETTP calculates Credit minus Debit."])
    elif source_type=="GL":
        info.append(["4. Signed Amount (recommended)","For a bank GL asset account, enter GL debits as positive and GL credits as negative. If blank, CETTP calculates Credit minus Debit; therefore use Signed Amount where the GL sign convention requires it."])
    else:
        info.append(["4. Signed Amount (recommended)","Enter receipts/inflows as positive and payments/outflows as negative. If blank, CETTP calculates Credit minus Debit."])
    info.append(["5. Reference / Description","Provide the original bank reference, journal/document number, cheque number, narration and counterparty where available. These improve matching."])
    info.append(["6. Currency","Use the transaction currency, e.g. TZS, USD or EUR. Defaults to TZS if left blank."])
    info.append(["7. Running Balance","Optional. Enter only where available in the original source statement/report."])
    info.append(["8. No sample transactions","The data sheet is intentionally blank. Do not add totals, opening/closing balance rows or sample lines."])
    info.append(["9. Upload","In CETTP open the relevant account and reconciliation month, select Import Transactions, choose this source, tick Import as opening outstanding items, and upload the workbook."])
    info.column_dimensions["A"].width=34
    info.column_dimensions["B"].width=112
    for row in info.iter_rows():
        for cell in row:
            cell.alignment=Alignment(vertical="top",wrap_text=True)
    info["A1"].font=Font(bold=True,size=14,color="17365D")
    info.merge_cells("A1:B1")
    for cell in info[2]: cell.font=Font(bold=True,color="008000")
    for r in range(3,info.max_row+1): info.row_dimensions[r].height=32
    out=BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=f"CETTP_{source_type}_Opening_Outstanding_Items_Template.xlsx")


@app.route("/bank-reconciliation/account/<int:account_id>/period", methods=["GET","POST"])
def bank_recon_period(account_id):
    _bank_recon_access()
    account=BankReconAccount.query.get_or_404(account_id)
    month=request.values.get("month") or datetime.utcnow().strftime("%Y-%m")
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])",month): abort(400)
    period=_bank_recon_period(account.id,month); db.session.commit()
    if request.method=="POST":
        if period.status in ("Approved","Locked"):
            flash("This period is approved/locked. An Administrator must reopen it.","warning")
            return redirect(url_for("bank_recon_period",account_id=account.id,month=month))
        upload=request.files.get("file")
        source=request.form.get("source_type","")
        if source not in ("BANK","GL","CASHBOOK") or not upload or not upload.filename:
            flash("Select a source type and upload a statement or cashbook file.","danger")
        else:
            try:
                rows=_bank_recon_read_file(upload)
                is_opening=request.form.get("opening_outstanding") == "1"
                count=_bank_recon_import_rows(period,source,secure_filename(upload.filename),rows,is_opening_item=is_opening)
                if source=="GL" and not is_opening:
                    if getattr(rows,"opening_balance",None) is not None and period.book_opening is None:
                        period.book_opening=rows.opening_balance
                    if getattr(rows,"closing_balance",None) is not None and period.book_closing is None:
                        period.book_closing=rows.closing_balance
                db.session.commit(); flash(f"Imported {count} {'opening outstanding items' if is_opening else 'transactions'}.","success")
            except Exception as exc:
                db.session.rollback(); flash(f"Import failed; no rows from this batch were committed: {exc}","danger")
        return redirect(url_for("bank_recon_period",account_id=account.id,month=month))
    all_txs=BankReconTransaction.query.filter_by(period_id=period.id).order_by(BankReconTransaction.transaction_date.desc(),BankReconTransaction.id.desc()).all()
    view=(request.args.get("view") or "unmatched").lower()
    if view not in ("all","matched","unmatched"): view="unmatched"
    filtered_txs=all_txs if view=="all" else ([t for t in all_txs if t.match_status=="Matched"] if view=="matched" else [t for t in all_txs if t.match_status not in ("Matched","Resolved")])
    exceptions_all=BankReconException.query.filter_by(period_id=period.id).order_by(BankReconException.created_at.desc()).all()
    matches=BankReconMatch.query.filter_by(period_id=period.id).all()
    prior_period_ids=[r.id for r in BankReconPeriod.query.filter(BankReconPeriod.account_id==account.id, BankReconPeriod.period<period.period).all()]
    prior_transactions=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_period_ids)).all() if prior_period_ids else []
    # Opening items are prior-period lines still open at start of this month, including those cleared in this month.
    current_match_ids={m.id for m in matches}
    current_match_tx_ids={i.transaction_id for i in BankReconMatchItem.query.filter(BankReconMatchItem.match_id.in_(current_match_ids)).all()} if current_match_ids else set()
    resolved_audits=BankReconAuditLog.query.filter_by(period_id=period.id,action="Outstanding item resolved").all()
    resolved_prior_ids=set()
    for audit in resolved_audits:
        found=re.search(r"Transaction (\d+);",audit.details or "")
        if found: resolved_prior_ids.add(int(found.group(1)))
    cleared_prior_ids=current_match_tx_ids | resolved_prior_ids
    imported_opening=[t for t in all_txs if t.is_opening_item]
    opening_items=[t for t in prior_transactions if t.match_status not in ("Matched","Resolved") or t.id in cleared_prior_ids] + imported_opening
    cleared_prior=[t for t in prior_transactions if t.id in cleared_prior_ids and t.match_status in ("Matched","Resolved")]
    carryforward_open=[t for t in prior_transactions if t.match_status not in ("Matched","Resolved")] + [t for t in imported_opening if t.match_status not in ("Matched","Resolved")]
    matched_groups=[]
    for m in matches:
        members=[BankReconTransaction.query.get(i.transaction_id) for i in BankReconMatchItem.query.filter_by(match_id=m.id).all()]
        members=[t for t in members if t]
        bside=sorted([t for t in members if t.source_type=="BANK"],key=lambda t:(t.transaction_date,t.id))
        cside=sorted([t for t in members if t.source_type in ("GL","CASHBOOK")],key=lambda t:(t.transaction_date,t.id))
        matched_groups.append({"match":m,"bank":bside,"books":cside})
    bank_count=sum(1 for t in all_txs if t.source_type=="BANK")
    book_count=sum(1 for t in all_txs if t.source_type in ("GL","CASHBOOK"))
    matched_count=sum(1 for t in all_txs if t.match_status=="Matched")
    unmatched_count=sum(1 for t in all_txs if t.match_status not in ("Matched","Resolved"))
    # Render the complete selected transaction and exception lists in scrollable
    # containers. This removes page navigation and prevents users missing rows.
    page_size=10  # retained for template/backward compatibility only
    tx_page=1; exception_page=1
    tx_pages=1; exception_pages=1
    page_txs=filtered_txs
    page_exceptions=exceptions_all
    manual_match_txs=all_txs+[t for t in carryforward_open if t.period_id != period.id]
    manual_match_amounts={t.id: float(_bank_recon_signed_amount(t)) for t in manual_match_txs}
    # Manual matching lists are ordered by absolute transaction value, largest first.
    # Absolute values keep debit/credit sign conventions from splitting large values.
    manual_match_txs.sort(key=lambda t: (abs(manual_match_amounts.get(t.id, 0.0)), t.transaction_date or date.min, t.id), reverse=True)
    transaction_signed_amounts={t.id: float(_bank_recon_signed_amount(t)) for t in manual_match_txs}
    ai_suggestions=BankReconAISuggestion.query.filter_by(period_id=period.id).order_by(BankReconAISuggestion.created_at.desc()).limit(100).all()
    ai_transactions={t.id:t for t in BankReconTransaction.query.filter(BankReconTransaction.id.in_({x.bank_transaction_id for x in ai_suggestions}|{x.book_transaction_id for x in ai_suggestions})).all()} if ai_suggestions else {}
    latest_ai_analysis=BankReconAIAnalysis.query.filter_by(period_id=period.id).order_by(BankReconAIAnalysis.created_at.desc()).first()
    return render_template("bank_recon_period.html",account=account,period=period,txs=page_txs,all_txs=all_txs,
        exceptions=page_exceptions,matches=matches,matched_groups=matched_groups,carryforward_open=carryforward_open,manual_match_txs=manual_match_txs,manual_match_amounts=manual_match_amounts,transaction_signed_amounts=transaction_signed_amounts,
        opening_outstanding=opening_items,cleared_prior=cleared_prior,
        opening_bank_amount=sum((_bank_recon_signed_amount(t) for t in opening_items if t.source_type=="BANK"),_Decimal("0.00")),
        opening_book_amount=sum((_bank_recon_signed_amount(t) for t in opening_items if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        cleared_bank_amount=sum((_bank_recon_signed_amount(t) for t in cleared_prior if t.source_type=="BANK"),_Decimal("0.00")),
        cleared_book_amount=sum((_bank_recon_signed_amount(t) for t in cleared_prior if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        new_unmatched=[t for t in all_txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved")],
        bank_count=bank_count,book_count=book_count,matched_count=matched_count,
        unmatched_count=unmatched_count,current_view=view,categories=BANK_RECON_EXCEPTION_CATEGORIES,
        today_date=date.today(),tx_page=tx_page,tx_pages=tx_pages,tx_total=len(filtered_txs),exception_page=exception_page,
        exception_pages=exception_pages,exception_total=len(exceptions_all),page_size=page_size,
        ai_suggestions=ai_suggestions,ai_transactions=ai_transactions,latest_ai_analysis=latest_ai_analysis,
        external_ai_available=bool(os.environ.get("OPENAI_API_KEY")))

def _bank_recon_desc_similarity(a, b):
    aa=re.sub(r"[^a-z0-9 ]", " ", (a or "").lower())
    bb=re.sub(r"[^a-z0-9 ]", " ", (b or "").lower())
    aa=" ".join(aa.split()); bb=" ".join(bb.split())
    if not aa or not bb: return 0.0
    seq=SequenceMatcher(None,aa,bb).ratio()
    ta=set(aa.split()); tb=set(bb.split())
    jaccard=len(ta & tb)/max(1,len(ta | tb))
    return max(seq,jaccard)

def _bank_recon_select_exact_candidate(candidates):
    """Select a unique exact accounting candidate without relying on AI confidence.

    Candidate tuple: (score, date_delta, transaction, reason, reference_or_cheque_match).
    Exact reference/cheque ranks first, then combined evidence score, then date proximity.
    Equal top ranks remain ambiguous for user review.
    """
    if not candidates:
        return None, False
    ranked=sorted(candidates, key=lambda x:(-(1 if x[4] else 0), -x[0], x[1]))
    best=ranked[0]
    best_rank=((1 if best[4] else 0), best[0], best[1])
    ambiguous=sum(1 for item in ranked if ((1 if item[4] else 0), item[0], item[1])==best_rank)>1
    return best, ambiguous


def _bank_recon_extract_payee(description):
    """Extract the payee prefix from common bank narrations."""
    text=str(description or "").strip()
    if not text:
        return ""
    first=re.split(r"[|;]", text, maxsplit=1)[0].strip()
    first=re.sub(r"^\s*\d{5,}\s+", "", first)
    first=re.sub(r"^\s*(?:RTGS|EFT|TT|TRANSFER|PAYMENT)\s*[-:]?\s*", "", first, flags=re.I)
    return re.sub(r"\s+", " ", first).strip(" -:|")


def _bank_recon_party_similarity(a, b):
    """Compare payee/supplier names ignoring legal suffixes and minor variants."""
    ignored={"limited","ltd","company","co","plc","inc","llp","the","and","of","tz","tanzania"}
    def tokens(value):
        value=re.sub(r"[^a-z0-9 ]", " ", str(value or "").lower())
        words=[w for w in value.split() if w not in ignored]
        return {w[:-1] if len(w)>4 and w.endswith("s") else w for w in words}
    ta,tb=tokens(a),tokens(b)
    if not ta or not tb:
        return 0.0
    overlap=len(ta & tb)
    containment=overlap/max(1,min(len(ta),len(tb)))
    jaccard=overlap/max(1,len(ta | tb))
    sequence=SequenceMatcher(None," ".join(sorted(ta))," ".join(sorted(tb))).ratio()
    return max(containment*0.88,jaccard,sequence)


def _bank_recon_candidate_score(bank_tx, book_tx, tolerance):
    """Score a bank-to-cashbook candidate using independent evidence; amount/direction is mandatory."""
    if bank_tx.currency and book_tx.currency and bank_tx.currency.upper()!=book_tx.currency.upper():
        return None
    ba=_bank_recon_signed_amount(bank_tx); ga=_bank_recon_signed_amount(book_tx)
    if abs(ba-ga)>_Decimal("0.01"):
        return None
    delta=abs((bank_tx.transaction_date-book_tx.transaction_date).days)
    ref_match=bool(bank_tx.normalized_reference and book_tx.normalized_reference and bank_tx.normalized_reference==book_tx.normalized_reference)
    cheque_a=_bank_recon_normalize_ref(getattr(bank_tx,"cheque_number",None))
    cheque_b=_bank_recon_normalize_ref(getattr(book_tx,"cheque_number",None))
    cheque_match=bool(cheque_a and cheque_b and cheque_a==cheque_b)
    desc=_bank_recon_desc_similarity(bank_tx.description,book_tx.description)
    cp_a=(getattr(bank_tx,"counterparty",None) or "").strip().lower()
    cp_b=(getattr(book_tx,"counterparty",None) or "").strip().lower()
    cp_match=bool(cp_a and cp_b and _bank_recon_desc_similarity(cp_a,cp_b)>=0.80)
    bank_payee=cp_a or _bank_recon_extract_payee(bank_tx.description)
    supplier_name=cp_b
    party_similarity=_bank_recon_party_similarity(bank_payee,supplier_name)
    party_strong=bool(bank_payee and supplier_name and party_similarity>=0.78)
    # Date may differ across posting/value dates; an exact cheque/reference can bridge a wider gap.
    if delta>max(tolerance,7) and not (ref_match or cheque_match):
        return None
    # Exact cash-impact amount, currency and accounting direction form the core
    # evidence. A short posting/value-date lag must not make an otherwise clear
    # transaction fail (e.g. bank 28-Nov vs GL 30-Nov).
    date_score=max(0,30-(5*delta)) if delta<=tolerance else 0
    desc_score=5*desc
    party_score=18*party_similarity if bank_payee and supplier_name else 0
    score=min(100,60+date_score+(10 if ref_match else 0)+(10 if cheque_match else 0)+(5 if cp_match else 0)+desc_score+party_score)
    reasons=["Exact cash-impact amount and currency", "Correct correspondence: GL debit ↔ Bank credit; GL credit ↔ Bank debit", ("Same date" if delta==0 else f"Date difference: {delta} day(s)")]
    if ref_match: reasons.append("Reference number agrees")
    if cheque_match: reasons.append("Cheque number agrees")
    if cp_match: reasons.append("Counterparty agrees")
    if bank_payee and supplier_name:
        reasons.append(f"Payee/supplier name similarity {party_similarity:.0%}")
        if party_strong: reasons.append("Strong payee-to-supplier name match")
    if desc>=0.55: reasons.append(f"Narration similarity {desc:.0%}")
    return round(score,1),delta,"; ".join(reasons),ref_match or cheque_match


def _bank_recon_ai_candidate_evidence(bank_tx, book_tx, tolerance):
    """Return internal evidence score. Accounting direction/amount/currency are hard gates."""
    scored=_bank_recon_candidate_score(bank_tx,book_tx,tolerance)
    if not scored: return None
    score,delta,reasons,strong_ref=scored
    # AI review must be able to investigate exact accounting candidates even
    # when references/narrations differ. Keep amount, direction and currency as
    # hard safeguards, but do not cap an otherwise valid candidate at 79% just
    # because the source systems use different descriptions.
    desc=_bank_recon_desc_similarity(bank_tx.description,book_tx.description)
    cp_a=(bank_tx.counterparty or "").strip().lower(); cp_b=(book_tx.counterparty or "").strip().lower()
    cp=bool(cp_a and cp_b and _bank_recon_desc_similarity(cp_a,cp_b)>=.80)
    evidence=[]
    if strong_ref: evidence.append("Reference or cheque agrees")
    if delta==0: evidence.append("Same transaction date")
    elif delta<=tolerance: evidence.append(f"Date within {delta} day(s)")
    elif delta<=7: evidence.append(f"Posting/value date differs by {delta} day(s)")
    if desc>=.55: evidence.append(f"Narration similarity {desc:.0%}")
    else: evidence.append("Narrations differ; exact accounting amount/direction retained as primary evidence")
    if cp: evidence.append("Counterparty agrees")
    # A near-date exact amount/currency/direction candidate remains eligible for
    # AI review even when narration and reference fields are not alike.
    score=max(float(score),75.0-(2.0*delta))
    return round(min(100.0,score),1),"; ".join(evidence) or "Exact cash impact and currency"


@app.route("/bank-reconciliation/period/<int:period_id>/ai-analyse", methods=["POST"])
def bank_recon_ai_analyse(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"):
        flash("This period is approved/locked. Reopen it before running analysis.","warning")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    tolerance=max(0,min(10,int(period.date_tolerance or 3)))
    bank=BankReconTransaction.query.filter(BankReconTransaction.source_type=="BANK",BankReconTransaction.match_status=="Unmatched").filter(
        BankReconTransaction.period_id.in_([period.id]+[x.id for x in BankReconPeriod.query.filter(BankReconPeriod.account_id==period.account_id,BankReconPeriod.period<period.period).all()])).all()
    books=BankReconTransaction.query.filter(BankReconTransaction.source_type.in_(["GL","CASHBOOK"]),BankReconTransaction.match_status=="Unmatched").filter(
        BankReconTransaction.period_id.in_([period.id]+[x.id for x in BankReconPeriod.query.filter(BankReconPeriod.account_id==period.account_id,BankReconPeriod.period<period.period).all()])).all()
    run=BankReconAIAnalysis(period_id=period.id,engine="CETTP Internal",status="Completed",created_by=session.get("actor_name","Unknown"))
    db.session.add(run); db.session.flush()
    # Only create fresh suggestions for this period/run. Prior decisions remain preserved.
    made=0; examined=0; complex_count=0
    used_bank=set(); used_book=set()
    for b in bank:
        candidates=[]
        for g in books:
            if g.id in used_book or (b.id==g.id): continue
            evidence=_bank_recon_ai_candidate_evidence(b,g,tolerance)
            if evidence:
                candidates.append((evidence[0],g,evidence[1]))
        examined+=1
        candidates.sort(key=lambda x:x[0],reverse=True)
        if not candidates: continue
        best=candidates[0]
        runner=candidates[1][0] if len(candidates)>1 else 0
        ambiguous=(len(candidates)>1 and best[0]-runner<8)
        if ambiguous or best[0]<65: complex_count+=1
        # AI suggestions include near-date exact accounting candidates even when
        # narration/reference text differs. Ambiguous candidates remain for review.
        if ambiguous or best[0]<65: continue
        classification="High Confidence – Review" if best[0]>=90 else "Medium Confidence – Review"
        # Avoid duplicate active proposals for the same transaction pair.
        exists=BankReconAISuggestion.query.filter_by(period_id=period.id,bank_transaction_id=b.id,book_transaction_id=best[1].id,status="Pending Review").first()
        if exists: continue
        db.session.add(BankReconAISuggestion(analysis_id=run.id,period_id=period.id,bank_transaction_id=b.id,
            book_transaction_id=best[1].id,confidence=best[0],source="Internal",classification=classification,
            rationale=best[2]+("; competing candidates require manual review" if ambiguous else "")))
        used_bank.add(b.id); used_book.add(best[1].id); made+=1
    run.examined_count=examined; run.suggestion_count=made
    run.summary=f"Examined {examined} unmatched bank lines; generated {made} internal suggestions; {complex_count} items require closer review. No matches were confirmed."
    _bank_recon_audit(period.id,"Internal AI analysis completed",run.summary)
    db.session.commit()
    flash(run.summary,"success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")


@app.route("/bank-reconciliation/period/<int:period_id>/ai-complex-review", methods=["POST"])
def bank_recon_ai_complex_review(period_id):
    """Optional external-AI interpretation for ambiguous and lower-confidence amount-compatible candidates."""
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    api_key=os.environ.get("OPENAI_API_KEY")
    if not api_key:
        flash("External AI is not configured. Set OPENAI_API_KEY in Render to enable complex-case review.","warning")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")
    prior_ids=[x.id for x in BankReconPeriod.query.filter(BankReconPeriod.account_id==period.account_id,BankReconPeriod.period<period.period).all()]
    period_ids=prior_ids+[period.id]
    banks=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(period_ids),BankReconTransaction.source_type=="BANK",BankReconTransaction.match_status=="Unmatched").all()
    books=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(period_ids),BankReconTransaction.source_type.in_(["GL","CASHBOOK"]),BankReconTransaction.match_status=="Unmatched").all()
    def safe_desc(value):
        # Preserve useful semantic words for AI while stripping numeric references,
        # account-like IDs, punctuation and common corporate filler terms.
        raw=(value or "").lower()
        words=re.findall(r"[a-z]{3,}",raw)
        stop={"the","and","for","from","with","limited","ltd","company","co","pobox",
              "britam","insurance","tanzania","dar","salaam","bank","account","payment","pay"}
        cleaned=[]
        for word in words:
            if word not in stop and word not in cleaned:
                cleaned.append(word)
        return " ".join(cleaned[:18])[:180]
    payload=[]; bank_lookup={}; book_lookup={}; allowed_pairs=set(); bank_tokens={}; book_tokens={}
    tolerance=max(0,min(10,int(period.date_tolerance or 3)))
    for b in banks:
        pool=[]
        for g in books:
            if b.currency and g.currency and b.currency.upper()!=g.currency.upper(): continue
            if abs(_bank_recon_signed_amount(b)-_bank_recon_signed_amount(g))>_Decimal("0.01"): continue
            ev=_bank_recon_ai_candidate_evidence(b,g,tolerance)
            if ev: pool.append((ev[0],g,ev[1]))
        pool.sort(key=lambda x:x[0],reverse=True)
        ambiguous=(len(pool)>1 and (pool[0][0]-pool[1][0])<8)
        # Include a unique candidate below the automatic-match confidence band;
        # this is where semantic AI review can add value.
        if not pool or (not ambiguous and pool[0][0]>=80): continue
        btoken=bank_tokens.setdefault(b.id,f"B{len(bank_tokens)+1:03d}")
        bdata={"id":btoken,"date":str(b.transaction_date),"amount":str(abs(_bank_recon_signed_amount(b))),"currency":b.currency or "TZS","description_tags":safe_desc(b.description)}
        candidates=[]
        for score,g,evidence in pool[:5]:
            gtoken=book_tokens.setdefault(g.id,f"G{len(book_tokens)+1:03d}")
            gdata={"id":gtoken,"date":str(g.transaction_date),"amount":str(abs(_bank_recon_signed_amount(g))),"currency":g.currency or "TZS","description_tags":safe_desc(g.description)}
            candidates.append(gdata); book_lookup[gtoken]=g; allowed_pairs.add((btoken,gtoken))
        payload.append({"bank":bdata,"candidates":candidates}); bank_lookup[btoken]=b
        if len(payload)>=25: break
    if not payload:
        flash("No lower-confidence or ambiguous candidates were found for external AI review. Routine matches remain within CETTP.","info")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")
    prompt=("You are assisting a bank reconciliation reviewer. Select only a clearly defensible one-to-one bank-to-GL candidate from the supplied candidates. "
        "Do not invent IDs, split transactions, infer missing amounts, or propose a match when evidence is insufficient. "
        "Amounts, cash direction and currencies have already been validated by CETTP. Compare date proximity and anonymised narration keywords; different wording can describe the same underlying transaction. "
        "Return JSON only: {\"pairs\":[{\"bank_id\":string,\"book_id\":string,\"reason\":string}]} . "
        "Use at most one book line per bank line and one bank line per book line. Omit uncertain cases. Data: "+json.dumps(payload,ensure_ascii=False))
    model=os.environ.get("OPENAI_RECON_MODEL","gpt-4.1-mini")
    body=json.dumps({"model":model,"input":prompt,"text":{"format":{"type":"json_object"}}}).encode("utf-8")
    req=urllib.request.Request("https://api.openai.com/v1/responses",data=body,headers={"Authorization":"Bearer "+api_key,"Content-Type":"application/json"},method="POST")
    try:
        with urllib.request.urlopen(req,timeout=35) as response: result=json.loads(response.read().decode("utf-8"))
        output=result.get("output_text")
        if not output:
            chunks=[]
            for item in result.get("output",[]):
                for content in item.get("content",[]):
                    if content.get("type") in ("output_text","text"): chunks.append(content.get("text",""))
            output="\n".join(chunks)
        parsed=json.loads(output or "{}")
        pairs=parsed.get("pairs",[])
    except Exception as exc:
        logger.warning("External bank reconciliation AI review failed: %s",exc)
        flash("External AI review could not be completed. Internal CETTP matching remains available; no reconciliation data was changed.","warning")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")
    run=BankReconAIAnalysis(period_id=period.id,engine="External AI – Complex Cases",status="Completed",examined_count=len(payload),created_by=session.get("actor_name","Unknown"))
    db.session.add(run); db.session.flush()
    made=0; used_b=set(); used_g=set()
    for pair in pairs:
        try: bid=str(pair.get("bank_id")); gid=str(pair.get("book_id"))
        except (TypeError,ValueError,AttributeError): continue
        b=bank_lookup.get(bid); g=book_lookup.get(gid)
        if not b or not g or (bid,gid) not in allowed_pairs or bid in used_b or gid in used_g: continue
        if b.match_status!="Unmatched" or g.match_status!="Unmatched" or b.source_type!="BANK" or g.source_type not in ("GL","CASHBOOK"): continue
        if (b.currency or "TZS").upper()!=(g.currency or "TZS").upper() or abs(_bank_recon_signed_amount(b)-_bank_recon_signed_amount(g))>_Decimal("0.01"): continue
        if BankReconAISuggestion.query.filter_by(period_id=period.id,bank_transaction_id=b.id,book_transaction_id=g.id,status="Pending Review").first(): continue
        rationale=(str(pair.get("reason") or "External AI identified a potentially corresponding description/date pattern")[:700]+"; amount, direction and currency independently validated by CETTP")
        db.session.add(BankReconAISuggestion(analysis_id=run.id,period_id=period.id,bank_transaction_id=bid,book_transaction_id=gid,confidence=75,source="External AI",classification="External AI – Human Review",rationale=rationale))
        used_b.add(bid); used_g.add(gid); made+=1
    run.suggestion_count=made; run.summary=f"External AI reviewed {len(payload)} complex bank lines and returned {made} candidate suggestion(s); all require human confirmation."
    _bank_recon_audit(period.id,"External AI complex-case review",run.summary)
    db.session.commit()
    flash(run.summary,"success" if made else "info")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")


@app.route("/bank-reconciliation/period/<int:period_id>/ai-suggestions/<int:suggestion_id>/accept", methods=["POST"])
def bank_recon_ai_accept(period_id,suggestion_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    suggestion=BankReconAISuggestion.query.filter_by(id=suggestion_id,period_id=period.id).first_or_404()
    if period.status in ("Approved","Locked") or suggestion.status!="Pending Review": abort(403)
    bank=BankReconTransaction.query.get_or_404(suggestion.bank_transaction_id)
    book=BankReconTransaction.query.get_or_404(suggestion.book_transaction_id)
    already_linked = BankReconMatchItem.query.filter(BankReconMatchItem.transaction_id.in_([bank.id, book.id])).first()
    if bank.match_status!="Unmatched" or book.match_status!="Unmatched" or already_linked:
        suggestion.status="Stale – Transaction Used"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown")
        db.session.commit(); flash("Suggestion was not applied because one transaction is no longer unmatched or is already linked to a match.","warning")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")
    if bank.source_type!="BANK" or book.source_type not in ("GL","CASHBOOK") or (bank.currency or "TZS").upper()!=(book.currency or "TZS").upper() or abs(_bank_recon_signed_amount(bank)-_bank_recon_signed_amount(book))>_Decimal("0.01"):
        abort(400)
    match_method=f"Human accepted CETTP AI suggestion #{suggestion.id}: {suggestion.rationale or ''}"[:255]
    match=BankReconMatch(period_id=period.id,match_type="one-to-one",method=match_method,confidence=f"AI {float(suggestion.confidence):.1f}% Confirmed",amount=abs(_bank_recon_signed_amount(bank)),created_by=session.get("actor_name"))
    db.session.add(match); db.session.flush()
    db.session.add_all([BankReconMatchItem(match_id=match.id,transaction_id=bank.id),BankReconMatchItem(match_id=match.id,transaction_id=book.id)])
    bank.match_status="Matched"; book.match_status="Matched"
    suggestion.status="Accepted"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown")
    _bank_recon_audit(period.id,"AI suggestion accepted",f"Suggestion {suggestion.id}; match {match.id}; bank transaction {bank.id}; GL/Cashbook transaction {book.id}; confidence {suggestion.confidence}%; accepted by {session.get('actor_name','Unknown')}")
    db.session.commit(); flash("AI suggestion validated and matched after your confirmation.","success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")


@app.route("/bank-reconciliation/period/<int:period_id>/ai-suggestions/bulk-accept", methods=["POST"])
def bank_recon_ai_bulk_accept(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"):
        abort(403)
    action=request.form.get("bulk_action","selected")
    if action=="all":
        suggestions=BankReconAISuggestion.query.filter_by(period_id=period.id,status="Pending Review").order_by(BankReconAISuggestion.id.asc()).all()
    else:
        raw_ids=request.form.getlist("suggestion_ids")
        ids=[]
        for raw in raw_ids:
            try: ids.append(int(raw))
            except (TypeError,ValueError): continue
        suggestions=BankReconAISuggestion.query.filter(BankReconAISuggestion.period_id==period.id,BankReconAISuggestion.status=="Pending Review",BankReconAISuggestion.id.in_(ids)).order_by(BankReconAISuggestion.id.asc()).all() if ids else []
    accepted=0; skipped=0; details=[]
    for suggestion in suggestions:
        bank=BankReconTransaction.query.get(suggestion.bank_transaction_id)
        book=BankReconTransaction.query.get(suggestion.book_transaction_id)
        if not bank or not book:
            suggestion.status="Stale – Transaction Missing"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown"); skipped+=1; details.append(f"Suggestion {suggestion.id}: missing transaction"); continue
        already_linked=BankReconMatchItem.query.filter(BankReconMatchItem.transaction_id.in_([bank.id,book.id])).first()
        if bank.match_status!="Unmatched" or book.match_status!="Unmatched" or already_linked:
            suggestion.status="Stale – Transaction Used"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown"); skipped+=1; details.append(f"Suggestion {suggestion.id}: transaction already matched"); continue
        if bank.source_type!="BANK" or book.source_type not in ("GL","CASHBOOK") or (bank.currency or "TZS").upper()!=(book.currency or "TZS").upper() or abs(_bank_recon_signed_amount(bank)-_bank_recon_signed_amount(book))>_Decimal("0.01"):
            skipped+=1; details.append(f"Suggestion {suggestion.id}: source, currency or amount validation failed"); continue
        match_method=f"Human bulk-accepted CETTP AI suggestion #{suggestion.id}: {suggestion.rationale or ''}"[:255]
        match=BankReconMatch(period_id=period.id,match_type="one-to-one",method=match_method,confidence=f"AI {float(suggestion.confidence):.1f}% Confirmed",amount=abs(_bank_recon_signed_amount(bank)),created_by=session.get("actor_name"))
        db.session.add(match); db.session.flush()
        db.session.add_all([BankReconMatchItem(match_id=match.id,transaction_id=bank.id),BankReconMatchItem(match_id=match.id,transaction_id=book.id)])
        bank.match_status="Matched"; book.match_status="Matched"
        suggestion.status="Accepted"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown")
        _bank_recon_audit(period.id,"AI suggestion bulk accepted",f"Suggestion {suggestion.id}; match {match.id}; bank transaction {bank.id}; GL/Cashbook transaction {book.id}; confidence {suggestion.confidence}%; accepted by {session.get('actor_name','Unknown')}")
        accepted+=1
    db.session.commit()
    flash(f"Bulk AI acceptance complete: {accepted} accepted, {skipped} skipped. Review any skipped items individually.","success" if accepted and not skipped else "warning" if skipped else "info")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")


@app.route("/bank-reconciliation/period/<int:period_id>/ai-suggestions/<int:suggestion_id>/reject", methods=["POST"])
def bank_recon_ai_reject(period_id,suggestion_id):
    _bank_recon_access()
    suggestion=BankReconAISuggestion.query.filter_by(id=suggestion_id,period_id=period_id).first_or_404()
    if suggestion.status!="Pending Review": abort(403)
    suggestion.status="Rejected"; suggestion.decided_at=datetime.utcnow(); suggestion.decided_by=session.get("actor_name","Unknown")
    _bank_recon_audit(period_id,"AI suggestion rejected",f"Suggestion {suggestion.id}; rejected by {suggestion.decided_by}")
    db.session.commit(); flash("Suggestion rejected and recorded in the audit trail.","info")
    period=BankReconPeriod.query.get_or_404(period_id)
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period)+"#recon-ai-assistant")


@app.route("/bank-reconciliation/period/<int:period_id>/balances", methods=["POST"])
def bank_recon_balances(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    try:
        def optional_money(key):
            value=request.form.get(key," ").strip()
            return _bank_recon_money(value) if value else None
        period.bank_opening=optional_money("bank_opening")
        period.book_opening=optional_money("book_opening")
        period.bank_closing=optional_money("bank_closing")
        period.book_closing=optional_money("book_closing")
        period.status="Data Imported" if period.status=="Not Started" else period.status
        _bank_recon_audit(period.id,"Balance setup", "Opening and closing balances updated")
        db.session.commit(); flash("Opening and closing balances saved.","success")
    except Exception as exc:
        db.session.rollback(); flash(f"Invalid balance: {exc}","danger")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))

@app.route("/bank-reconciliation/period/<int:period_id>/match", methods=["POST"])
def bank_recon_match(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    tolerance=max(0,min(10,int(request.form.get("tolerance",period.date_tolerance) or 3)))
    period.date_tolerance=tolerance
    # Carry forward all genuinely open items from earlier periods for this account.
    # Matching a prior-period item in this period clears its original record; it is not re-imported.
    prior_period_rows=BankReconPeriod.query.filter(
        BankReconPeriod.account_id==period.account_id, BankReconPeriod.period<period.period).all()
    prior_period_ids=[r.id for r in prior_period_rows]+[period.id]
    # Revisit prior-period machine proposals that were never confirmed. Preserve their prior decision details in the audit log.
    prior_pending=[t for t in BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_period_ids),
        BankReconTransaction.period_id!=period.id,BankReconTransaction.match_status=="Pending Review").all()]
    pending_match_ids={i.match_id for i in BankReconMatchItem.query.filter(BankReconMatchItem.transaction_id.in_([t.id for t in prior_pending])).all()} if prior_pending else set()
    for old_match in BankReconMatch.query.filter(BankReconMatch.id.in_(pending_match_ids),BankReconMatch.period_id!=period.id).all() if pending_match_ids else []:
        old_items=BankReconMatchItem.query.filter_by(match_id=old_match.id).all()
        old_tx_ids=[i.transaction_id for i in old_items]
        _bank_recon_audit(period.id,"Prior proposal superseded",f"Prior match {old_match.id}; criteria={old_match.method}; confidence={old_match.confidence}; re-evaluated in {period.period}")
        for old_item in old_items: db.session.delete(old_item)
        for old_tx in BankReconTransaction.query.filter(BankReconTransaction.id.in_(old_tx_ids),BankReconTransaction.match_status=="Pending Review").all():
            old_tx.match_status="Unmatched"
        db.session.delete(old_match)
    if pending_match_ids: db.session.flush()
    bank=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_period_ids),
        BankReconTransaction.source_type=="BANK",BankReconTransaction.match_status=="Unmatched").order_by(BankReconTransaction.transaction_date).all()
    books=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_period_ids),
        BankReconTransaction.source_type.in_(["GL","CASHBOOK"]),BankReconTransaction.match_status=="Unmatched").order_by(BankReconTransaction.transaction_date).all()
    used=set(); made=0; proposed=0
    # Index book transactions by signed cents so we only score amount-compatible candidates.
    # The scorer requires equal cash-impact amounts (within one cent), so scanning every GL row
    # for every bank row is unnecessary and becomes prohibitively slow on large periods.
    from collections import defaultdict
    book_amount_index=defaultdict(list)
    def _amount_cents(value):
        return int((_Decimal(str(value or 0))*100).quantize(_Decimal("1")))
    for g in books:
        book_amount_index[_amount_cents(_bank_recon_signed_amount(g))].append(g)
    # First pass: score one-to-one candidates; references are supporting evidence only.
    for b in bank:
        candidates=[]
        target=_amount_cents(_bank_recon_signed_amount(b))
        amount_pool=[]
        for cents in (target-1,target,target+1):
            amount_pool.extend(book_amount_index.get(cents,()))
        for g in amount_pool:
            if g.id in used: continue
            if b.currency and g.currency and b.currency.upper()!=g.currency.upper(): continue
            scored=_bank_recon_candidate_score(b,g,tolerance)
            if scored is not None:
                score,delta,reason,ref_match=scored
                candidates.append((score,delta,g,reason,ref_match))
        if not candidates: continue
        # Deterministic accounting match takes priority over AI/confidence scoring.
        # Rank exact cash-impact candidates by an exact reference/cheque first, then
        # nearest transaction date. Narration similarity is deliberately NOT allowed
        # to veto an otherwise unique exact amount/currency/direction match.
        best,ambiguous=_bank_recon_select_exact_candidate(candidates)
        if ambiguous:
            score,delta,g,reason,ref_match=best
            proposal=BankReconMatch(period_id=period.id,
                method="Needs review: multiple exact amount/currency/direction candidates share the same reference/date ranking; "+reason,
                confidence="Needs Review",amount=abs(_Decimal(str(b.amount))),created_by=session.get("actor_name"))
            db.session.add(proposal); db.session.flush()
            db.session.add_all([BankReconMatchItem(match_id=proposal.id,transaction_id=b.id),BankReconMatchItem(match_id=proposal.id,transaction_id=g.id)])
            b.match_status="Pending Review"; g.match_status="Pending Review"; used.add(g.id); proposed+=1
            continue
        score,delta,g,reason,ref_match=best
        # A unique exact accounting candidate is an automatic match even when
        # its confidence score is low solely because dates/narrations differ.
        match=BankReconMatch(period_id=period.id,
            method="Deterministic exact amount/currency/cash-direction match; "+reason,
            confidence="Exact Amount Match",amount=abs(_Decimal(str(b.amount))),
            created_by=session.get("actor_name"))
        db.session.add(match); db.session.flush()
        db.session.add_all([BankReconMatchItem(match_id=match.id,transaction_id=b.id),BankReconMatchItem(match_id=match.id,transaction_id=g.id)])
        b.match_status="Matched"; g.match_status="Matched"
        used.add(g.id); made+=1
    # Second pass: bounded exact-sum grouped proposals (one bank line against 2 or 3 GL lines).
    # Never enumerate combinations across the full ledger: that caused Gunicorn worker timeouts.
    from bisect import bisect_right
    remaining_books=[g for g in books if g.id not in used and g.match_status=="Unmatched"]
    for b in bank:
        if b.match_status!="Unmatched": continue
        b_cents=_amount_cents(_bank_recon_signed_amount(b))
        eligible=[]
        for g in remaining_books:
            if g.id in used: continue
            if abs((b.transaction_date-g.transaction_date).days)>max(tolerance,3): continue
            if b.currency and g.currency and b.currency.upper()!=g.currency.upper(): continue
            g_cents=_amount_cents(_bank_recon_signed_amount(g))
            if b_cents*g_cents<=0: continue
            eligible.append((abs((b.transaction_date-g.transaction_date).days),-abs(g_cents),g.id,g,g_cents))
        # Keep the nearest / largest plausible entries; group proposals always require review.
        eligible.sort(key=lambda x:(x[0],x[1],x[2]))
        eligible=eligible[:25]
        if len(eligible)<2: continue
        cents_values=[x[4] for x in eligible]
        indices_by_cents=defaultdict(list)
        for idx,cents in enumerate(cents_values): indices_by_cents[cents].append(idx)
        found_indices=None
        # Exact pairs in O(n), using integer cents.
        for i,amount in enumerate(cents_values):
            need=b_cents-amount
            positions=indices_by_cents.get(need,())
            j=bisect_right(positions,i)
            if j<len(positions):
                found_indices=(i,positions[j]); break
        # Exact triples in O(n^2), with at most 25 eligible candidates.
        if found_indices is None:
            for i in range(len(cents_values)-2):
                if found_indices is not None: break
                for j in range(i+1,len(cents_values)-1):
                    need=b_cents-cents_values[i]-cents_values[j]
                    positions=indices_by_cents.get(need,())
                    kpos=bisect_right(positions,j)
                    if kpos<len(positions):
                        found_indices=(i,j,positions[kpos]); break
        if found_indices is None: continue
        found=[eligible[i][3] for i in found_indices]
        match=BankReconMatch(period_id=period.id,match_type="one-to-many",
            method="Needs review: one bank line equals the combined total of multiple GL/Cashbook lines; dates are within tolerance",
            confidence="Needs Review",amount=abs(_Decimal(str(b.amount))),created_by=session.get("actor_name"))
        db.session.add(match); db.session.flush()
        db.session.add(BankReconMatchItem(match_id=match.id,transaction_id=b.id))
        for g in found:
            db.session.add(BankReconMatchItem(match_id=match.id,transaction_id=g.id))
            g.match_status="Pending Review"; used.add(g.id)
            if g in remaining_books: remaining_books.remove(g)
        b.match_status="Pending Review"; proposed+=1
    # Reverse grouped pass: two or three bank lines may collectively equal one GL line.
    # These are proposals only and always require user confirmation.
    remaining_banks=[b for b in bank if b.match_status=="Unmatched"]
    for g in remaining_books:
        if g.match_status!="Unmatched": continue
        g_cents=_amount_cents(_bank_recon_signed_amount(g))
        eligible=[]
        for b in remaining_banks:
            if b.match_status!="Unmatched": continue
            if abs((g.transaction_date-b.transaction_date).days)>max(tolerance,3): continue
            if g.currency and b.currency and g.currency.upper()!=b.currency.upper(): continue
            b_cents=_amount_cents(_bank_recon_signed_amount(b))
            if g_cents*b_cents<=0: continue
            eligible.append((abs((g.transaction_date-b.transaction_date).days),-abs(b_cents),b.id,b,b_cents))
        eligible.sort(key=lambda x:(x[0],x[1],x[2])); eligible=eligible[:25]
        if len(eligible)<2: continue
        cents_values=[x[4] for x in eligible]
        indices_by_cents=defaultdict(list)
        for idx,cents in enumerate(cents_values): indices_by_cents[cents].append(idx)
        found_indices=None
        for i,amount in enumerate(cents_values):
            need=g_cents-amount
            positions=indices_by_cents.get(need,())
            j=bisect_right(positions,i)
            if j<len(positions): found_indices=(i,positions[j]); break
        if found_indices is None:
            for i in range(len(cents_values)-2):
                if found_indices is not None: break
                for j in range(i+1,len(cents_values)-1):
                    need=g_cents-cents_values[i]-cents_values[j]
                    positions=indices_by_cents.get(need,())
                    kpos=bisect_right(positions,j)
                    if kpos<len(positions): found_indices=(i,j,positions[kpos]); break
        if found_indices is None: continue
        found=[eligible[i][3] for i in found_indices]
        proposal=BankReconMatch(period_id=period.id,match_type="many-to-one",
            method="Needs review: combined total of multiple bank lines equals one GL/Cashbook line; dates are within tolerance",
            confidence="Needs Review",amount=abs(_bank_recon_signed_amount(g)),created_by=session.get("actor_name"))
        db.session.add(proposal); db.session.flush()
        db.session.add(BankReconMatchItem(match_id=proposal.id,transaction_id=g.id))
        g.match_status="Pending Review"
        for b in found:
            db.session.add(BankReconMatchItem(match_id=proposal.id,transaction_id=b.id))
            b.match_status="Pending Review"
            if b in remaining_banks: remaining_banks.remove(b)
        proposed+=1
    period.status="Pending Review" if proposed else "Matching in Progress"
    prior_matched=sum(1 for t in bank+books if t.period_id!=period.id and t.match_status=="Matched")
    _bank_recon_audit(period.id,"Intelligent matching",f"{made} one-to-one matches/proposals; {proposed} requiring review; {prior_matched} prior-period lines cleared; date tolerance {tolerance} days; criteria: amount, direction, date, reference, cheque, narration and counterparty")
    db.session.commit()
    flash(f"Matching completed: {made} one-to-one candidates and {proposed} items/groups requiring review. Open items from prior periods were included; confirmed matches are removed from outstanding schedules.","success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))

@app.route("/bank-reconciliation/period/<int:period_id>/match-review/bulk-confirm", methods=["POST"])
def bank_recon_match_review_bulk_confirm(period_id):
    """Confirm several reviewed proposals together after validating every selected proposal."""
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved", "Locked"):
        abort(403)
    action=request.form.get("bulk_action", "Confirm")
    if action not in ("Confirm", "Reject"):
        abort(400)
    raw_ids=request.form.getlist("match_ids")
    match_ids=[]
    for value in raw_ids:
        try:
            match_ids.append(int(value))
        except (TypeError, ValueError):
            continue
    match_ids=list(dict.fromkeys(match_ids))
    if not match_ids:
        flash("Select at least one pending proposal to confirm.", "warning")
        return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))

    proposals=BankReconMatch.query.filter(
        BankReconMatch.period_id==period.id,
        BankReconMatch.id.in_(match_ids)
    ).all()
    if len(proposals) != len(match_ids):
        flash("One or more selected proposals could not be found in this reconciliation period. Nothing was confirmed.", "danger")
        return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))

    # Validate the entire selection before changing any records, so bulk confirmation is all-or-nothing.
    seen_transaction_ids=set()
    proposal_items={}
    for proposal in proposals:
        items=BankReconMatchItem.query.filter_by(match_id=proposal.id).all()
        txs=[BankReconTransaction.query.get(item.transaction_id) for item in items]
        if not txs or any(tx is None for tx in txs):
            flash(f"Proposal #{proposal.id} has missing transaction lines. Nothing was confirmed.", "danger")
            return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))
        if any(tx.period_id != period.id or tx.match_status != "Pending Review" for tx in txs):
            flash(f"Proposal #{proposal.id} is no longer pending review. Refresh the page; no bulk action was applied.", "warning")
            return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))
        current_ids={tx.id for tx in txs}
        if seen_transaction_ids.intersection(current_ids):
            flash("The selected proposals overlap by transaction. Confirm them separately after reviewing the overlap; nothing was confirmed.", "danger")
            return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))
        seen_transaction_ids.update(current_ids)
        proposal_items[proposal.id]=(items,txs)

    reviewer_note=request.form.get("reviewer_note", "").strip()[:1000]
    for proposal in proposals:
        items,txs=proposal_items[proposal.id]
        if action == "Confirm":
            for tx in txs:
                tx.match_status="Matched"
            proposal.confidence="User Confirmed"
            _bank_recon_audit(period.id,"Bulk match confirmed",
                f"Match {proposal.id}; {len(items)} transaction lines; proposal reason={proposal.method}; reviewer note={reviewer_note or 'Bulk confirmation'}")
        else:
            for tx in txs:
                tx.match_status="Unmatched"
            for item in items:
                db.session.delete(item)
            # Flush child deletions before deleting the parent match. Without
            # this, SQLAlchemy may issue the parent DELETE first because the
            # model has no ORM relationship defining dependency ordering.
            db.session.flush()
            db.session.delete(proposal)
            _bank_recon_audit(period.id,"Bulk match rejected",
                f"Match {proposal.id}; {len(items)} transaction lines returned to unmatched; reviewer note={reviewer_note or 'Bulk rejection'}")
    db.session.commit()
    verb="confirmed" if action == "Confirm" else "rejected"
    flash(f"Successfully {verb} {len(proposals)} proposal(s), covering {len(seen_transaction_ids)} transaction line(s).", "success")
    return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))


@app.route("/bank-reconciliation/match/<int:match_id>/review", methods=["POST"])
def bank_recon_match_review(match_id):
    _bank_recon_access()
    match=BankReconMatch.query.get_or_404(match_id)
    period=BankReconPeriod.query.get_or_404(match.period_id)
    if period.status in ("Approved","Locked"): abort(403)
    action=request.form.get("action")
    reviewer_note=request.form.get("reviewer_note", "").strip()[:1000]
    if action not in ("Confirm","Reject"): abort(400)
    items=BankReconMatchItem.query.filter_by(match_id=match.id).all()
    txs=[BankReconTransaction.query.get(i.transaction_id) for i in items]
    if action=="Confirm":
        if not txs or any(t is None for t in txs): abort(400)
        for t in txs: t.match_status="Matched"
        match.confidence="User Confirmed"
    else:
        for t in txs:
            if t: t.match_status="Unmatched"
        for i in items: db.session.delete(i)
        # Ensure the FK-dependent match-item rows are deleted first.
        db.session.flush()
        db.session.delete(match)
    _bank_recon_audit(period.id,"Match "+action.lower(),f"Match {match_id}; {len(items)} transaction lines; proposal reason={match.method}; reviewer note={reviewer_note or 'Not provided'}")
    db.session.commit()
    flash("Match confirmed." if action=="Confirm" else "Match rejected and transactions returned to unmatched status.","success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))


@app.route("/bank-reconciliation/period/<int:period_id>/manual-match", methods=["POST"])
def bank_recon_manual_match(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    bank_id=request.form.get("bank_transaction_id",type=int)
    book_id=request.form.get("book_transaction_id",type=int)
    bank=(BankReconTransaction.query.join(BankReconPeriod,BankReconTransaction.period_id==BankReconPeriod.id)
        .filter(BankReconTransaction.id==bank_id,BankReconPeriod.account_id==period.account_id,
            BankReconPeriod.period<=period.period,BankReconTransaction.source_type=="BANK",
            BankReconTransaction.match_status=="Unmatched").first_or_404())
    book=(BankReconTransaction.query.join(BankReconPeriod,BankReconTransaction.period_id==BankReconPeriod.id)
        .filter(BankReconTransaction.id==book_id,BankReconPeriod.account_id==period.account_id,
            BankReconPeriod.period<=period.period,BankReconTransaction.source_type.in_(["GL","CASHBOOK"]),
            BankReconTransaction.match_status=="Unmatched").first_or_404())
    bank_value=_bank_recon_signed_amount(bank); book_value=_bank_recon_signed_amount(book)
    variance=bank_value-book_value
    same_currency=(bank.currency or "TZS").upper()==(book.currency or "TZS").upper()
    variance_note=(f"Bank cash impact={bank_value:,.2f} {bank.currency or 'TZS'}; GL/Cashbook cash impact={book_value:,.2f} {book.currency or 'TZS'}; signed difference={variance:,.2f}" if same_currency else f"Currency difference: Bank {bank.currency or 'TZS'}; GL/Cashbook {book.currency or 'TZS'}; amounts are not directly comparable")
    match=BankReconMatch(period_id=period.id,method=("Manual match – user override; "+variance_note)[:255],confidence="User Override",
        amount=abs(bank_value),created_by=session.get("actor_name"))
    db.session.add(match); db.session.flush()
    db.session.add_all([BankReconMatchItem(match_id=match.id,transaction_id=bank.id),BankReconMatchItem(match_id=match.id,transaction_id=book.id)])
    bank.match_status="Matched"; book.match_status="Matched"
    _bank_recon_audit(period.id,"Manual match override",f"Bank transaction {bank.id} linked to GL/Cashbook transaction {book.id}; {variance_note}")
    db.session.commit(); flash("Manual match recorded. Review the variance noted on the match and reconciliation report.","warning" if (not same_currency or abs(variance)>_Decimal("0.01")) else "success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))

@app.route("/bank-reconciliation/period/<int:period_id>/manual-group-match", methods=["POST"])
def bank_recon_manual_group_match(period_id):
    """Record a user-directed one-to-one, split, grouped or many-to-many allocation. Variances are disclosed, not blocked."""
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    bank_ids=list(dict.fromkeys(request.form.getlist("bank_transaction_ids", type=int)))
    book_ids=list(dict.fromkeys(request.form.getlist("book_transaction_ids", type=int)))
    explanation=request.form.get("match_explanation", "").strip()[:1000]
    if not bank_ids or not book_ids:
        flash("Select at least one bank transaction and at least one GL/Cashbook transaction.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    ids=bank_ids+book_ids
    txs=(BankReconTransaction.query.join(BankReconPeriod,BankReconTransaction.period_id==BankReconPeriod.id)
        .filter(BankReconTransaction.id.in_(ids),BankReconPeriod.account_id==period.account_id,
                BankReconPeriod.period<=period.period).all())
    by_id={t.id:t for t in txs}
    if len(by_id)!=len(ids):
        flash("One or more selected transactions could not be found in this account or an earlier period.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    bank_txs=[by_id[i] for i in bank_ids]; book_txs=[by_id[i] for i in book_ids]
    if any(t.source_type!="BANK" for t in bank_txs) or any(t.source_type not in ("GL","CASHBOOK") for t in book_txs):
        flash("Check the allocation: bank transactions must be on the bank side and GL/Cashbook transactions on the books side.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    if any(t.match_status not in ("Unmatched","Pending Review") for t in txs):
        flash("Only unmatched or pending-review transactions can be allocated. Already matched or resolved lines cannot be reused.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    currencies={ (t.currency or "TZS").upper() for t in txs }
    bank_totals={}; book_totals={}
    for t in bank_txs: bank_totals[(t.currency or "TZS").upper()]=bank_totals.get((t.currency or "TZS").upper(),_Decimal("0.00"))+_bank_recon_signed_amount(t)
    for t in book_txs: book_totals[(t.currency or "TZS").upper()]=book_totals.get((t.currency or "TZS").upper(),_Decimal("0.00"))+_bank_recon_signed_amount(t)
    comparable=(len(currencies)==1)
    bank_total=sum(bank_totals.values(),_Decimal("0.00")) if comparable else _Decimal("0.00")
    book_total=sum(book_totals.values(),_Decimal("0.00")) if comparable else _Decimal("0.00")
    variance=bank_total-book_total if comparable else None
    # Manual allocation is a user-directed link, not an accounting assertion.
    # Differences and currency mismatches are retained visibly for follow-up, never silently netted away.
    variance_note=(f"Bank net={bank_total:,.2f}; GL/Cashbook net={book_total:,.2f}; difference={variance:,.2f} {next(iter(currencies))}" if comparable else f"Mixed currencies; bank totals={bank_totals}; GL/Cashbook totals={book_totals}; no cross-currency netting performed")
    # Remove any machine-generated proposals touched by the selected pending-review lines.
    pending_ids=[t.id for t in txs if t.match_status=="Pending Review"]
    if pending_ids:
        proposal_ids={row.match_id for row in BankReconMatchItem.query.filter(BankReconMatchItem.transaction_id.in_(pending_ids)).all()}
        for proposal in BankReconMatch.query.filter(BankReconMatch.id.in_(proposal_ids)).all() if proposal_ids else []:
            proposal_items=BankReconMatchItem.query.filter_by(match_id=proposal.id).all()
            linked_ids=[item.transaction_id for item in proposal_items]
            for item in proposal_items: db.session.delete(item)
            for linked in BankReconTransaction.query.filter(BankReconTransaction.id.in_(linked_ids),BankReconTransaction.match_status=="Pending Review").all():
                linked.match_status="Unmatched"
            _bank_recon_audit(period.id,"Review proposal replaced",f"Proposal {proposal.id} replaced by user allocation; reason: {proposal.method}")
            db.session.delete(proposal)
        db.session.flush()
    match_type=("one-to-one" if len(bank_txs)==1 and len(book_txs)==1 else "one-to-many" if len(bank_txs)==1 else "many-to-one" if len(book_txs)==1 else "many-to-many")
    match=BankReconMatch(period_id=period.id,match_type=match_type,
        method=("Manual allocation – user override; "+variance_note+("; User note: "+explanation if explanation else ""))[:255],
        confidence="User Override",amount=sum((abs(_bank_recon_signed_amount(t)) for t in bank_txs),_Decimal("0.00")),created_by=session.get("actor_name"))
    db.session.add(match); db.session.flush()
    for tx in txs:
        db.session.add(BankReconMatchItem(match_id=match.id,transaction_id=tx.id))
        tx.match_status="Matched"
    _bank_recon_audit(period.id,"Manual grouped match",
        f"Match {match.id} ({match_type}); bank IDs={bank_ids}; GL/Cashbook IDs={book_ids}; {variance_note}; explanation={explanation or 'Not provided'}")
    db.session.commit()
    flash(f"Manual allocation recorded: {len(bank_txs)} bank line(s) linked to {len(book_txs)} GL/Cashbook line(s). Review the recorded variance/currency note before finalising the reconciliation.", "warning" if (not comparable or abs(variance)>_Decimal("0.01")) else "success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))


@app.route("/bank-reconciliation/transaction/<int:transaction_id>/resolve", methods=["POST"])
def bank_recon_resolve_transaction(transaction_id):
    _bank_recon_access()
    tx=BankReconTransaction.query.get_or_404(transaction_id)
    original_period=BankReconPeriod.query.get_or_404(tx.period_id)
    period_id=request.form.get("resolution_period_id",type=int) or original_period.id
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.account_id!=original_period.account_id or period.period<original_period.period: abort(400)
    if period.status in ("Approved","Locked") or original_period.status in ("Approved","Locked"): abort(403)
    resolution=request.form.get("resolution","").strip()
    explanation=request.form.get("explanation","").strip()
    if resolution not in ("Corrected","Reversed","Settled") or not explanation:
        flash("Select Corrected, Reversed or Settled and provide supporting explanation/reference.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    previous=tx.match_status
    tx.match_status="Resolved"
    _bank_recon_audit(period.id,"Outstanding item resolved",f"Transaction {tx.id}; original period={original_period.period}; resolution={resolution}; previous status={previous}; explanation/reference={explanation}")
    db.session.commit()
    flash(f"Outstanding item marked {resolution.lower()} and removed from the open reconciliation schedule. The resolution remains in the audit trail.","success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))


@app.route("/bank-reconciliation/period/<int:period_id>/exception", methods=["POST"])
def bank_recon_exception(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved","Locked"): abort(403)
    tid=request.form.get("transaction_id",type=int)
    tx=BankReconTransaction.query.filter_by(id=tid,period_id=period.id).first() if tid else None
    category=request.form.get("category","Unidentified Transactions")
    if category not in BANK_RECON_EXCEPTION_CATEGORIES: abort(400)
    ex=BankReconException(period_id=period.id,transaction_id=tx.id if tx else None,category=category,
        explanation=request.form.get("explanation",""),responsible_officer=request.form.get("responsible_officer",""),
        expected_resolution_date=(_bank_recon_parse_date(request.form["expected_resolution_date"]) if request.form.get("expected_resolution_date") else None))
    db.session.add(ex)
    if tx: tx.match_status="Exception"
    period.status="Pending Review"
    _bank_recon_audit(period.id,"Exception created",category)
    db.session.commit(); flash("Exception recorded.","success")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))

@app.route("/bank-reconciliation/period/<int:period_id>/exceptions/bulk", methods=["POST"])
def bank_recon_exceptions_bulk(period_id):
    """Record a group of selected bank/GL lines as one exception batch."""
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    if period.status in ("Approved", "Locked"):
        abort(403)
    category=request.form.get("category", "Unidentified Transactions")
    if category not in BANK_RECON_EXCEPTION_CATEGORIES:
        abort(400)
    raw_ids=request.form.getlist("transaction_ids")
    ids=[]
    for value in raw_ids:
        try:
            tid=int(value)
            if tid not in ids: ids.append(tid)
        except (TypeError, ValueError):
            continue
    if not ids:
        flash("Select at least one transaction to classify as an exception.", "warning")
        return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))
    txs=BankReconTransaction.query.filter(
        BankReconTransaction.period_id==period.id,
        BankReconTransaction.id.in_(ids),
        BankReconTransaction.match_status.notin_(["Matched", "Resolved"])
    ).all()
    if not txs:
        flash("No eligible unmatched transactions were selected. Matched or resolved lines cannot be classified as exceptions.", "warning")
        return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))
    existing={e.transaction_id for e in BankReconException.query.filter(
        BankReconException.period_id==period.id,
        BankReconException.transaction_id.in_([t.id for t in txs]),
        BankReconException.status.notin_(["Resolved"])
    ).all()}
    explanation=(request.form.get("explanation") or "").strip()
    officer=(request.form.get("responsible_officer") or "").strip()
    expected=_bank_recon_parse_date(request.form["expected_resolution_date"]) if request.form.get("expected_resolution_date") else None
    created=0
    for tx in txs:
        if tx.id in existing:
            continue
        db.session.add(BankReconException(period_id=period.id, transaction_id=tx.id,
            category=category, explanation=explanation, responsible_officer=officer,
            expected_resolution_date=expected))
        tx.match_status="Exception"
        created+=1
    if created:
        period.status="Pending Review"
        _bank_recon_audit(period.id, "Bulk exceptions created",
            f"Category={category}; transactions={created}; IDs={','.join(str(t.id) for t in txs if t.id not in existing)}; explanation={explanation}")
        db.session.commit()
        flash(f"Saved {created} transaction exception(s) as {category} in one batch." + (f" {len(existing)} already had an open exception and were skipped." if existing else ""), "success")
    else:
        db.session.rollback()
        flash("All selected transactions already have open exceptions; no duplicate records were created.", "info")
    return redirect(url_for("bank_recon_period", account_id=period.account_id, month=period.period))


@app.route("/bank-reconciliation/exception/<int:exception_id>/status", methods=["POST"])
def bank_recon_exception_status(exception_id):
    _bank_recon_access()
    ex=BankReconException.query.get_or_404(exception_id)
    if ex.status in ("Approved","Carried Forward"): abort(403)
    status=request.form.get("status","")
    if status not in ("Open","Under Review","Resolved","Carried Forward","Included in Reconciliation"): abort(400)
    ex.status=status; _bank_recon_audit(ex.period_id,"Exception status",f"{ex.id}: {status}")
    db.session.commit(); return redirect(url_for("bank_recon_period",account_id=BankReconPeriod.query.get(ex.period_id).account_id,month=BankReconPeriod.query.get(ex.period_id).period))

@app.route("/bank-reconciliation/period/<int:period_id>/statement")
def bank_recon_statement(period_id):
    _bank_recon_access()
    period=BankReconPeriod.query.get_or_404(period_id)
    txs=BankReconTransaction.query.filter_by(period_id=period.id).all()
    bank=[t for t in txs if t.source_type=="BANK"]
    books=[t for t in txs if t.source_type in ("GL","CASHBOOK")]
    bank.sort(key=lambda t:(t.transaction_date,t.id)); books.sort(key=lambda t:(t.transaction_date,t.id))
    bank_closing=period.bank_closing if period.bank_closing is not None else next((t.running_balance for t in reversed(bank) if t.running_balance is not None),None)
    book_closing=period.book_closing if period.book_closing is not None else next((t.running_balance for t in reversed(books) if t.running_balance is not None),None)
    bank_unmatched=[t for t in bank if t.match_status not in ("Matched","Resolved")]
    book_unmatched=[t for t in books if t.match_status not in ("Matched","Resolved")]
    bank_only_net=sum((_bank_recon_signed_amount(t) for t in bank_unmatched),_Decimal("0.00"))
    book_only_net=sum((_bank_recon_signed_amount(t) for t in book_unmatched),_Decimal("0.00"))
    adjusted_bank=(None if bank_closing is None else _Decimal(str(bank_closing))+book_only_net)
    adjusted_books=(None if book_closing is None else _Decimal(str(book_closing))+bank_only_net)
    difference=(None if adjusted_bank is None or adjusted_books is None else adjusted_bank-adjusted_books)
    matched_bank_total=sum((abs(_bank_recon_signed_amount(t)) for t in bank if t.match_status=="Matched"),_Decimal("0.00"))
    exceptions=BankReconException.query.filter_by(period_id=period.id).all()
    prior_ids=[r.id for r in BankReconPeriod.query.filter(BankReconPeriod.account_id==period.account_id,BankReconPeriod.period<period.period).all()]
    prior_txs=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_ids)).all() if prior_ids else []
    current_match_ids={m.id for m in BankReconMatch.query.filter_by(period_id=period.id).all()}
    cleared_ids={i.transaction_id for i in BankReconMatchItem.query.filter(BankReconMatchItem.match_id.in_(current_match_ids)).all()} if current_match_ids else set()
    resolved_audits=BankReconAuditLog.query.filter_by(period_id=period.id,action="Outstanding item resolved").all()
    for audit in resolved_audits:
        found=re.search(r"Transaction (\d+);",audit.details or "")
        if found: cleared_ids.add(int(found.group(1)))
    imported_opening=[t for t in txs if t.is_opening_item]
    opening_items=[t for t in prior_txs if t.match_status not in ("Matched","Resolved") or t.id in cleared_ids] + imported_opening
    cleared_prior=[t for t in prior_txs if t.id in cleared_ids and t.match_status in ("Matched","Resolved")] + [t for t in imported_opening if t.match_status in ("Matched","Resolved")]
    carry_open=[t for t in prior_txs if t.match_status not in ("Matched","Resolved")] + [t for t in imported_opening if t.match_status not in ("Matched","Resolved")]
    bank_unmatched += [t for t in carry_open if t.period_id != period.id and t.source_type=="BANK"]
    book_unmatched += [t for t in carry_open if t.period_id != period.id and t.source_type in ("GL","CASHBOOK")]
    bank_only_net=sum((_bank_recon_signed_amount(t) for t in bank_unmatched),_Decimal("0.00"))
    book_only_net=sum((_bank_recon_signed_amount(t) for t in book_unmatched),_Decimal("0.00"))
    adjusted_bank=(None if bank_closing is None else _Decimal(str(bank_closing))+book_only_net)
    adjusted_books=(None if book_closing is None else _Decimal(str(book_closing))+bank_only_net)
    difference=(None if adjusted_bank is None or adjusted_books is None else adjusted_bank-adjusted_books)
    outstanding_all=carry_open+[t for t in txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved")]
    aging_buckets={"0–30 days":0,"31–60 days":0,"61–90 days":0,"Over 90 days":0}
    today=datetime.utcnow().date()
    for t in outstanding_all:
        age=max(0,(today-t.transaction_date).days)
        aging_buckets["0–30 days" if age<=30 else "31–60 days" if age<=60 else "61–90 days" if age<=90 else "Over 90 days"]+=1
    transaction_signed_amounts={t.id: float(_bank_recon_signed_amount(t)) for t in {x.id: x for x in bank_unmatched+book_unmatched+outstanding_all}.values()}
    return render_template("bank_recon_statement.html",period=period,account=BankReconAccount.query.get(period.account_id),
        bank_closing=bank_closing,book_closing=book_closing,bank_unmatched=bank_unmatched,book_unmatched=book_unmatched,
        exceptions=exceptions,difference=difference,adjusted_bank=adjusted_bank,adjusted_books=adjusted_books,transaction_signed_amounts=transaction_signed_amounts,
        bank_only_net=bank_only_net,book_only_net=book_only_net,matched_bank_total=matched_bank_total,
        opening_items=opening_items,cleared_prior=cleared_prior,carry_open=carry_open,
        opening_bank_amount=sum((_bank_recon_signed_amount(t) for t in opening_items if t.source_type=="BANK"),_Decimal("0.00")),
        opening_book_amount=sum((_bank_recon_signed_amount(t) for t in opening_items if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        cleared_bank_amount=sum((_bank_recon_signed_amount(t) for t in cleared_prior if t.source_type=="BANK"),_Decimal("0.00")),
        cleared_book_amount=sum((_bank_recon_signed_amount(t) for t in cleared_prior if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        new_unmatched=[t for t in txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved")],outstanding_all=outstanding_all,
        closing_bank_amount=sum((_bank_recon_signed_amount(t) for t in outstanding_all if t.source_type=="BANK"),_Decimal("0.00")),
        closing_book_amount=sum((_bank_recon_signed_amount(t) for t in outstanding_all if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        new_bank_amount=sum((_bank_recon_signed_amount(t) for t in txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved") and t.source_type=="BANK"),_Decimal("0.00")),
        new_book_amount=sum((_bank_recon_signed_amount(t) for t in txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved") and t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")),
        aging_buckets=aging_buckets,today_date=date.today())

@app.route("/bank-reconciliation/period/<int:period_id>/submit", methods=["POST"])
def bank_recon_submit(period_id):
    _bank_recon_access()
    p=BankReconPeriod.query.get_or_404(period_id)
    if p.status in ("Approved","Locked"): abort(403)
    open_ex=BankReconException.query.filter(BankReconException.period_id==p.id,
        BankReconException.status.notin_(["Resolved","Approved","Included in Reconciliation"])).count()
    pending=BankReconTransaction.query.filter_by(period_id=p.id,match_status="Pending Review").count()
    if open_ex or pending:
        flash(f"Cannot submit: {open_ex} open exception(s) and {pending} pending match(es) require review.","danger")
    else:
        p.status="Pending Approval"; p.prepared_by=session.get("actor_name")
        db.session.add(BankReconApproval(period_id=p.id,action="Submitted",actor=session.get("actor_name")))
        _bank_recon_audit(p.id,"Submitted for approval")
        db.session.commit(); flash("Reconciliation submitted for approval.","success")
    return redirect(url_for("bank_recon_period",account_id=p.account_id,month=p.period))

@app.route("/bank-reconciliation/period/<int:period_id>/approval", methods=["POST"])
def bank_recon_approval(period_id):
    _bank_recon_admin()
    p=BankReconPeriod.query.get_or_404(period_id)
    action=request.form.get("action")
    if p.status!="Pending Approval" or action not in ("Approve","Return"):
        flash("Only submitted reconciliations can be approved or returned.","warning")
    else:
        if action=="Approve":
            p.status="Approved"; p.approved_by=session.get("actor_name")
        else: p.status="Pending Review"
        db.session.add(BankReconApproval(period_id=p.id,action=action,comments=request.form.get("comments",""),actor=session.get("actor_name")))
        _bank_recon_audit(p.id,action,request.form.get("comments",""))
        db.session.commit(); flash(f"Reconciliation {action.lower()}d.","success")
    return redirect(url_for("bank_recon_period",account_id=p.account_id,month=p.period))

@app.route("/bank-reconciliation/period/<int:period_id>/lock", methods=["POST"])
def bank_recon_lock(period_id):
    _bank_recon_admin()
    p=BankReconPeriod.query.get_or_404(period_id)
    if p.status!="Approved": abort(400)
    p.status="Locked"; _bank_recon_audit(p.id,"Period locked")
    db.session.commit(); flash("Approved reconciliation locked.","success")
    return redirect(url_for("bank_recon_period",account_id=p.account_id,month=p.period))

@app.route("/bank-reconciliation/period/<int:period_id>/reset", methods=["POST"])
def bank_recon_reset(period_id):
    """Administrator-only reset of reconciliation data for one account/period."""
    _bank_recon_admin()
    period=BankReconPeriod.query.get_or_404(period_id)
    mode=(request.form.get("mode") or "").strip().lower()
    confirmation=(request.form.get("confirmation") or "").strip().upper()
    if mode not in ("matches", "all"):
        abort(400)
    expected="CLEAR MATCHES" if mode=="matches" else "RESET PERIOD"
    if confirmation != expected:
        flash(f"Type {expected} exactly to confirm this action.","danger")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    if mode=="matches" and period.status in ("Pending Approval", "Approved", "Locked"):
        flash("Matching can only be cleared while the period is not submitted, approved or locked. Return/reopen the period first.","warning")
        return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))
    try:
        tx_count=BankReconTransaction.query.filter_by(period_id=period.id).count()
        match_count=BankReconMatch.query.filter_by(period_id=period.id).count()
        exception_count=BankReconException.query.filter_by(period_id=period.id).count()
        batch_count=BankReconBatch.query.filter_by(period_id=period.id).count()
        approval_count=BankReconApproval.query.filter_by(period_id=period.id).count()
        match_ids=[r[0] for r in db.session.query(BankReconMatch.id).filter_by(period_id=period.id).all()]
        if match_ids:
            BankReconMatchItem.query.filter(BankReconMatchItem.match_id.in_(match_ids)).delete(synchronize_session=False)
        BankReconMatch.query.filter_by(period_id=period.id).delete(synchronize_session=False)
        if mode=="matches":
            BankReconTransaction.query.filter_by(period_id=period.id).update({BankReconTransaction.match_status:"Unmatched"},synchronize_session=False)
            period.status="Data Imported" if batch_count else "Not Started"
            detail=(f"Matching cleared; retained {tx_count} transactions, {batch_count} import batches and {exception_count} exceptions. "
                    f"Removed {match_count} match proposals/records.")
            action="Matching cleared"
        else:
            BankReconException.query.filter_by(period_id=period.id).delete(synchronize_session=False)
            BankReconTransaction.query.filter_by(period_id=period.id).delete(synchronize_session=False)
            BankReconBatch.query.filter_by(period_id=period.id).delete(synchronize_session=False)
            BankReconApproval.query.filter_by(period_id=period.id).delete(synchronize_session=False)
            period.status="Not Started"
            period.bank_opening=None; period.bank_closing=None
            period.book_opening=None; period.book_closing=None
            period.prepared_by=None; period.reviewed_by=None; period.approved_by=None
            detail=(f"Entire period reset; removed {tx_count} transactions, {batch_count} import batches, "
                    f"{match_count} matches, {exception_count} exceptions and {approval_count} approval records. "
                    "Account setup and audit history retained.")
            action="Entire reconciliation reset"
        _bank_recon_audit(period.id,action,detail)
        db.session.commit()
        flash("Reconciliation reset successfully. You can start afresh.","success")
    except Exception as exc:
        db.session.rollback()
        logger.exception("Bank reconciliation reset failed for period %s",period_id)
        flash(f"Reset failed; no changes were committed: {exc}","danger")
    return redirect(url_for("bank_recon_period",account_id=period.account_id,month=period.period))

@app.route("/bank-reconciliation/period/<int:period_id>/export")
def bank_recon_export(period_id):
    _bank_recon_access()
    p=BankReconPeriod.query.get_or_404(period_id)
    account=BankReconAccount.query.get(p.account_id)
    txs=BankReconTransaction.query.filter_by(period_id=p.id).order_by(BankReconTransaction.transaction_date, BankReconTransaction.id).all()
    bank=[t for t in txs if t.source_type=="BANK"]
    books=[t for t in txs if t.source_type in ("GL","CASHBOOK")]
    bank_closing=p.bank_closing if p.bank_closing is not None else next((t.running_balance for t in reversed(bank) if t.running_balance is not None),None)
    book_closing=p.book_closing if p.book_closing is not None else next((t.running_balance for t in reversed(books) if t.running_balance is not None),None)
    # Include open outstanding items carried forward from earlier periods.
    account_periods=BankReconPeriod.query.filter(BankReconPeriod.account_id==p.account_id, BankReconPeriod.period<=p.period).all()
    account_period_ids=[x.id for x in account_periods]
    all_account_open=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(account_period_ids),BankReconTransaction.match_status.notin_(["Matched","Resolved"])).all() if account_period_ids else []
    bank_unmatched=[t for t in all_account_open if t.source_type=="BANK"]
    book_unmatched=[t for t in all_account_open if t.source_type in ("GL","CASHBOOK")]
    bank_only_net=sum((_bank_recon_signed_amount(t) for t in bank_unmatched),_Decimal("0.00"))
    book_only_net=sum((_bank_recon_signed_amount(t) for t in book_unmatched),_Decimal("0.00"))
    adjusted_bank=None if bank_closing is None else _Decimal(str(bank_closing))+book_only_net
    adjusted_books=None if book_closing is None else _Decimal(str(book_closing))+bank_only_net
    difference=None if adjusted_bank is None or adjusted_books is None else adjusted_bank-adjusted_books
    exceptions=BankReconException.query.filter_by(period_id=p.id).order_by(BankReconException.created_at).all()
    wb=Workbook(); ws=wb.active; ws.title="Reconciliation Statement"
    ws.append(["BANK RECONCILIATION STATEMENT"]); ws.append(["Bank",account.bank_name or account.account_name]); ws.append(["Account",account.account_number]); ws.append(["GL Account Code",account.gl_account_code or ""]); ws.append(["Period",p.period]); ws.append(["Status",p.status]); ws.append([])
    ws.append(["Bank statement closing balance",float(bank_closing) if bank_closing is not None else "Not provided"])
    ws.append(["Add / (less): GL-only transactions not yet reflected by bank",float(book_only_net)])
    ws.append(["Adjusted bank balance",float(adjusted_bank) if adjusted_bank is not None else "Not available"])
    ws.append([]); ws.append(["GL closing balance",float(book_closing) if book_closing is not None else "Not provided"])
    ws.append(["Add / (less): Bank-only transactions not yet recorded in GL",float(bank_only_net)])
    ws.append(["Adjusted GL balance",float(adjusted_books) if adjusted_books is not None else "Not available"])
    ws.append(["Unreconciled difference (adjusted bank less adjusted GL)",float(difference) if difference is not None else "Not available"])
    ws.append(["Reconciliation result",("BALANCED" if difference is not None and abs(difference)<=0.01 else "VARIANCE – INVESTIGATION REQUIRED" if difference is not None else "INSUFFICIENT BALANCE DATA")])
    ws.append([]); ws.append(["Bank opening balance",float(p.bank_opening) if p.bank_opening is not None else ""])
    ws.append(["GL opening balance",float(p.book_opening) if p.book_opening is not None else ""])
    ws.append(["Matched transaction lines",sum(1 for t in txs if t.match_status=="Matched")])
    ws.append(["Unmatched / pending / exception lines",sum(1 for t in txs if t.match_status not in ("Matched","Resolved"))])
    prior_periods=BankReconPeriod.query.filter(BankReconPeriod.account_id==p.account_id,BankReconPeriod.period<p.period).all()
    prior_ids=[x.id for x in prior_periods]
    prior_lines=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_ids)).all() if prior_ids else []
    current_mid_ids={m.id for m in BankReconMatch.query.filter_by(period_id=p.id).all()}
    cleared_ids={i.transaction_id for i in BankReconMatchItem.query.filter(BankReconMatchItem.match_id.in_(current_mid_ids)).all()} if current_mid_ids else set()
    resolved_audits=BankReconAuditLog.query.filter_by(period_id=p.id,action="Outstanding item resolved").all()
    for audit in resolved_audits:
        found=re.search(r"Transaction (\d+);",audit.details or "")
        if found: cleared_ids.add(int(found.group(1)))
    imported_opening_lines=[t for t in txs if t.is_opening_item]
    opening_lines=[t for t in prior_lines if t.match_status not in ("Matched","Resolved") or t.id in cleared_ids] + imported_opening_lines
    cleared_lines=[t for t in prior_lines if t.id in cleared_ids and t.match_status in ("Matched","Resolved")] + [t for t in imported_opening_lines if t.match_status in ("Matched","Resolved")]
    closing_lines=[t for t in prior_lines if t.match_status not in ("Matched","Resolved")]+[t for t in txs if t.match_status not in ("Matched","Resolved")]
    ws.append(["Opening outstanding items (prior periods)",len(opening_lines)])
    ws.append(["Opening outstanding – Bank signed amount",float(sum((_bank_recon_signed_amount(t) for t in opening_lines if t.source_type=="BANK"),_Decimal("0.00")))])
    ws.append(["Opening outstanding – Cashbook/GL signed amount",float(sum((_bank_recon_signed_amount(t) for t in opening_lines if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")))])
    ws.append(["Prior-period items cleared this period",len(cleared_lines)])
    ws.append(["Cleared – Bank signed amount",float(sum((_bank_recon_signed_amount(t) for t in cleared_lines if t.source_type=="BANK"),_Decimal("0.00")))])
    ws.append(["Cleared – Cashbook/GL signed amount",float(sum((_bank_recon_signed_amount(t) for t in cleared_lines if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")))])
    new_lines=[t for t in txs if not t.is_opening_item and t.match_status not in ("Matched","Resolved")]
    ws.append(["New unreconciled items identified this period",len(new_lines)])
    ws.append(["New unreconciled – Bank signed amount",float(sum((_bank_recon_signed_amount(t) for t in new_lines if t.source_type=="BANK"),_Decimal("0.00")))])
    ws.append(["New unreconciled – Cashbook/GL signed amount",float(sum((_bank_recon_signed_amount(t) for t in new_lines if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")))])
    ws.append(["Closing outstanding items",len(closing_lines)])
    ws.append(["Closing outstanding – Bank signed amount",float(sum((_bank_recon_signed_amount(t) for t in closing_lines if t.source_type=="BANK"),_Decimal("0.00")))])
    ws.append(["Closing outstanding – Cashbook/GL signed amount",float(sum((_bank_recon_signed_amount(t) for t in closing_lines if t.source_type in ("GL","CASHBOOK")),_Decimal("0.00")))])
    ws.freeze_panes="A8"; ws.column_dimensions['A'].width=58; ws.column_dimensions['B'].width=28

    # Dedicated matched report: explicitly show gross amount and debit/credit on BOTH sides.
    def _export_side_amounts(t):
        if not t: return (None,None,None)
        debit=_Decimal(str(t.debit or 0)); credit=_Decimal(str(t.credit or 0))
        signed=_bank_recon_signed_amount(t)
        if debit==0 and credit==0 and signed!=0:
            # Bank signed amount is credit less debit; GL/Cashbook is debit less credit.
            if t.source_type=="BANK":
                if signed<0: debit=abs(signed)
                else: credit=abs(signed)
            else:
                if signed>0: debit=abs(signed)
                else: credit=abs(signed)
        return (float(abs(signed)),float(debit),float(credit))

    matched_ws=wb.create_sheet("Matched Transactions")
    matched_ws.append(["Match ID","Bank Date","Bank Reference","Bank Cheque No.","Bank Description / Narration","Bank Counterparty","Bank Amount","Bank Debit","Bank Credit","GL / Cashbook Date","GL / Cashbook Reference","GL / Cashbook Cheque No.","GL / Cashbook Description / Narration","GL / Cashbook Counterparty","GL / Cashbook Amount","GL / Cashbook Debit","GL / Cashbook Credit","Matching Criteria Applied","Confidence","Matching Date","Status"])
    for m in BankReconMatch.query.filter_by(period_id=p.id).order_by(BankReconMatch.created_at).all():
        members=[BankReconTransaction.query.get(i.transaction_id) for i in BankReconMatchItem.query.filter_by(match_id=m.id).all()]
        members=[t for t in members if t]
        bs=sorted([t for t in members if t.source_type=="BANK"],key=lambda t:(t.transaction_date,t.id))
        cs=sorted([t for t in members if t.source_type in ("GL","CASHBOOK")],key=lambda t:(t.transaction_date,t.id))
        match_status="Matched" if members and all(x.match_status=="Matched" for x in members) else "Pending Review"
        # Repeat the bank side for grouped matches so every corresponding GL leg is visible.
        rows=max(len(bs),len(cs))
        for i in range(rows):
            b=bs[min(i,len(bs)-1)] if bs else None
            c=cs[min(i,len(cs)-1)] if cs else None
            ba,bd,bc=_export_side_amounts(b); ga,gd,gc=_export_side_amounts(c)
            matched_ws.append([m.id,b.transaction_date if b else None,b.reference if b else None,b.cheque_number if b else None,
                b.description if b else None,b.counterparty if b else None,ba,bd,bc,
                c.transaction_date if c else None,c.reference if c else None,c.cheque_number if c else None,
                c.description if c else None,c.counterparty if c else None,ga,gd,gc,
                m.method,m.confidence,m.created_at,match_status])
    matched_ws.freeze_panes="A2"; matched_ws.auto_filter.ref=matched_ws.dimensions
    for col,width in {"A":12,"B":16,"C":22,"D":18,"E":48,"F":26,"G":18,"H":16,"I":16,"J":18,"K":24,"L":20,"M":48,"N":26,"O":18,"P":18,"Q":18,"R":62,"S":20,"T":22,"U":18}.items(): matched_ws.column_dimensions[col].width=width

    # Outstanding schedule includes carried-forward items from earlier months, not only current-period imports.
    outstanding_ws=wb.create_sheet("Outstanding Aging")
    outstanding_ws.append(["Original Period","Source","Transaction Date","Age (Days)","Aging Bucket","Reference","Cheque No.","Narration","Counterparty","Debit","Credit","Signed Amount","Status"])
    prior_periods=BankReconPeriod.query.filter(BankReconPeriod.account_id==p.account_id,BankReconPeriod.period<=p.period).all()
    prior_ids=[x.id for x in prior_periods]
    open_lines=BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_ids),BankReconTransaction.match_status.notin_(["Matched","Resolved"])).order_by(BankReconTransaction.transaction_date).all()
    today=datetime.utcnow().date()
    for t in open_lines:
        age=max(0,(today-t.transaction_date).days); bucket="0–30 days" if age<=30 else "31–60 days" if age<=60 else "61–90 days" if age<=90 else "Over 90 days"
        tp=BankReconPeriod.query.get(t.period_id)
        outstanding_ws.append([tp.period if tp else "",t.source_type,t.transaction_date,age,bucket,t.reference,t.cheque_number,t.description,t.counterparty,float(t.debit or 0),float(t.credit or 0),float(t.amount or 0),t.match_status])

    # Explicitly identify reviewed bank charges / VAT items included as reconciling items.
    included_exceptions=[e for e in exceptions if e.status=="Included in Reconciliation"]
    included_total=_Decimal("0.00")
    for e in included_exceptions:
        tx=BankReconTransaction.query.filter_by(id=e.transaction_id,period_id=p.id).first() if e.transaction_id else None
        if tx:
            included_total += _Decimal(str(tx.amount or 0))
    ws.append([]); ws.append(["Reviewed items marked Included in Reconciliation", len(included_exceptions)])
    ws.append(["Net signed amount of linked included transactions", float(included_total)])
    ws.append(["Note", "Included items are separately disclosed below; avoid double-counting them in manual balance adjustments."])

    # Main audit schedule: bank statement line is always shown first, followed by its GL/Cashbook counterpart.
    pair=wb.create_sheet("Bank vs GL Matching")
    pair.append(["Match Group","Line","Bank Date","Bank Reference","Bank Description","Bank Amount","Bank Debit","Bank Credit","GL Date","GL Reference","GL Description","GL Amount","GL Debit","GL Credit","Match Method","Confidence / Status"])
    match_items=BankReconMatchItem.query.all()
    item_tx={i.transaction_id:i.match_id for i in match_items}
    match_by_id={m.id:m for m in BankReconMatch.query.filter_by(period_id=p.id).all()}
    grouped={}
    for t in txs:
        mid=item_tx.get(t.id)
        if mid in match_by_id:
            grouped.setdefault(mid,[]).append(t)
    emitted=set()
    def _add_pair_row(group_label, line_label, b=None, g=None, method="", confidence=""):
        ba,bd,bc=_export_side_amounts(b); ga,gd,gc=_export_side_amounts(g)
        pair.append([group_label,line_label,
            b.transaction_date if b else None,b.reference if b else None,b.description if b else None,ba,bd,bc,
            g.transaction_date if g else None,g.reference if g else None,g.description if g else None,ga,gd,gc,method,confidence])
    for mid, members in sorted(grouped.items()):
        m=match_by_id[mid]
        b_rows=sorted([t for t in members if t.source_type=="BANK"],key=lambda t:(t.transaction_date,t.id))
        g_rows=sorted([t for t in members if t.source_type in ("GL","CASHBOOK")],key=lambda t:(t.transaction_date,t.id))
        label=f"MATCH-{mid}"
        if b_rows and g_rows:
            for idx,b in enumerate(b_rows):
                g=g_rows[idx] if idx<len(g_rows) else None
                _add_pair_row(label,"Matched pair" if g else "Bank side",b,g,m.method,m.confidence)
                emitted.add(b.id)
                if g: emitted.add(g.id)
            for g in g_rows[len(b_rows):]:
                _add_pair_row(label,"Additional GL side",None,g,m.method,m.confidence); emitted.add(g.id)
        else:
            for t in members:
                if t.source_type=="BANK": _add_pair_row(label,"Bank only in match group",t,None,m.method,m.confidence)
                else: _add_pair_row(label,"GL only in match group",None,t,m.method,m.confidence)
                emitted.add(t.id)
    for t in sorted(txs,key=lambda x:(x.transaction_date,x.id)):
        if t.id in emitted: continue
        if t.source_type=="BANK": _add_pair_row("UNMATCHED","Bank statement – no GL match",t,None,"",t.match_status)
        else: _add_pair_row("UNMATCHED","GL/Cashbook – no bank match",None,t,"",t.match_status)
    pair.freeze_panes="A2"; pair.auto_filter.ref=pair.dimensions
    for col,width in {'A':16,'B':27,'C':14,'D':22,'E':48,'F':18,'G':16,'H':16,'I':14,'J':22,'K':48,'L':18,'M':16,'N':16,'O':58,'P':22}.items(): pair.column_dimensions[col].width=width

    inc=wb.create_sheet("Included Recon Items")
    inc.append(["Category","Bank / GL Date","Source","Reference","Description","Signed Amount","Review Status","Explanation / Evidence"])
    for e in included_exceptions:
        tx=BankReconTransaction.query.filter_by(id=e.transaction_id,period_id=p.id).first() if e.transaction_id else None
        inc.append([e.category,tx.transaction_date if tx else None,tx.source_type if tx else None,tx.reference if tx else None,
                    tx.description if tx else None,float(tx.amount or 0) if tx else None,e.status,e.explanation])
    inc.freeze_panes="A2"; inc.auto_filter.ref=inc.dimensions
    for col,width in {'A':26,'B':16,'C':14,'D':22,'E':48,'F':18,'G':28,'H':60}.items(): inc.column_dimensions[col].width=width

    def transaction_sheet(title, rows):
        sh=wb.create_sheet(title); sh.append(["Source","Date","Value Date","Reference","Description","Debit","Credit","Signed Amount","Currency","Status"])
        for t in rows: sh.append([t.source_type,t.transaction_date,t.value_date,t.reference,t.description,float(t.debit or 0),float(t.credit or 0),float(t.amount or 0),t.currency,t.match_status])
        sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions
        for col,width in {'A':14,'B':14,'C':14,'D':22,'E':55,'F':16,'G':16,'H':18,'I':12,'J':18}.items(): sh.column_dimensions[col].width=width
    transaction_sheet("Unmatched Transactions",BankReconTransaction.query.filter(BankReconTransaction.period_id.in_(prior_ids),BankReconTransaction.match_status.notin_(["Matched","Resolved"])).order_by(BankReconTransaction.transaction_date).all())

    bank_ex=wb.create_sheet("Bank Exceptions")
    bank_ex.append(["Original Period","Date","Reference","Cheque No.","Narration","Counterparty","Debit","Credit","Amount","Status"])
    for t in open_lines:
        if t.source_type=="BANK":
            tp=BankReconPeriod.query.get(t.period_id)
            bank_ex.append([tp.period if tp else "",t.transaction_date,t.reference,t.cheque_number,t.description,t.counterparty,float(t.debit or 0),float(t.credit or 0),float(t.amount or 0),t.match_status])
    book_ex=wb.create_sheet("Cashbook Exceptions")
    book_ex.append(["Original Period","Source","Date","Reference","Cheque No.","Narration","Counterparty","Debit","Credit","Amount","Status"])
    for t in open_lines:
        if t.source_type in ("GL","CASHBOOK"):
            tp=BankReconPeriod.query.get(t.period_id)
            book_ex.append([tp.period if tp else "",t.source_type,t.transaction_date,t.reference,t.cheque_number,t.description,t.counterparty,float(t.debit or 0),float(t.credit or 0),float(t.amount or 0),t.match_status])
    audit_ws=wb.create_sheet("Matching Audit Trail")
    audit_ws.append(["Audit Date","Action","Actor","Details"])
    for a in BankReconAuditLog.query.filter_by(period_id=p.id).order_by(BankReconAuditLog.created_at).all():
        audit_ws.append([a.created_at,a.action,a.actor,a.details])
    for sh in (bank_ex,book_ex,audit_ws):
        sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions

    exws=wb.create_sheet("Exceptions"); exws.append(["Category","Explanation","Responsible Officer","Expected Resolution","Status"])
    for e in exceptions: exws.append([e.category,e.explanation,e.responsible_officer,e.expected_resolution_date,e.status])
    exws.freeze_panes="A2"; exws.auto_filter.ref=exws.dimensions

    vat=wb.create_sheet("VAT on Bank Charges")
    vat.append(["Potential bank-charge VAT review – estimates only; verify bank tax invoice / VAT evidence before claiming input VAT"])
    vat.append(["Date","Bank Reference","Description","Bank Charge Base (TZS)","VAT Rate","Estimated VAT","VAT per GL / Tax Invoice","Variance","GL Match / Reference","Marked for Reconciliation?","Evidence / Review Notes"])
    keywords=("bank charge","bank fee","commission","service charge","ledger fee","transaction fee","sms fee","maintenance fee")
    row=3
    for t in bank:
        desc=(t.description or "").lower()
        if t.debit and abs(float(t.debit))>0 and any(k in desc for k in keywords):
            vat.cell(row,1,t.transaction_date); vat.cell(row,2,t.reference); vat.cell(row,3,t.description)
            vat.cell(row,4,abs(float(t.debit))); vat.cell(row,5,0.18); vat.cell(row,6,f'=D{row}*E{row}')
            vat.cell(row,7,None); vat.cell(row,8,f'=IF(G{row}="","",F{row}-G{row})')
            linked=[e for e in exceptions if e.transaction_id==t.id and e.category in ("Bank Charges","VAT on Bank Charges")]
            vat.cell(row,9,"; ".join(e.category+" / "+e.status for e in linked) if linked else "Not yet classified")
            vat.cell(row,10,"YES" if any(e.status=="Included in Reconciliation" for e in linked) else "NO")
            vat.cell(row,11,"Confirm VAT treatment and supporting tax invoice; estimate is not a VAT claim")
            row+=1
    if row==3: vat.append(["No likely bank-charge lines identified from transaction descriptions. Classify relevant bank debit transactions as Bank Charges or VAT on Bank Charges in the worklist."])
    vat.freeze_panes="A3"; vat.auto_filter.ref=f"A2:I{max(2,row-1)}"
    for col,width in {'A':14,'B':22,'C':48,'D':22,'E':14,'F':18,'G':24,'H':18,'I':34,'J':24,'K':72}.items(): vat.column_dimensions[col].width=width
    for r in range(3,row): vat.cell(r,5).number_format='0.00%'

    # Build the required final workbook structure (exactly eight worksheets).
    # Bank signed convention: credit positive/debit negative. GL convention: debit positive/credit negative.
    note_specs = [
        ("Note 1 – Bank Credits not in GL", [t for t in open_lines if t.source_type == "BANK" and _bank_recon_signed_amount(t) > 0]),
        ("Note 2 – GL Credits not in Bank", [t for t in open_lines if t.source_type in ("GL", "CASHBOOK") and _bank_recon_signed_amount(t) < 0]),
        ("Note 3 – Bank Debits not in GL", [t for t in open_lines if t.source_type == "BANK" and _bank_recon_signed_amount(t) < 0]),
        ("Note 4 – GL Debits not in Bank", [t for t in open_lines if t.source_type in ("GL", "CASHBOOK") and _bank_recon_signed_amount(t) > 0]),
    ]
    # Remove legacy supplementary tabs so the delivered workbook has exactly the agreed eight tabs.
    keep = {"Reconciliation Statement", "Matched Transactions", "Outstanding Aging", "Matching Audit Trail"}
    for sh in list(wb.worksheets):
        if sh.title not in keep:
            wb.remove(sh)
    outstanding_ws = wb["Outstanding Aging"]
    outstanding_ws.title = "Outstanding Items Movement"
    audit_ws = wb["Matching Audit Trail"]
    audit_ws.title = "Reconciliation Audit Trail"
    # The main statement links directly to each supporting note schedule.
    ws.append([]); ws.append(["OUTSTANDING ITEMS BY CATEGORY", "Amount", "Supporting schedule"])
    for title, rows in note_specs:
        total = sum((_bank_recon_signed_amount(t) for t in rows), _Decimal("0.00"))
        ws.append([title, float(total), "Open supporting note"])
        link_cell = ws.cell(ws.max_row, 3)
        link_cell.hyperlink = f"#'{title}'!A1"
        link_cell.style = "Hyperlink"
    # Add the four transaction-level supporting notes with traceable source IDs.
    for title, rows in note_specs:
        sh = wb.create_sheet(title)
        sh.append(["Source Transaction ID", "Original Period", "Source", "Transaction Date", "Reference", "Cheque Number", "Description / Narration", "Counterparty", "Debit", "Credit", "Signed Amount", "Age (Days)", "Ageing Category", "Status"])
        for t in sorted(rows, key=lambda x: (x.transaction_date, x.id)):
            source_period = BankReconPeriod.query.get(t.period_id)
            age = max(0, (datetime.utcnow().date() - t.transaction_date).days)
            bucket = "0–31 days" if age <= 31 else "31–60 days" if age <= 60 else "61–90 days" if age <= 90 else "91–180 days" if age <= 180 else "181–365 days" if age <= 365 else "Over 365 days"
            sh.append([t.id, source_period.period if source_period else "", t.source_type, t.transaction_date, t.reference, t.cheque_number, t.description, t.counterparty, float(t.debit or 0), float(t.credit or 0), float(_bank_recon_signed_amount(t)), age, bucket, t.match_status])
        sh.freeze_panes = "A2"; sh.auto_filter.ref = sh.dimensions
        for col, width in {"A":18,"B":16,"C":12,"D":16,"E":22,"F":18,"G":48,"H":26,"I":16,"J":16,"K":18,"L":14,"M":18,"N":18}.items(): sh.column_dimensions[col].width = width
    # Rename and retain the existing movement schedule and audit trail as the final two required tabs.
    wb._sheets = [wb["Reconciliation Statement"], wb[note_specs[0][0]], wb[note_specs[1][0]], wb[note_specs[2][0]], wb[note_specs[3][0]], wb["Matched Transactions"], wb["Outstanding Items Movement"], wb["Reconciliation Audit Trail"]]

    data=BytesIO(); wb.save(data); data.seek(0)
    return send_file(data,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,
        download_name=f"Bank_Reconciliation_{p.period}_{p.id}.xlsx")


@app.context_processor
def inject_globals():
    unread_notification_count = 0
    if session.get("role") in ("tax", "admin"):
        try:
            actor = _tax_actor_name()
            read_ids = db.session.query(InAppNotificationRead.notification_id).filter_by(actor_name=actor)
            unread_notification_count = InAppNotification.query.filter(~InAppNotification.id.in_(read_ids)).count()
        except Exception:
            # Keep the portal usable during first-time database initialization.
            unread_notification_count = 0
    initiator_unread_count = 0
    if session.get("role") == "initiator":
        try:
            initiator_unread_count = InitiatorNotification.query.filter_by(recipient_email=_initiator_email(), read_at=None).count()
        except Exception:
            initiator_unread_count = 0
    return {"current_role": session.get("role"), "current_actor": session.get("actor_name"),
            "unread_notification_count": unread_notification_count, "initiator_unread_count": initiator_unread_count}

def _run_safe_startup_migrations():
    """Apply narrowly scoped, idempotent schema repairs for existing deployments.

    This migration only adds the missing PortalEmailLog.module column and its
    index. It never drops, truncates, recreates, or rewrites existing records.
    """
    try:
        inspector = inspect(db.engine)
        # Widen intelligent match explanations without changing or deleting records.
        if inspector.has_table("bank_recon_matches") and db.engine.dialect.name == "postgresql":
            match_columns = {column["name"]: column for column in inspector.get_columns("bank_recon_matches")}
            method_column = match_columns.get("method")
            current_length = getattr(method_column.get("type"), "length", None) if method_column else None
            if method_column and current_length is not None and current_length < 255:
                with db.engine.begin() as connection:
                    connection.execute(text(
                        "ALTER TABLE bank_recon_matches ALTER COLUMN method TYPE VARCHAR(255)"
                    ))
                logger.info("Applied additive migration: bank_recon_matches.method widened to VARCHAR(255)")

        if not inspector.has_table("portal_email_logs"):
            # db.create_all() should have created it; fail visibly if it did not.
            logger.warning("Startup migration skipped: portal_email_logs table not found")
            return

        columns = {column["name"] for column in inspector.get_columns("portal_email_logs")}
        # Additive compatibility migration for legacy email-log tables.
        # Existing rows and all unrelated tables are preserved.
        required_columns = {
            "module": "VARCHAR(80)",
            "event_key": "VARCHAR(100)",
            "reference_id": "INTEGER",
            "recipient": "VARCHAR(1000)",
            "subject": "VARCHAR(255)",
            "status": "VARCHAR(30)",
            "attempts": "INTEGER",
            "error_message": "VARCHAR(2000)",
            "created_at": "TIMESTAMP",
            "sent_at": "TIMESTAMP",
        }
        with db.engine.begin() as connection:
            for column_name, sql_type in required_columns.items():
                if column_name not in columns:
                    logger.warning("Applying additive migration: portal_email_logs.%s", column_name)
                    connection.execute(text(
                        f"ALTER TABLE portal_email_logs ADD COLUMN {column_name} {sql_type}"
                    ))
            # Populate safe values for legacy rows before application reads them.
            connection.execute(text(
                "UPDATE portal_email_logs SET module='general' WHERE module IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET event_key='legacy' WHERE event_key IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET recipient='UNKNOWN' WHERE recipient IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET subject='Legacy notification' WHERE subject IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET status='unknown' WHERE status IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET attempts=0 WHERE attempts IS NULL"
            ))
            connection.execute(text(
                "UPDATE portal_email_logs SET created_at=CURRENT_TIMESTAMP WHERE created_at IS NULL"
            ))
            connection.execute(text(
                "CREATE INDEX IF NOT EXISTS ix_portal_email_logs_module ON portal_email_logs (module)"
            ))
            connection.execute(text(
                "CREATE INDEX IF NOT EXISTS ix_portal_email_logs_event_key ON portal_email_logs (event_key)"
            ))
            connection.execute(text(
                "CREATE INDEX IF NOT EXISTS ix_portal_email_logs_status ON portal_email_logs (status)"
            ))
        logger.info("Portal email log schema compatibility check completed")
        logger.info("Portal email log schema check completed")
    except Exception:
        # Do not prevent the whole portal from starting; the traceback is
        # recorded so a failed migration can be diagnosed from Render logs.
        logger.exception("Portal email log startup migration failed")


def _ensure_cettp_schema():
    """Create missing CETTP tables only when the target is recognisably CETTP.

    An empty database is allowed for a first installation. A non-empty database
    containing no CETTP anchor tables is treated as a likely wrong/shared DB and
    startup fails closed instead of creating a second empty application schema.
    Existing tables and rows are never dropped, truncated or rewritten here.
    """
    try:
        before = set(inspect(db.engine).get_table_names())
        anchors = {"cettp_users", "case", "efd_recon_batches"}
        if before and not (before & anchors):
            raise RuntimeError(
                "Connected database is non-empty but no CETTP anchor table was found. "
                "Refusing automatic table creation; verify DATABASE_URL before deployment."
            )
        db.create_all()  # SQLAlchemy checkfirst creates missing tables only.
        # V3.12.60 compatibility repair: older production databases may have
        # efd_invoice_requests but predate the verified_at model column.
        # Add it before any request query can select the mapped column. This is
        # idempotent and preserves every existing request and attachment.
        if "efd_invoice_requests" in set(inspect(db.engine).get_table_names()):
            efd_request_columns = {
                column["name"]
                for column in inspect(db.engine).get_columns("efd_invoice_requests")
            }
            if "verified_at" not in efd_request_columns:
                with db.engine.begin() as conn:
                    conn.execute(text(
                        "ALTER TABLE efd_invoice_requests ADD COLUMN verified_at TIMESTAMP NULL"
                    ))
                logger.warning(
                    "Applied additive schema repair: efd_invoice_requests.verified_at added"
                )
        # Widen the Tax Calendar activity column for descriptive tasks such as
        # "Response to audit findings". PostgreSQL enforces VARCHAR limits, so
        # changing only the model is insufficient for existing Render databases.
        if db.engine.dialect.name == "postgresql" and "tax_deadline" in set(inspect(db.engine).get_table_names()):
            tax_cols = {c["name"]: c for c in inspect(db.engine).get_columns("tax_deadline")}
            activity_type = tax_cols.get("activity", {}).get("type")
            activity_length = getattr(activity_type, "length", None)
            if activity_length is not None and activity_length < 100:
                with db.engine.begin() as conn:
                    conn.execute(text(
                        "ALTER TABLE tax_deadline ALTER COLUMN activity TYPE VARCHAR(100)"
                    ))
                logger.info("Tax Calendar activity column widened from VARCHAR(%s) to VARCHAR(100)", activity_length)
        # Additive reconciliation metadata migration; never drops or rewrites existing rows.
        if "bank_recon_transactions" in set(inspect(db.engine).get_table_names()):
            cols={c["name"] for c in inspect(db.engine).get_columns("bank_recon_transactions")}
            with db.engine.begin() as conn:
                if "cheque_number" not in cols:
                    conn.execute(text("ALTER TABLE bank_recon_transactions ADD COLUMN cheque_number VARCHAR(100)"))
                if "counterparty" not in cols:
                    conn.execute(text("ALTER TABLE bank_recon_transactions ADD COLUMN counterparty VARCHAR(240)"))
                if "is_opening_item" not in cols:
                    conn.execute(text("ALTER TABLE bank_recon_transactions ADD COLUMN is_opening_item BOOLEAN NOT NULL DEFAULT FALSE"))
        after = set(inspect(db.engine).get_table_names())
        created = sorted(after - before)
        if created:
            logger.warning("CETTP safe schema check created missing tables: %s", ", ".join(created))
        else:
            logger.info("CETTP safe schema check: all model tables already exist")
        return True
    except Exception:
        logger.exception("CETTP safe schema check failed; verify DATABASE_URL and restore point before proceeding")
        raise


with app.app_context():
    _ensure_cettp_schema()
    # Seed only missing standard bank accounts; never overwrite administrator edits.
    try:
        for _code, _number, _name, _officer in BANK_RECON_SEED:
            if not BankReconAccount.query.filter_by(account_code=_code).first():
                db.session.add(BankReconAccount(account_code=_code, account_number=_number,
                    account_name=_name, responsible_officer=_officer))
        db.session.commit()
    except Exception:
        db.session.rollback()
        logger.exception("Bank reconciliation account seed could not be completed")
    # Bootstrap the designated environment administrator without overwriting a healthy
    # active Admin password on every restart. Repair only this configured account.
    bootstrap_email = os.environ.get("CETTP_ADMIN_EMAIL", "").strip().lower()
    bootstrap_password = os.environ.get("CETTP_ADMIN_PASSWORD", "")
    bootstrap_name = os.environ.get("CETTP_ADMIN_NAME", "CETTP Administrator").strip() or "CETTP Administrator"
    if bootstrap_email and len(bootstrap_password) >= 8:
        bootstrap_user = CETTPUser.query.filter(func.lower(CETTPUser.email) == bootstrap_email).first()
        if bootstrap_user is None:
            bootstrap_user = CETTPUser(
                email=bootstrap_email, full_name=bootstrap_name, role="admin",
                password_hash=generate_password_hash(bootstrap_password), active=True,
                must_change_password=False, created_by="environment bootstrap"
            )
            db.session.add(bootstrap_user)
            db.session.commit()
            logger.info("Environment administrator account created")
        elif not bootstrap_user.active or bootstrap_user.role != "admin":
            bootstrap_user.active = True
            bootstrap_user.role = "admin"
            bootstrap_user.password_hash = generate_password_hash(bootstrap_password)
            bootstrap_user.must_change_password = False
            if not bootstrap_user.full_name:
                bootstrap_user.full_name = bootstrap_name
            db.session.commit()
            logger.warning("Configured environment administrator account was repaired")
    elif bootstrap_email and bootstrap_password and len(bootstrap_password) < 8:
        logger.warning("Initial Admin bootstrap skipped: CETTP_ADMIN_PASSWORD must be at least 8 characters")
    elif bool(bootstrap_email) != bool(bootstrap_password):
        logger.warning("Initial Admin bootstrap skipped: CETTP_ADMIN_EMAIL and CETTP_ADMIN_PASSWORD must both be set")
    # Additive schema updates for the WHT TIN Matching enhancements.
    try:
        inspector=inspect(db.engine)
        with db.engine.begin() as connection:
            if inspector.has_table('wht_tin_batch') and 'period' not in {c['name'] for c in inspector.get_columns('wht_tin_batch')}:
                connection.execute(text('ALTER TABLE wht_tin_batch ADD COLUMN period VARCHAR(7)'))
            if inspector.has_table('supplier_tin_master') and 'created_import_batch_id' not in {c['name'] for c in inspector.get_columns('supplier_tin_master')}:
                connection.execute(text('ALTER TABLE supplier_tin_master ADD COLUMN created_import_batch_id INTEGER'))
            if inspector.has_table('efd_recon_rows'):
                efd_columns = {c['name'] for c in inspector.get_columns('efd_recon_rows')}
                if 'premium_ex_vat' not in efd_columns:
                    connection.execute(text('ALTER TABLE efd_recon_rows ADD COLUMN premium_ex_vat NUMERIC(20,2)'))
                if 'vat_amount' not in efd_columns:
                    connection.execute(text('ALTER TABLE efd_recon_rows ADD COLUMN vat_amount NUMERIC(20,2)'))
    except Exception:
        logger.exception('WHT TIN Matching additive migration failed')
    _run_safe_startup_migrations()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=os.environ.get("FLASK_DEBUG") == "1")
