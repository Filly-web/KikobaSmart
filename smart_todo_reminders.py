"""Smart To Do List scheduled notifications and compact HTML management digest."""
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from html import escape
from sqlalchemy import text

from app import (
    app, db, CETTPUser, SmartTodoTask, SmartTodoDayName, PortalEmailLog,
    _central_send_email, TaxDeadline, Case, EFDInvoiceRequest, InvestmentWHT, BankReconException,
)

TZ = ZoneInfo("Africa/Dar_es_Salaam")


def day_names():
    defaults = {
        0: "Mapambano", 1: "Canuth", 2: "Winning Wednesday",
        3: "Thunder Thursday", 4: "Focus Friday",
        5: "Reset Saturday", 6: "Sunday Reflection",
    }
    for row in SmartTodoDayName.query.all():
        defaults[row.weekday] = row.nickname
    return defaults


def _already_sent(event_key, user_id):
    return PortalEmailLog.query.filter_by(
        module="smart_to_do_list", event_key=event_key,
        reference_id=user_id, status="sent",
    ).first() is not None


def send_user(user, subject, body, event_key, html_body=None):
    if not user.email:
        return False, "User has no email address"
    return _central_send_email(
        "smart_to_do_list", event_key, subject, body,
        recipients=["faugusti@britam.co.tz"], reference_id=user.id,
        html_body=html_body,
    )


def _management_digest(user, now_local, period_label):
    """Return a concise plain-text and HTML dashboard from live CETTP records."""
    today = now_local.date()
    horizon = today + timedelta(days=5)

    deadlines = TaxDeadline.query.filter(
        TaxDeadline.due_date <= horizon,
        ~TaxDeadline.status.in_(["Completed", "Not Applicable"]),
    ).order_by(TaxDeadline.due_date.asc()).all()
    overdue = [d for d in deadlines if d.due_date < today]
    due_soon = [d for d in deadlines if today <= d.due_date <= horizon]

    open_cases = Case.query.filter(Case.workflow_status != "Closed").order_by(Case.created_at.asc()).all()
    efd_all = EFDInvoiceRequest.query.order_by(EFDInvoiceRequest.created_at.asc()).all()
    excluded_efd = {"completed", "processed", "closed", "deleted", "rejected", "cancelled"}
    efd_pending = [e for e in efd_all if (e.status or "").strip().lower() not in excluded_efd]

    matured_investments = InvestmentWHT.query.filter(InvestmentWHT.maturity_date <= today).order_by(InvestmentWHT.maturity_date.asc()).all()
    wht_followups = [w for w in matured_investments if w.outstanding_wht > 0 or not w.certificate_data]
    unresolved = BankReconException.query.filter(
        ~BankReconException.status.in_(["Resolved", "Closed", "Completed"])
    ).order_by(BankReconException.created_at.asc()).all()

    tasks = SmartTodoTask.query.filter_by(user_id=user.id, planned_date=today).all()
    completed = sum(1 for t in tasks if t.status == "Completed")
    pending = sum(1 for t in tasks if t.status == "Pending")
    completion = round(completed / len(tasks) * 100) if tasks else 0

    def age_days(record):
        created = getattr(record, "created_at", None)
        return max(0, (today - created.date()).days) if created else 0

    def e(value):
        return escape(str(value if value not in (None, "") else "—"))

    def pill(label, tone="grey"):
        palette = {"red": ("#FDECEC", "#A61B1B"), "amber": ("#FFF4D6", "#805600"),
                   "green": ("#E8F5EC", "#176B35"), "blue": ("#EAF2FF", "#174EA6"),
                   "grey": ("#F1F3F5", "#495057")}
        bg, fg = palette.get(tone, palette["grey"])
        return f'<span style="display:inline-block;padding:4px 8px;border-radius:12px;background:{bg};color:{fg};font-size:12px;font-weight:700;white-space:nowrap">{e(label)}</span>'

    def table(headers, rows):
        if not rows:
            return '<p style="color:#687385;margin:8px 0">No items requiring attention.</p>'
        th = ''.join(f'<th style="text-align:left;padding:9px 10px;background:#F3F6FA;color:#455468;font-size:12px">{e(h)}</th>' for h in headers)
        body = ''.join('<tr>' + ''.join(f'<td style="padding:9px 10px;border-bottom:1px solid #E8EDF2;font-size:12px;vertical-align:top">{cell}</td>' for cell in row) + '</tr>' for row in rows)
        return f'<div style="overflow-x:auto"><table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse"><thead><tr>{th}</tr></thead><tbody>{body}</tbody></table></div>'

    tax_rows = []
    for d in (overdue + due_soon)[:5]:
        state = "OVERDUE" if d.due_date < today else "DUE SOON"
        tax_rows.append([e(d.obligation), e(d.due_date.strftime("%d %b %Y")), pill(state, "red" if state == "OVERDUE" else "amber"), e(d.assigned_to or "Unassigned")])

    case_rows = []
    for c in open_cases[:5]:
        case_rows.append([e(c.reference), e(c.customer_name), e(c.workflow_status), f'{age_days(c)} days', e(c.tax_owner or "Unassigned")])

    efd_rows = []
    for item in efd_pending[:5]:
        efd_rows.append([e(item.reference), e(item.supplier_name), pill(item.status or "Pending", "amber"), f'{age_days(item)} days'])

    wht_rows = []
    for w in wht_followups[:5]:
        reason = "WHT outstanding" if w.outstanding_wht > 0 else "Certificate pending"
        if w.outstanding_wht > 0 and not w.certificate_data:
            reason = "WHT & certificate outstanding"
        wht_rows.append([e(w.bank_name), e(w.maturity_date.strftime("%d %b %Y")), f'{float(w.outstanding_wht):,.2f}', pill(reason, "red" if w.outstanding_wht > 0 else "amber")])

    recon_rows = []
    for item in unresolved[:5]:
        recon_rows.append([e(item.category), e(item.status), f'{age_days(item)} days', e(item.responsible_officer or "Unassigned")])

    if tasks:
        todo_status = f"{completed}/{len(tasks)} completed · {pending} pending"
        todo_detail = f"Completion: {completion}%"
    else:
        todo_status = "No tasks entered"
        todo_detail = "Please enter today's planned activities."

    metrics = [
        (len(overdue), "OVERDUE TAX ITEMS", "red"),
        (len(open_cases), "OPEN CASES", "amber" if open_cases else "green"),
        (len(efd_pending), "EFD TO REVIEW", "amber" if efd_pending else "green"),
        (len(wht_followups), "WHT FOLLOW-UPS", "red" if wht_followups else "green"),
    ]
    metric_html = ''.join(f'<td width="25%" style="padding:6px"><div style="background:#F4F7FB;border-radius:9px;padding:13px 8px;text-align:center"><div style="font-size:25px;font-weight:800;color:{"#B42318" if tone=="red" else "#805600" if tone=="amber" else "#176B35"};line-height:1.2">{count}</div><div style="font-size:10px;color:#526174;font-weight:700;letter-spacing:.3px">{label}</div></div></td>' for count, label, tone in metrics)

    sections = [
        ("Tax calendar", f'{len(overdue)} overdue · {len(due_soon)} due within 5 days', table(["Obligation", "Due date", "Status", "Owner"], tax_rows)),
        ("Cancellation / endorsement cases", f'{len(open_cases)} open', table(["Reference", "Customer", "Stage", "Age", "Owner"], case_rows)),
        ("EFD requests", f'{len(efd_pending)} awaiting action', table(["Reference", "Supplier", "Status", "Age"], efd_rows)),
        ("Investment WHT", f'{len(wht_followups)} matured follow-ups', table(["Bank", "Maturity", "Outstanding WHT (TZS)", "Action"], wht_rows)),
        ("Bank reconciliation", f'{len(unresolved)} unresolved exceptions', table(["Issue", "Status", "Age", "Owner"], recon_rows)),
    ]
    section_html = ''.join(f'<h3 style="font-size:15px;color:#1D3557;margin:22px 0 5px">{title} <span style="font-size:12px;font-weight:400;color:#64748B">· {summary}</span></h3>{content}' for title, summary, content in sections)
    extra = lambda total, shown: f'<p style="font-size:11px;color:#687385;margin:5px 0 0">Showing {shown} of {total} items. Open CETTP for the complete register.</p>' if total > shown else ''
    section_html += extra(len(overdue) + len(due_soon), len(tax_rows))
    section_html += extra(len(open_cases), len(case_rows))
    section_html += extra(len(efd_pending), len(efd_rows))
    section_html += extra(len(wht_followups), len(wht_rows))
    section_html += extra(len(unresolved), len(recon_rows))

    html_body = f'''<!doctype html><html><body style="margin:0;padding:20px;background:#F4F6F9;font-family:Arial,Helvetica,sans-serif;color:#263445">
    <div style="max-width:850px;margin:0 auto;background:#FFFFFF;border:1px solid #E5EAF0;border-radius:12px;overflow:hidden">
      <div style="background:#17365D;padding:22px 24px;color:#FFFFFF"><div style="font-size:11px;letter-spacing:1.2px;font-weight:700;color:#C9D8EA">CETTP · TAX COMPLIANCE</div><h1 style="font-size:22px;margin:8px 0 4px">Daily Management Digest</h1><div style="font-size:13px;color:#DCE7F3">{e(period_label)} · Prepared {e(now_local.strftime('%A, %d %B %Y · %I:%M %p EAT'))}</div></div>
      <div style="padding:20px 24px"><p style="font-size:14px;margin:0 0 12px;color:#526174">Management snapshot · Items requiring attention</p><table role="presentation" cellpadding="0" cellspacing="0" width="100%"><tr>{metric_html}</tr></table>
      {section_html}
      <div style="margin-top:22px;padding:15px 16px;background:#F1F6FC;border-left:4px solid #2D6AA6;border-radius:5px"><strong style="font-size:14px;color:#1D3557">Today's Smart To Do status</strong><div style="font-size:13px;margin-top:6px">{e(todo_status)} · {e(todo_detail)}</div></div>
      <p style="font-size:12px;line-height:1.6;color:#526174;margin:18px 0 0">Please ensure outstanding items are assigned, updated and progressed. This is a management snapshot; use CETTP for full details and updates.</p>
      <div style="border-top:1px solid #E8EDF2;margin-top:20px;padding-top:12px;font-size:11px;color:#7A8796">Automated notification · CETTP Tax Compliance</div></div></div></body></html>'''

    plain = [f"CETTP DAILY MANAGEMENT DIGEST – {period_label}", f"Prepared: {now_local:%A, %d %B %Y %I:%M %p} EAT", "",
             f"SUMMARY: {len(overdue)} overdue tax items | {len(open_cases)} open cases | {len(efd_pending)} EFD requests | {len(wht_followups)} WHT follow-ups | {len(unresolved)} reconciliation exceptions", ""]
    for title, summary, _ in sections:
        plain += [f"{title.upper()}: {summary}"]
    plain += ["", f"SMART TO DO: {todo_status}. {todo_detail}", "", "Please ensure outstanding items are assigned, updated and progressed. Open CETTP for full details.", "CETTP Tax Compliance"]
    return "\n".join(plain), html_body


def send_management_digests(now_local, slot=None):
    """Send one digest per slot, protected against overlapping scheduler requests.

    PostgreSQL advisory transaction locks serialize all workers for the same
    digest key. A committed processing reservation is written before SMTP is
    called, so a second worker cannot send the same slot while the first is
    working. Failed sends can be retried by a later scheduler invocation.
    """
    # The caller selects the intended slot. Default preserves direct-call compatibility.
    slot = slot or ("morning" if now_local.hour < 17 else "evening")
    if slot not in {"morning", "evening"}:
        raise ValueError("Digest slot must be morning or evening")
    event_key = f"management_digest_{now_local.date().isoformat()}_{'0800' if slot == 'morning' else '1700'}"
    subject = f"CETTP Daily Management Digest – {slot.title()} Overview"
    recipient = "faugusti@britam.co.tz"
    if db.engine.dialect.name != "postgresql":
        # Production is PostgreSQL. Keep a safe compatibility path for local
        # SQLite development, where PostgreSQL advisory locks are unavailable.
        if _already_sent(event_key, 0):
            return 0
        user = CETTPUser.query.filter(
            CETTPUser.active.is_(True), CETTPUser.role.in_(["tax", "admin"])
        ).order_by(CETTPUser.id.asc()).first()
        if not user:
            return 0
        body, html_body = _management_digest(
            user, now_local,
            "Morning overview" if slot == "morning" else "Evening progress overview",
        )
        ok, _ = _central_send_email(
            "smart_to_do_list", event_key, subject, body,
            recipients=[recipient], reference_id=0, html_body=html_body,
        )
        return 1 if ok else 0

    # Hold this transaction-level lock on a dedicated connection throughout
    # the SMTP operation. It is independent of _central_send_email's commits.
    lock_key = f"cettp:{event_key}:0"
    with db.engine.begin() as lock_conn:
        lock_conn.execute(
            text("SELECT pg_advisory_xact_lock(918273, hashtext(:lock_key))"),
            {"lock_key": lock_key},
        )
        existing = lock_conn.execute(text("""
            SELECT id, status, created_at
              FROM portal_email_logs
             WHERE module = 'smart_to_do_list'
               AND event_key = :event_key
               AND reference_id = 0
             ORDER BY id DESC
        """), {"event_key": event_key}).mappings().all()

        if any(row["status"] == "sent" for row in existing):
            return 0

        # Recover an abandoned reservation only after 30 minutes. This avoids
        # permanent suppression if a worker dies before attempting delivery.
        now_utc = datetime.utcnow()
        active_reservation = any(
            row["status"] == "processing"
            and row["created_at"] is not None
            and row["created_at"] >= now_utc - timedelta(minutes=30)
            for row in existing
        )
        if active_reservation:
            return 0

        # Retire stale reservations and reserve the slot before sending.
        lock_conn.execute(text("""
            UPDATE portal_email_logs
               SET status = 'failed',
                   error_message = 'Abandoned digest reservation; eligible for retry.'
             WHERE module = 'smart_to_do_list'
               AND event_key = :event_key
               AND reference_id = 0
               AND status = 'processing'
        """), {"event_key": event_key})
        reservation_id = lock_conn.execute(text("""
            INSERT INTO portal_email_logs
                (module, event_key, reference_id, recipient, subject,
                 status, attempts, created_at)
            VALUES
                ('smart_to_do_list', :event_key, 0, :recipient, :subject,
                 'processing', 0, :created_at)
            RETURNING id
        """), {
            "event_key": event_key, "recipient": recipient,
            "subject": subject, "created_at": now_utc,
        }).scalar_one()

        user = CETTPUser.query.filter(
            CETTPUser.active.is_(True), CETTPUser.role.in_(["tax", "admin"])
        ).order_by(CETTPUser.id.asc()).first()
        if not user:
            lock_conn.execute(text("""
                UPDATE portal_email_logs
                   SET status = 'failed', error_message = 'No active Tax Compliance or Administrator user.'
                 WHERE id = :id
            """), {"id": reservation_id})
            return 0

        period = "Morning overview" if slot == "morning" else "Evening progress overview"
        body, html_body = _management_digest(user, now_local, period)
        ok, error = _central_send_email(
            "smart_to_do_list", event_key, subject, body,
            recipients=[recipient], reference_id=0, html_body=html_body,
        )
        lock_conn.execute(text("""
            UPDATE portal_email_logs
               SET status = :status, attempts = 1,
                   sent_at = :sent_at, error_message = :error
             WHERE id = :id
        """), {
            "status": "sent" if ok else "failed",
            "sent_at": datetime.utcnow() if ok else None,
            "error": (error or None), "id": reservation_id,
        })
        return 1 if ok else 0


def run_smart_todo_reminders(now_utc=None):
    """Process all due Smart To Do emails once; safe for repeated scheduler calls."""
    now_utc = now_utc or datetime.utcnow()
    now_local = now_utc.replace(tzinfo=ZoneInfo("UTC")).astimezone(TZ)
    day_names()
    users = CETTPUser.query.filter(
        CETTPUser.active.is_(True), CETTPUser.role.in_(["tax", "admin"])
    ).all()
    stats = {"users": len(users), "morning": 0, "task_reminders": 0, "evening": 0}

    due_tasks = SmartTodoTask.query.filter_by(status="Pending").filter(
        SmartTodoTask.created_at <= now_utc - timedelta(hours=2)
    ).all()
    user_by_id = {u.id: u for u in users}
    for task in due_tasks:
        if task.last_reminded_at and task.last_reminded_at > now_utc - timedelta(hours=2):
            continue
        user = user_by_id.get(task.user_id)
        if not user:
            continue
        age_hours = max(2, int((now_utc - task.created_at).total_seconds() // 3600))
        event_key = f"task_reminder_{task.id}_{now_utc.strftime('%Y%m%d%H%M')}"
        ok, _ = send_user(
            user, "Reminder: Smart To Do List – Task still pending",
            f"Hello {user.full_name},\n\nThis is a reminder that the following task is still pending:\n\n{task.task_text}\nPriority: {task.priority}\nPlanned date: {task.planned_date:%d %B %Y}\nTime since added: approximately {age_hours} hours\n\nPlease update the task in CETTP. Reminders will continue every two hours until you mark it Completed.",
            event_key,
        )
        if ok:
            task.last_reminded_at = now_utc
            task.reminder_count = (task.reminder_count or 0) + 1
            db.session.commit()
            stats["task_reminders"] += 1

    # The external scheduler is expected to poll every 15 minutes. Use catch-up
    # windows rather than requiring a request to arrive during exactly the 08:00
    # or 17:00 hour: if a poll is delayed, the outstanding slot is still sent.
    # The per-date/per-slot event key prevents duplicates across repeated polls.
    digest_results = {}
    if 8 <= now_local.hour < 17:
        digest_results["morning"] = send_management_digests(now_local, slot="morning")
    elif now_local.hour >= 17:
        # If the morning poll was missed during an outage, deliver it first,
        # followed by the evening snapshot. Already-sent slots are skipped.
        digest_results["morning"] = send_management_digests(now_local, slot="morning")
        digest_results["evening"] = send_management_digests(now_local, slot="evening")
    stats["management_digest"] = digest_results
    stats["checked_at_eat"] = now_local.strftime("%Y-%m-%d %H:%M:%S %Z")
    return stats
