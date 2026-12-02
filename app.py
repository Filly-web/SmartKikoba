import os, secrets, csv, io, hashlib, re
from datetime import datetime, date, timedelta
from calendar import monthrange
from decimal import Decimal, ROUND_HALF_UP
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from flask_migrate import Migrate
from werkzeug.security import generate_password_hash, check_password_hash
from sqlalchemy import func, and_, inspect, text
from openpyxl import Workbook, load_workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
db = SQLAlchemy()
migrate = Migrate()
CUT_OFF = date(2026, 10, 31)
LOAN_SNAPSHOT_DATE = date(2026, 10, 30)
ROLES = ["Administrator", "Chairman", "Secretary", "Treasurer", "Accountant", "Member"]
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

class PortalMessage(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sender_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    recipient_member_id = db.Column(db.Integer, db.ForeignKey("member.id"))
    subject = db.Column(db.String(180), nullable=False)
    body = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    sender = db.relationship("User")
    recipient_member = db.relationship("Member")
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
    """Return the monthly minimums effective for a month.

    November 2026 is a fixed transition month: TZS 80,000 SHARE and TZS
    20,000 SOCIAL per member. From December 2026, effective-dated Group
    Settings determine the monthly minimums; later edits never rewrite November.
    """
    if period_start.year == 2026 and period_start.month == 11:
        return {"SHARE": Decimal("80000.00"), "SOCIAL": Decimal("20000.00")}
    history = (ContributionMinimumHistory.query
        .filter(ContributionMinimumHistory.effective_from <= period_start)
        .order_by(ContributionMinimumHistory.effective_from.desc()).first())
    if history:
        return {"SHARE": money(history.minimum_share), "SOCIAL": money(history.minimum_social)}
    share = Setting.query.filter_by(key="minimum_share").first()
    social = Setting.query.filter_by(key="minimum_social").first()
    return {"SHARE": money(share.value if share else "50000"),
            "SOCIAL": money(social.value if social else "50000")}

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

    # November 2026 uses fixed weekly contribution obligations (SHARE 20,000;
    # SOCIAL 5,000). December onward uses effective-dated Group Settings.
    # Opening balances through 31-Oct-2026 remain represented by the approved opening batch.
    contribution_start = date(2026, 11, 1)
    if as_at >= contribution_start and members:
        member_ids = [m.id for m in members]
        contribution_transactions = Transaction.query.filter(
            Transaction.member_id.in_(member_ids), Transaction.category.in_(["SHARE", "SOCIAL"]),
            Transaction.status == "Posted", Transaction.transaction_date >= date(2026, 11, 1),
            Transaction.transaction_date <= as_at).all()
        transactions_by_period = {}
        for tx in contribution_transactions:
            transactions_by_period.setdefault((tx.member_id, tx.transaction_date.strftime("%Y-%m"), tx.category), []).append(tx)
        allocations = (db.session.query(ContributionWeekAllocation)
            .join(Transaction, ContributionWeekAllocation.transaction_id == Transaction.id)
            .filter(ContributionWeekAllocation.member_id.in_(member_ids), Transaction.status == "Posted",
                    Transaction.transaction_date >= date(2026, 11, 1), Transaction.transaction_date <= as_at).all())
        allocated_tx_ids = {a.transaction_id for a in allocations}
        allocation_totals = {}
        for a in allocations:
            key=(a.member_id,a.period,a.category,a.week_no)
            allocation_totals[key]=allocation_totals.get(key,Decimal("0"))+money(a.amount)
        month_cursor = contribution_start
        last_month = date(as_at.year, as_at.month, 1)
        while month_cursor <= last_month:
            period = month_cursor.strftime("%Y-%m")
            month_end = date(month_cursor.year, month_cursor.month, monthrange(month_cursor.year, month_cursor.month)[1])
            week_due_dates = [date(month_cursor.year, month_cursor.month, min(day, month_end.day)) for day in (7, 14, 21, month_end.day)]
            minimums = contribution_minimums_for_period(month_cursor)
            for member in members:
                for category in ("SHARE", "SOCIAL"):
                    monthly_minimum = minimums[category]
                    if monthly_minimum <= 0:
                        continue
                    weekly_base = (monthly_minimum / Decimal("4")).quantize(CENT, rounding=ROUND_HALF_UP)
                    paid_by_week = {wk: allocation_totals.get((member.id,period,category,wk),Decimal("0")) for wk in range(1,5)}
                    # Legacy receipts without an explicit allocation are assigned to
                    # their calendar week. Prefetched data avoids per-member query loops.
                    for tx in transactions_by_period.get((member.id,period,category),[]):
                        if tx.id in allocated_tx_ids:
                            continue
                        week_no = min(4, ((tx.transaction_date.day - 1) // 7) + 1)
                        paid_by_week[week_no] += money(tx.amount)
                    for week_no in range(1, 5):
                        due_date = week_due_dates[week_no - 1]
                        if due_date >= as_at or (member.joined_on and due_date < member.joined_on):
                            continue
                        required = monthly_minimum - (weekly_base * Decimal("3")) if week_no == 4 else weekly_base
                        paid = min(required, paid_by_week[week_no])
                        outstanding = max(Decimal("0"), required - paid)
                        if outstanding <= 0:
                            continue
                        result.append({
                            "kind": category, "category": f"{category} contribution", "member": member,
                            "reference": period, "description": f"Week {week_no} · {period}",
                            "due_date": due_date, "amount_due": required, "amount_paid": paid,
                            "outstanding": outstanding, "days_overdue": (as_at - due_date).days,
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

def _net_posted_category(category, as_at, after_date=None, member_id=None):
    """Net a category: posted receipts count positively and reversals negatively."""
    q = Transaction.query.filter(Transaction.category == category,
        Transaction.transaction_date <= as_at,
        Transaction.status.in_(["Posted", "Reversal"]))
    if after_date:
        q = q.filter(Transaction.transaction_date > after_date)
    if member_id:
        q = q.filter(Transaction.member_id == member_id)
    total = Decimal("0")
    for txn in q.all():
        total += money(txn.amount) if txn.status == "Posted" else -money(txn.amount)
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
    # Opening loan principal is the unpaid principal at the snapshot date.
    # Without a snapshot, derive it from all recorded disbursements less principal paid.
    if snapshot:
        principal = opening.get("loan_principal", Decimal("0"))
    else:
        principal = Decimal("0")
    principal += _net_posted_category("LOAN_DISBURSEMENT", as_at, movement_start, member_id)
    principal -= _net_posted_category("LOAN_PRINCIPAL", as_at, movement_start, member_id)
    principal = max(principal, Decimal("0"))
    realised_profit = _net_posted_category("LOAN_INTEREST", as_at, None, member_id)
    balance = share + social - principal + realised_profit
    return {"share": share, "social": social, "outstanding_principal": principal,
            "realised_profit": realised_profit, "balance": balance}

def expected_mkoba(as_at):
    """M-Koba balance per the group net-fund formula, not wallet cashflow."""
    return mkoba_balance_components(as_at)["balance"]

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
    return paid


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
    @app.context_processor
    def inject():
        u=current_user()
        return {"user":u,"fmt":fmt,"today":date.today()}
    @app.route("/")
    def home():
        if not current_user(): return redirect(url_for("login"))
        u=current_user()
        mid=u.member_id if u.role=="Member" else None
        as_at=request.args.get("as_at")
        try: d=date.fromisoformat(as_at) if as_at else date.today()
        except ValueError: d=date.today()
        # Leaders see group figures plus an individually selectable member statement.
        selected_member_id = mid if mid else request.args.get("member_id", type=int)
        selected_member = Member.query.filter_by(id=selected_member_id).first() if selected_member_id else None
        member_options = Member.query.filter_by(active=True).order_by(Member.member_no).all() if u.role != "Member" else []
        t=totals(d,mid)
        loans=Loan.query.filter_by(member_id=mid).all() if mid else Loan.query.all()
        mkoba_components=mkoba_balance_components(d, mid)
        principal=mkoba_components["outstanding_principal"]
        interest=sum((loan_outstanding(l)[1] for l in loans),Decimal("0"))
        interest_realised=mkoba_components["realised_profit"]
        cashflow=mkoba_cashflow(d)
        cash=mkoba_components["balance"]
        members=Member.query.filter_by(active=True).count() if not mid else 1
        overdue_rows=overdue_obligations(d, mid)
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
            interest_realised=interest_realised,cash=cash,cashflow=cashflow,mkoba_components=mkoba_components,members=members,as_at=d,
            overdue_rows=overdue_rows,overdue_summary=overdue_summary,overdue_totals=overdue_totals,
            member_options=member_options,selected_member=selected_member,individual_weeks=individual_weeks,
            individual_totals=individual_totals,individual_principal=individual_principal,individual_interest=individual_interest,
            goal_member=goal_member,goal_year=goal_year,year_goal=year_goal,year_goal_target=year_goal_target,
            year_goal_actual=year_goal_actual,year_goal_remaining=year_goal_remaining,year_goal_percent=year_goal_percent)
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
                    allocation=(amount/Decimal(len(weeks))).quantize(CENT,rounding=ROUND_HALF_UP); distributed=Decimal("0")
                    for idx,wk in enumerate(weeks):
                        part=amount-distributed if idx==len(weeks)-1 else allocation; distributed+=part
                        db.session.add(ContributionWeekAllocation(transaction_id=tx.id,member_id=item["member"].id,period=period,category=category,week_no=wk,amount=part))
            db.session.commit()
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
            period=d.strftime("%Y-%m")
            cp=ContributionPeriod.query.filter_by(period=period).first()
            if not cp: cp=ContributionPeriod(period=period); db.session.add(cp); db.session.flush()
            ref="CON-"+secrets.token_hex(7).upper()
            member_id=int(request.form["member_id"])
            if not Member.query.filter_by(id=member_id,active=True).first(): raise ValueError("Select an active member.")
            weeks=sorted({int(x) for x in request.form.getlist("weeks") if x in {"1","2","3","4"}})
            if cat in ["SHARE","SOCIAL"] and not weeks: raise ValueError("Select at least one of the four contribution weeks.")
            if cat in ["SHARE","SOCIAL"] and len(weeks)>4: raise ValueError("Select between one and four weeks.")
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
            db.session.commit(); flash("Contribution posted and allocated to the selected week(s).","success"); return redirect(url_for("contributions"))
        q=Transaction.query.filter(Transaction.category.in_(["SHARE","SOCIAL","PENALTY"])).order_by(Transaction.transaction_date.desc())
        if current_user().role=="Member": q=q.filter_by(member_id=current_user().member_id)
        return render_template("contributions.html",members=Member.query.filter_by(active=True).all(),rows=q.limit(200).all())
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
        ls=Loan.query.order_by(Loan.disbursement_date.desc()).all()
        if current_user().role=="Member": ls=[x for x in ls if x.member_id==current_user().member_id]
        return render_template("loans.html",members=Member.query.filter_by(active=True).all(),loans=ls)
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
            apply_repayment(loan,request.form["amount"],d,ref,current_user().id)
            p_out,i_out=loan_outstanding(loan)
            loan.status="Closed" if p_out+i_out==0 else "Active"
            db.session.commit(); flash("Repayment allocated to earliest outstanding instalment: interest first, then principal.","success")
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
        return render_template("cash_movements.html",rows=CashMovement.query.order_by(CashMovement.movement_date.desc()).all(),
            ledger=mkoba_cash_ledger(as_at),cashflow=mkoba_cashflow(as_at))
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
        q=Transaction.query.filter(Transaction.status=="Posted",Transaction.category.in_(["SHARE","SOCIAL","PENALTY"]))
        if start: q=q.filter(Transaction.transaction_date>=start)
        if end: q=q.filter(Transaction.transaction_date<=end)
        if member_id: q=q.filter(Transaction.member_id==member_id)
        return q.order_by(Transaction.transaction_date,Transaction.id).all()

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
        detail.append(["Date","Member No","Member Name","Category","Amount (TZS)","Reference","Description"])
        for x in rows: detail.append([x.transaction_date.isoformat(),x.member.member_no if x.member else "",x.member.full_name if x.member else "",x.category,float(x.amount),x.reference,x.description or ""])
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
            username=request.form["username"].strip()
            role=request.form.get("role", "")
            password=request.form.get("password", "")
            if User.query.filter_by(username=username).first(): flash("Username already exists.","danger")
            elif role not in ROLES or not username or not request.form.get("full_name", "").strip() or not password:
                flash("Complete all required user details and select a valid role.","danger")
            elif role=="Member" and not request.form.get("member_id",type=int):
                flash("A Member login must be linked to a registered member.","danger")
            else:
                u=User(username=username,full_name=request.form["full_name"].strip(),role=role,
                    member_id=request.form.get("member_id",type=int) or None)
                u.set_password(password); db.session.add(u)
                db.session.commit(); flash("User created.","success")
            return redirect(url_for("users"))
        return render_template("users.html",users=User.query.all(),members=Member.query.all(),roles=ROLES)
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
                for wk in range(1,5):
                    allocations=(db.session.query(ContributionWeekAllocation)
                        .join(Transaction,ContributionWeekAllocation.transaction_id==Transaction.id)
                        .filter(ContributionWeekAllocation.member_id==m.id,ContributionWeekAllocation.period==period,
                            ContributionWeekAllocation.category==cat,ContributionWeekAllocation.week_no==wk,
                            Transaction.status=="Posted").all())
                    paid=sum((money(x.amount) for x in allocations),Decimal("0"))
                    # Legacy receipts without explicit week allocation are assigned to the
                    # calendar week in which they were posted, avoiding a blank historical view.
                    month_start=date.fromisoformat(period+"-01"); month_end=date(month_start.year,month_start.month,monthrange(month_start.year,month_start.month)[1])
                    legacy=Transaction.query.filter_by(member_id=m.id,category=cat,status="Posted").filter(Transaction.transaction_date>=month_start,Transaction.transaction_date<=month_end).all()
                    for tx in legacy:
                        has_alloc=ContributionWeekAllocation.query.filter_by(transaction_id=tx.id).first()
                        tx_week=min(4,((tx.transaction_date.day-1)//7)+1)
                        if not has_alloc and tx_week==wk: paid+=money(tx.amount)
                    weekly_base=(minimums[cat]/Decimal("4")).quantize(CENT)
                    due=(minimums[cat]-(weekly_base*Decimal("3")) if wk==4 else weekly_base) if contribution_active else Decimal("0")
                    due_day=[7,14,21,month_end.day][wk-1]
                    due_date=date(month_start.year,month_start.month,min(due_day,month_end.day))
                    if m.joined_on and due_date < m.joined_on:
                        due=Decimal("0"); paid=Decimal("0")
                    outstanding=max(Decimal("0"),due-paid)
                    week_rows.append({"week":wk,"paid":paid,"due":due,"outstanding":outstanding,
                        "due_date":due_date,"overdue":contribution_enforced and date.today()>due_date and outstanding>0})
                total_paid=sum((x["paid"] for x in week_rows),Decimal("0")); outstanding=sum((x["outstanding"] for x in week_rows),Decimal("0"))
                data.append({"member":m,"category":cat,"weeks":week_rows,"required":minimums[cat],"paid":total_paid,"outstanding":outstanding})
                month_end=date(month_start.year,month_start.month,monthrange(month_start.year,month_start.month)[1])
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
                db.session.add(msg); db.session.flush()
                db.session.commit(); flash("Message sent successfully.","success")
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
        vals.setdefault("minimum_contribution","100000"); vals.setdefault("minimum_share","50000"); vals.setdefault("minimum_social","50000"); vals.setdefault("share_pct","50"); vals.setdefault("social_pct","50")
        vals.setdefault("penalty_method","percentage"); vals.setdefault("penalty_rate","30"); vals.setdefault("penalty_fixed","0")
        vals.setdefault("grace_days","0"); vals.setdefault("deadline_day","30")
        vals.setdefault("minimum_effective_month",add_months(date.today().replace(day=1),1).strftime("%Y-%m"))
        return render_template("settings.html",vals=vals)
    @app.route("/transactions/<int:tid>/reverse",methods=["POST"])
    @roles_required("Administrator","Chairman")
    def reverse_transaction(tid):
        tx=db.get_or_404(Transaction,tid)
        reason=request.form.get("reason","").strip()
        if not reason: flash("A reversal reason is mandatory.","danger"); return redirect(request.referrer or url_for("reports"))
        if tx.status!="Posted": flash("Only posted transactions can be reversed.","warning")
        else:
            tx.status="Reversed"
            rev=Transaction(reference="REV-"+secrets.token_hex(6).upper(),member_id=tx.member_id,loan_id=tx.loan_id,
                period_id=tx.period_id,txn_type="Reversal",category=tx.category,amount=tx.amount,
                transaction_date=date.today(),description="Reversal of "+tx.reference,created_by=current_user().id,status="Reversal")
            db.session.add(rev)
            db.session.commit(); flash("Transaction reversed and original transaction retained with reversal status.","success")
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
    return app
# Expose the Flask instance for both `gunicorn app:app` and `gunicorn wsgi:app`.
app = create_app()
def excel_send(wb, filename):
    b=io.BytesIO(); wb.save(b); b.seek(0)
    return send_file(b,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name=filename)
