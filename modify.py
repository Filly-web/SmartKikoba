from pathlib import Path
p=Path('/mnt/data/kikoba325/app.py')
s=p.read_text()
s=s.replace('''    # Contributions: SHARE and SOCIAL obligations commence in December 2026.
    # November 2026 is a transition month with no contribution overdue obligations;
    # loan instalment arrears continue to be calculated normally above.
    # Opening balances through 31-Oct-2026 remain represented by the approved opening batch.
    contribution_start = date(2026, 12, 1)
''','''    # November 2026 uses fixed weekly contribution obligations (SHARE 20,000;
    # SOCIAL 5,000). December onward uses effective-dated Group Settings.
    # Opening balances through 31-Oct-2026 remain represented by the approved opening batch.
    contribution_start = date(2026, 11, 1)
''')
# add helper before create_app
marker='def create_app():\n'
helper='''def contribution_weekly_paid(member, period, category, week_no):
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

def dispatch_contribution_reminders(as_at=None):
    """Create idempotent in-app reminders one day before and every day after weekly due dates."""
    as_at = as_at or date.today()
    if as_at < date(2026, 11, 1):
        return 0
    members = Member.query.filter_by(active=True).order_by(Member.member_no).all()
    leaders = User.query.filter(User.active.is_(True), User.role.in_(["Administrator", "Chairman", "Secretary", "Treasurer"])).all()
    created = 0
    month_start = date(as_at.year, as_at.month, 1)
    month_end = date(as_at.year, as_at.month, monthrange(as_at.year, as_at.month)[1])
    period = month_start.strftime("%Y-%m")
    minimums = contribution_minimums_for_period(month_start)
    due_dates = [date(as_at.year, as_at.month, min(day, month_end.day)) for day in (7, 14, 21, month_end.day)]
    for member in members:
        member_users = User.query.filter_by(member_id=member.id, active=True).all()
        recipients = {u.id: u for u in leaders + member_users}
        for category in ("SHARE", "SOCIAL"):
            monthly = money(minimums[category])
            weekly = (monthly / Decimal("4")).quantize(CENT, rounding=ROUND_HALF_UP)
            for week_no, due_date in enumerate(due_dates, 1):
                if member.joined_on and due_date < member.joined_on:
                    continue
                # Only issue the advance reminder exactly one day before; then repeat daily
                # after the deadline until the outstanding amount is cleared.
                if not (as_at == due_date - timedelta(days=1) or as_at > due_date):
                    continue
                required = monthly - weekly * Decimal("3") if week_no == 4 else weekly
                paid = contribution_weekly_paid(member, period, category, week_no)
                outstanding = max(Decimal("0"), required - paid)
                if outstanding <= 0:
                    continue
                advance = as_at < due_date
                title = "Contribution due tomorrow" if advance else "Overdue contribution reminder"
                body = (f"{member.full_name} · {category} · Week {week_no} · due {due_date:%d %b %Y} · "
                        f"outstanding TZS {fmt(outstanding)} · reminder {as_at:%Y-%m-%d}.")
                target = url_for("contribution_weekly_status", period=period)
                for recipient in recipients.values():
                    exists = InAppNotification.query.filter_by(recipient_user_id=recipient.id, title=title, body=body).first()
                    if not exists:
                        db.session.add(InAppNotification(recipient_user_id=recipient.id, title=title, body=body, target_url=target))
                        created += 1
    if created:
        db.session.commit()
    return created

'''
s=s.replace(marker,helper+marker)
# replace dashboard home function section specific
old='''        mid=u.member_id if u.role=="Member" else None
        as_at=request.args.get("as_at")
        try: d=date.fromisoformat(as_at) if as_at else date.today()
        except ValueError: d=date.today()
        t=totals(d,mid)
'''
new='''        mid=u.member_id if u.role=="Member" else None
        as_at=request.args.get("as_at")
        try: d=date.fromisoformat(as_at) if as_at else date.today()
        except ValueError: d=date.today()
        # Leaders see group figures plus an individually selectable member statement.
        selected_member_id = mid if mid else request.args.get("member_id", type=int)
        selected_member = Member.query.filter_by(id=selected_member_id).first() if selected_member_id else None
        member_options = Member.query.filter_by(active=True).order_by(Member.member_no).all() if u.role != "Member" else []
        t=totals(d,mid)
'''
s=s.replace(old,new)
old2='''        overdue_rows=overdue_obligations(d, mid)
        overdue_summary=overdue_member_summary(overdue_rows)
'''
new2='''        dispatch_contribution_reminders(d)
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
'''
s=s.replace(old2,new2)
s=s.replace('''            overdue_rows=overdue_rows,overdue_summary=overdue_summary,overdue_totals=overdue_totals)
''','''            overdue_rows=overdue_rows,overdue_summary=overdue_summary,overdue_totals=overdue_totals,
            member_options=member_options,selected_member=selected_member,individual_weeks=individual_weeks,
            individual_totals=individual_totals,individual_principal=individual_principal,individual_interest=individual_interest)
''',1)
# weekly status flags and explanatory text
s=s.replace('''        contribution_start=date(2026,12,1)
        november_transition = month_start == date(2026,11,1)
        contribution_active = november_transition or month_start >= contribution_start
        contribution_enforced = month_start >= contribution_start
''','''        contribution_start=date(2026,11,1)
        november_transition = month_start == date(2026,11,1)
        contribution_active = month_start >= contribution_start
        contribution_enforced = month_start >= contribution_start
''')
s=s.replace('''        # November displays the agreed reference targets and actual payments, but
        # does not create SHARE/SOCIAL arrears or overdue notifications.
''','''        # November fixed weekly targets are enforceable: SHARE 20,000 and SOCIAL 5,000.
''')
# Add dispatch to overdues route
s=s.replace('''        rows=overdue_obligations(as_at,mid)
''','''        dispatch_contribution_reminders(as_at)
        rows=overdue_obligations(as_at,mid)
''',1)
# Add CLI command near init-db
s=s.replace('''    @app.cli.command("init-db")
''','''    @app.cli.command("send-contribution-reminders")
    def send_contribution_reminders_command():
        """Daily scheduled task: create advance and overdue contribution notifications."""
        count = dispatch_contribution_reminders(date.today())
        print(f"Created {count} contribution reminder notifications.")

    @app.cli.command("init-db")
''')
p.write_text(s)
