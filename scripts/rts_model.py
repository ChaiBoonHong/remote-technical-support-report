"""Validate a session file against its ledger and turn it into the report's view model."""
from __future__ import annotations

import datetime as dt
from decimal import Decimal

import rts_ledger as L

STATUS_LABELS = {
    "solved": "Solved",
    "partially_solved": "Partially solved",
    "pending": "Pending follow-up",
    "escalated": "Escalated",
}
_STATUS_ALIASES = {
    "solved": "solved", "yes": "solved",
    "partially solved": "partially_solved", "partial": "partially_solved", "partly solved": "partially_solved",
    "pending": "pending", "pending follow up": "pending", "follow up": "pending", "no": "pending",
    "escalated": "escalated", "escalate": "escalated",
}


def norm_status(value) -> str | None:
    key = " ".join(str(value or "").strip().lower().replace("-", " ").replace("_", " ").split())
    return _STATUS_ALIASES.get(key)


TECHNICAL_COMPANY = "Nocoly Sdn. Bhd."  # the Technical party is always Nocoly Sdn. Bhd.

MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September",
          "October", "November", "December")


def long_date(d: dt.date) -> str:
    """dd MMMM yyyy, e.g. 04 December 2026 - the one date format used in the report."""
    return f"{d.day:02d} {MONTHS[d.month - 1]} {d.year}"


def _text(value) -> str:
    return " ".join(str(value or "").split()) if not isinstance(value, list) else ""


def _paragraphs(value) -> list[str]:
    """Free text -> paragraphs. A list is taken as paragraphs; newlines split paragraphs."""
    if isinstance(value, list):
        items = value
    else:
        items = str(value or "").replace("\r\n", "\n").split("\n")
    return [" ".join(str(i).split()) for i in items if str(i).strip()]


def _plural(n: int, word: str, plural: str | None = None) -> str:
    return f"{n} {word if n == 1 else (plural or word + 's')}"


def _percentages(values: list[Decimal], total: Decimal) -> list[int]:
    """Whole percentages of total that add up to 100 (largest remainder)."""
    raw = [v / total * 100 for v in values]
    floors = [int(r) for r in raw]
    order = sorted(range(len(raw)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:100 - sum(floors)]:
        floors[i] += 1
    return floors


def _usage(bal: dict) -> dict | None:
    """Segments of the usage bar: used before, this session, remaining (or the overrun)."""
    purchased, used, current, remaining = bal["purchased"], bal["used"], bal["current"], bal["remaining"]
    if purchased <= 0:
        return None
    if remaining >= 0:
        pct = _percentages([used, current, remaining], purchased)
        return {"total": purchased, "overrun": None, "segments": [
            ("used", used, f"Used before this session {L.fmt(used)} ({pct[0]}%)"),
            ("current", current, f"This session {L.fmt(current)} ({pct[1]}%)"),
            ("remaining", remaining, f"Remaining {L.fmt(remaining)} ({pct[2]}%)")]}
    return {"total": used + current, "overrun": L.fmt(-remaining), "segments": [
        ("used", used, f"Used before this session {L.fmt(used)}"),
        ("current", current, f"This session {L.fmt(current)}"),
        ("remaining", Decimal("0"), f"Exceeded by {L.fmt(-remaining)}")]}


def _statement(ledger: dict, report_no: str, date: dt.date, current: Decimal, hours: Decimal,
               max_rows: int = 8) -> list[dict]:
    """Every purchase and report on the contract up to this one, with the running balance.
    The last balance always equals Remaining; older rows fold into a brought-forward line."""
    seq = L.seq_of(report_no)
    purchases = sorted((p for p in ledger["purchases"] if p["date"] <= date.isoformat()), key=lambda p: p["date"])
    earlier = sorted((s for s in ledger["sessions"] if L.seq_of(s["report_no"]) < seq),
                     key=lambda s: L.seq_of(s["report_no"]))
    rows: list[dict] = []
    state = {"balance": Decimal("0"), "next": 0}

    def add(day, entry, change, mark=False):
        state["balance"] += change
        rows.append({"date": day, "entry": entry, "change": ("+" if change > 0 else "") + L.fmt(change),
                     "balance": L.fmt(state["balance"]), "current": mark})

    def purchases_until(day_iso):
        while state["next"] < len(purchases) and purchases[state["next"]]["date"] <= day_iso:
            p = purchases[state["next"]]
            add(long_date(dt.date.fromisoformat(p["date"])),
                "Purchase" + (f" · {p['reference']}" if p.get("reference") else ""), Decimal(p["man_days"]))
            state["next"] += 1

    purchases_until(earlier[0]["date"] if earlier else date.isoformat())
    opening = Decimal(ledger.get("opening_used_man_days", "0"))
    if opening > 0:
        add("", "Used before this record", -opening)
    for s in earlier:
        purchases_until(s["date"])
        add(long_date(dt.date.fromisoformat(s["date"])), f"{s['report_no']} · {s['hours']} h",
            -Decimal(s["man_days"]))
    purchases_until(date.isoformat())
    add(long_date(date), f"{report_no} · {hours:.2f} h · this report", -current, mark=True)

    if len(rows) > max_rows:
        cut = len(rows) - (max_rows - 1)
        rows = [{"date": "", "entry": "Balance brought forward", "change": "",
                 "balance": rows[cut - 1]["balance"], "current": False}] + rows[cut:]
    return rows


def build_model(session: dict, ledger: dict, settings: dict, *, allow_duplicate: bool = False) -> dict:
    """Return {"model", "record", "errors", "warnings", ...}. Model is None when there are errors."""
    errors: list[str] = []
    warnings: list[str] = []

    code = str(session.get("code") or "").strip().upper()
    if code != ledger["code"]:
        errors.append(f"code is {code or 'missing'}; this ledger is {ledger['code']}.")
    report_no = (session.get("report_no") or "").strip() or L.next_report_no(ledger)
    try:
        if L.REPORT_RE.match(report_no)["code"] != ledger["code"]:
            errors.append(f"report_no {report_no} does not belong to ledger {ledger['code']}.")
    except TypeError:
        errors.append(f"report_no {report_no!r} must look like RTS-{ledger['code']}-001.")
    if any(v["report_no"] == report_no for v in ledger.get("voided", [])):
        errors.append(f"{report_no} was voided; leave report_no empty to take a new number.")

    s = session.get("session") or {}
    date = minutes = None
    start = end = ""
    try:
        date = L.check_date(s.get("date"), "session.date")
    except L.LedgerError as e:
        errors.append(str(e))
    try:
        minutes = L.session_minutes(s.get("start"), s.get("end"), s.get("break_minutes", 0))
        start, end = L.norm_time(s.get("start"), "start"), L.norm_time(s.get("end"), "end")
    except (L.LedgerError, ValueError, TypeError) as e:
        errors.append(str(e))

    hpmd = ledger.get("hours_per_man_day", settings.get("hours_per_man_day", 8))
    current = L.man_days_of(minutes, hpmd) if minutes else Decimal("0")
    hours = L.hours_of(minutes) if minutes else Decimal("0")

    # ---- persons and enquiries: Question 1 / Answer 1, Question 2 / Answer 2 ... per person -------
    persons_in = session.get("persons") or []
    if not persons_in:
        errors.append("persons: at least one person with at least one enquiry is required.")
    persons, follow_ups, counts, n = [], [], {k: 0 for k in STATUS_LABELS}, 0
    for pi, p in enumerate(persons_in, 1):
        name = _text(p.get("name"))
        if not name:
            errors.append(f"Person {pi}: name is required.")
        who = f"Person {pi}" + (f" ({name})" if name else "")
        meta = ", ".join(x for x in (_text(p.get("role")), _text(p.get("company"))) if x)
        items = []
        solved_here = open_here = 0
        enquiries = p.get("enquiries") or []
        if not enquiries:
            errors.append(f"{who}: add at least one enquiry.")
        for qn, q in enumerate(enquiries, 1):
            n += 1
            ref = f"{who} Question {qn}"
            question, answer = _paragraphs(q.get("question")), _paragraphs(q.get("answer"))
            status = norm_status(q.get("status"))
            if not question:
                errors.append(f"{ref}: question is empty.")
            if not answer:
                errors.append(f"{ref}: answer / solution is empty.")
            if not status:
                errors.append(f"{ref}: status {q.get('status')!r} must be one of: solved, partially_solved, "
                              "pending, escalated.")
            else:
                counts[status] += 1
                if status == "solved":
                    solved_here += 1
                else:
                    open_here += 1
            ticket = _text(q.get("ticket"))
            if status == "escalated" and not ticket:
                warnings.append(f"{ref} is Escalated without a ticket number.")
            if status and status != "solved":
                fu = q.get("follow_up") or {}
                action, owner = _text(fu.get("action")), _text(fu.get("owner"))
                due = None
                if fu.get("due"):
                    try:
                        due = long_date(L.check_date(fu["due"], f"{ref} follow_up.due"))
                    except L.LedgerError as e:
                        errors.append(str(e))
                if not action or not owner:
                    errors.append(f"{ref} is {STATUS_LABELS[status]}: follow_up needs an action and an owner "
                                  "(due date optional).")
                follow_ups.append({"person": pi, "q": qn, "action": action, "owner": owner, "due": due or "TBC"})
            if ticket and not ticket.lower().startswith("ticket"):
                ticket = f"Ticket {ticket}"
            items.append({"n": qn, "question": question, "answer": answer,
                          "status": STATUS_LABELS.get(status, "?"), "ticket": ticket or None})
        persons.append({"index": pi, "name": name, "meta": meta, "items": items,
                        "solved": solved_here, "open": open_here})

    if date and minutes:
        dup = L.find_duplicate(ledger, report_no, date.isoformat(), start, end)
        if dup and not allow_duplicate:
            errors.append(f"{dup} already records {date.isoformat()} {start}-{end}. "
                          f"Rebuild {dup} instead, or pass --allow-duplicate if this is a separate session.")

    if errors:
        return {"model": None, "record": None, "errors": errors, "warnings": warnings}

    bal = L.balance(ledger, report_no, date, current, settings.get("low_balance_ratio", 0.2))
    warnings = bal["warnings"] + warnings
    brk = int(s.get("break_minutes") or 0)

    # ---- signers --------------------------------------------------------------------------------
    sg = session.get("signers") or {}

    def signer(key, fallback):
        v = (sg.get(key) if key in sg else fallback) or {}
        return _text(v.get("name")), _text(v.get("designation"))

    p_name, p_des = signer("partner", ledger.get("signers", {}).get("partner"))
    t_name, t_des = signer("technical", settings.get("technical_signer"))
    e_name, e_des = signer("end_user", ledger.get("signers", {}).get("end_user"))
    technical_company = TECHNICAL_COMPANY
    signers = [
        {"role": "Partner", "company": ledger["partner"]["company"], "name": p_name, "designation": p_des},
        {"role": "Technical", "company": technical_company, "name": t_name, "designation": t_des},
        {"role": "End-User", "company": ledger["end_user"]["company"], "name": e_name, "designation": e_des},
    ]

    # ---- cover: one title, the end-user as subtitle, facts at the foot (empty facts are left out) -
    time_text = f"{start}–{end} ({hours:.2f} h" + (f", {brk} min break)" if brk else ")")
    meta = [("Report No.", report_no), ("Session Date", long_date(date)), ("Session Time", time_text)]
    if _text(s.get("channel")):
        meta.append(("Remote Channel", _text(s.get("channel"))))
    meta.append(("Partner", ledger["partner"]["company"]))
    if bal["references"]:
        meta.append(("Contract / PO Ref.", ", ".join(bal["references"])))
    meta.append(("Prepared by", f"{t_name}, {technical_company}" if t_name else technical_company))

    attendees = s.get("attendees") or []
    attendees = [attendees] if isinstance(attendees, str) else attendees
    attendees = ", ".join(_text(a) for a in attendees if str(a).strip())

    nb = " "  # keep numbers with their units on one line
    caption = (f"Remaining = Purchased − Used − Current Session · Used = man-days before this "
               f"session · Current Session = {hours:.2f}{nb}h ÷ {hpmd}{nb}h")  # break shown on the cover
    if bal["remaining"] < 0:
        caption += f" · Purchased man-days exceeded by {L.fmt(-bal['remaining'])}"

    stats = [_plural(len(persons), "person"), _plural(n, "enquiry", "enquiries")]
    stats += [f"{counts[k]} {STATUS_LABELS[k].lower()}" for k in STATUS_LABELS if counts[k]]

    # ---- page 2: session outcome figures (counts come from the enquiries above) -----------------
    open_kinds = [f"{counts[k]} {STATUS_LABELS[k].lower()}" for k in ("partially_solved", "pending", "escalated")
                  if counts[k]]
    outcomes = [("Persons", str(len(persons))), ("Enquiries", str(n)), ("Solved", str(counts["solved"])),
                ("Follow-ups", str(len(follow_ups)))]
    outcome_caption = ("Follow-ups: " + " · ".join(open_kinds) + ". Details in the Session Record."
                       if open_kinds else "All enquiries were solved in the session.")

    model = {
        "report_no": report_no,
        "title": "Remote Technical Support Report",
        "cover": {
            "title_lines": ["Remote Technical", "Support Report"],
            "subtitle": ledger["end_user"]["company"],
            "meta": meta,
        },
        "figures": [
            ("Purchased Man-day", L.fmt(bal["purchased"])),
            ("Used Man-day", L.fmt(bal["used"])),
            ("Current Session Man-day", L.fmt(current)),
            ("Remaining Man-day", L.fmt(bal["remaining"])),
        ],
        "caption": caption,
        "usage": _usage(bal),
        # Page 2 has to fit on one page: a full and a compact form of its two tables.
        "statement": _statement(ledger, report_no, date, current, hours, max_rows=6),
        "statement_compact": _statement(ledger, report_no, date, current, hours, max_rows=4),
        "outcomes": outcomes,
        "outcome_caption": outcome_caption,
        "by_person": [{"label": f"Person {p['index']} · {p['name']}", "meta": p["meta"],
                       "enquiries": str(len(p["items"])), "solved": str(p["solved"]), "open": str(p["open"])}
                      for p in persons] if len(persons) <= 5 else [],
        "summary": _paragraphs(s.get("summary")),
        "attendees": attendees,
        "stats": " · ".join(stats),
        "persons": persons,
        "follow_ups": follow_ups,
        "next_steps": _paragraphs(session.get("next_steps")),
        "signers": signers,
        "confidential": "PRIVATE AND CONFIDENTIAL",
        "footer": f"{report_no} · Remote Technical Support Report",
        "file_stem": f"{report_no}_{date.isoformat()}",
    }
    record = {
        "report_no": report_no,
        "date": date.isoformat(),
        "start": start,
        "end": end,
        "break_minutes": brk,
        "hours": f"{hours:.2f}",
        "man_days": f"{current:.2f}",
        "persons": len(persons),
        "enquiries": n,
        "open_items": len(follow_ups),
    }
    return {"model": model, "record": record, "errors": [], "warnings": warnings, "balance": bal,
            "signers": {"partner": (p_name, p_des), "technical": (t_name, t_des), "end_user": (e_name, e_des)}}
