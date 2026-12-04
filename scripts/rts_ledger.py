"""Reports root, settings and the per-contract man-day ledger.

Money-like arithmetic: every man-day figure is a Decimal rounded half-up to 2 places and stored
as a string, so the figures printed on a signed report add up exactly in the next one.
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

TWO = Decimal("0.01")
ZERO = Decimal("0")
CODE_RE = re.compile(r"^[A-Z0-9][A-Z0-9-]{1,19}$")
REPORT_RE = re.compile(r"^RTS-(?P<code>[A-Z0-9-]+)-(?P<seq>\d{3,})$")

DEFAULT_SETTINGS = {
    "technical_signer": {"name": "", "designation": ""},
    "hours_per_man_day": 8,
    "low_balance_ratio": 0.2,
}


class LedgerError(Exception):
    pass


def q2(value) -> Decimal:
    return Decimal(str(value)).quantize(TWO, rounding=ROUND_HALF_UP)


def fmt(value: Decimal) -> str:
    """2-decimal figure with a true minus sign for negatives."""
    text = f"{q2(value):.2f}"
    return "−" + text[1:] if text.startswith("-") else text


# ---- files ----------------------------------------------------------------------------------------
def reports_root(cli_root: str | None = None) -> Path:
    if cli_root:
        return Path(cli_root).expanduser()
    env = os.environ.get("RTS_REPORTS_ROOT")
    if env:
        return Path(env).expanduser()
    onedrive = os.environ.get("OneDriveCommercial")
    if onedrive and Path(onedrive).is_dir():
        return Path(onedrive) / "Remote Support Reports"
    return Path.home() / "Documents" / "Remote Support Reports"


def read_json(path: Path) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def write_json(path: Path, data: dict) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def load_settings(root: Path) -> dict:
    data = json.loads(json.dumps(DEFAULT_SETTINGS))
    path = root / "settings.json"
    if path.exists():
        data.update(read_json(path))
    return data


def save_settings(root: Path, data: dict) -> None:
    write_json(root / "settings.json", data)


def ledger_path(root: Path, code: str) -> Path:
    return root / code / "ledger.json"


def list_codes(root: Path) -> list[str]:
    return sorted(p.parent.name for p in root.glob("*/ledger.json"))


def load_ledger(root: Path, code: str) -> dict:
    path = ledger_path(root, code)
    if not path.exists():
        raise LedgerError(f"No ledger for {code} at {path}. Create it first with: rts.py init --code {code} ...")
    return read_json(path)


def save_ledger(root: Path, ledger: dict) -> None:
    write_json(ledger_path(root, ledger["code"]), ledger)


# ---- ledger ---------------------------------------------------------------------------------------
def check_code(code: str) -> str:
    code = (code or "").strip().upper()
    if not CODE_RE.match(code):
        raise LedgerError("Customer code must be 2-20 characters of A-Z, 0-9 or hyphen, e.g. ACME.")
    return code


def check_date(text: str, field: str = "date") -> dt.date:
    try:
        return dt.date.fromisoformat(str(text).strip())
    except ValueError:
        raise LedgerError(f"{field} must be YYYY-MM-DD, got {text!r}.") from None


def new_ledger(code, end_user, partner, purchased, reference, purchase_date, opening_used=0,
               hours_per_man_day=8) -> dict:
    code = check_code(code)
    if not end_user or not partner:
        raise LedgerError("End-user company and partner company are both required.")
    if q2(purchased) <= 0:
        raise LedgerError("Purchased man-days must be more than 0.")
    return {
        "schema": 1,
        "code": code,
        "end_user": {"company": end_user.strip()},
        "partner": {"company": partner.strip()},
        "hours_per_man_day": hours_per_man_day,
        "opening_used_man_days": str(q2(opening_used)),
        "purchases": [{
            "date": check_date(purchase_date, "purchase date").isoformat(),
            "reference": (reference or "").strip(),
            "man_days": str(q2(purchased)),
        }],
        "signers": {"partner": {"name": "", "designation": ""}, "end_user": {"name": "", "designation": ""}},
        "sessions": [],
        "voided": [],
    }


def add_purchase(ledger: dict, man_days, reference: str, date: str) -> None:
    if q2(man_days) <= 0:
        raise LedgerError("Top-up man-days must be more than 0.")
    ledger["purchases"].append({
        "date": check_date(date, "purchase date").isoformat(),
        "reference": (reference or "").strip(),
        "man_days": str(q2(man_days)),
    })
    ledger["purchases"].sort(key=lambda p: p["date"])


def seq_of(report_no: str) -> int:
    m = REPORT_RE.match(report_no or "")
    if not m:
        raise LedgerError(f"Report number {report_no!r} must look like RTS-<CODE>-001.")
    return int(m["seq"])


def next_report_no(ledger: dict) -> str:
    seqs = [seq_of(s["report_no"]) for s in ledger["sessions"] + ledger.get("voided", [])]
    return f"RTS-{ledger['code']}-{max(seqs, default=0) + 1:03d}"


def parse_time(text: str, field: str) -> int:
    m = re.fullmatch(r"(\d{1,2}):(\d{2})", str(text or "").strip())
    if not m or int(m[1]) > 23 or int(m[2]) > 59:
        raise LedgerError(f"{field} must be 24-hour HH:MM, got {text!r}.")
    return int(m[1]) * 60 + int(m[2])


def norm_time(text: str, field: str) -> str:
    m = parse_time(text, field)
    return f"{m // 60:02d}:{m % 60:02d}"


def session_minutes(start: str, end: str, break_minutes=0) -> int:
    s, e = parse_time(start, "start"), parse_time(end, "end")
    if e <= s:
        raise LedgerError("End time must be later than start time on the same day.")
    b = int(break_minutes or 0)
    if b < 0 or b >= e - s:
        raise LedgerError("break_minutes must be 0 or more and shorter than the session.")
    return e - s - b


def hours_of(minutes: int) -> Decimal:
    return q2(Decimal(minutes) / Decimal(60))


def man_days_of(minutes: int, hours_per_man_day) -> Decimal:
    return q2(Decimal(minutes) / (Decimal(60) * Decimal(str(hours_per_man_day))))


def balance(ledger: dict, report_no: str, session_date: dt.date, current: Decimal, low_ratio) -> dict:
    """Purchased (up to the session date), Used (before this report), Current, Remaining + warnings."""
    seq = seq_of(report_no)
    purchases = [p for p in ledger["purchases"] if p["date"] <= session_date.isoformat()]
    purchased = sum((Decimal(p["man_days"]) for p in purchases), ZERO)
    used = Decimal(ledger.get("opening_used_man_days", "0")) + sum(
        (Decimal(s["man_days"]) for s in ledger["sessions"] if seq_of(s["report_no"]) < seq), ZERO)
    remaining = purchased - used - current
    warnings = []
    if purchased == 0:
        warnings.append(f"NO PURCHASE on or before {session_date.isoformat()}: record it with rts.py topup.")
    if remaining < 0:
        warnings.append(f"OVERRUN: this session takes the balance to {fmt(remaining)} man-day. "
                        "The report states it; agree the overrun or a top-up before sending.")
    elif purchased > 0 and remaining <= Decimal(str(low_ratio)) * purchased:
        warnings.append(f"LOW BALANCE: {fmt(remaining)} of {fmt(purchased)} man-days left "
                        f"(at or below {int(Decimal(str(low_ratio)) * 100)}%). Suggest a top-up to the partner.")
    previous = next((s for s in ledger["sessions"] if s["report_no"] == report_no), None)
    later = [s["report_no"] for s in ledger["sessions"] if seq_of(s["report_no"]) > seq]
    if later and previous and Decimal(previous["man_days"]) != current:
        warnings.append(f"LATER REPORTS {', '.join(later)} were issued with this session at "
                        f"{previous['man_days']} man-day; their Used figures are now out of date.")
    return {
        "purchased": purchased,
        "used": used,
        "current": current,
        "remaining": remaining,
        "references": [p["reference"] for p in purchases if p.get("reference")],
        "warnings": warnings,
    }


def find_duplicate(ledger: dict, report_no: str, date: str, start: str, end: str) -> str | None:
    for s in ledger["sessions"]:
        if s["report_no"] != report_no and (s["date"], s["start"], s["end"]) == (date, start, end):
            return s["report_no"]
    return None


def upsert_session(ledger: dict, record: dict) -> None:
    ledger["sessions"] = [s for s in ledger["sessions"] if s["report_no"] != record["report_no"]]
    ledger["sessions"].append(record)
    ledger["sessions"].sort(key=lambda s: seq_of(s["report_no"]))


def void_session(ledger: dict, report_no: str, reason: str) -> dict:
    hit = next((s for s in ledger["sessions"] if s["report_no"] == report_no), None)
    if not hit:
        raise LedgerError(f"{report_no} is not an active session in ledger {ledger['code']}.")
    ledger["sessions"].remove(hit)
    hit = dict(hit, voided_on=dt.date.today().isoformat(), void_reason=reason)
    ledger.setdefault("voided", []).append(hit)
    return hit


def totals(ledger: dict) -> dict:
    purchased = sum((Decimal(p["man_days"]) for p in ledger["purchases"]), ZERO)
    used = Decimal(ledger.get("opening_used_man_days", "0")) + sum(
        (Decimal(s["man_days"]) for s in ledger["sessions"]), ZERO)
    return {"purchased": purchased, "used": used, "remaining": purchased - used}
