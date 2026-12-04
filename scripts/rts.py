#!/usr/bin/env python3
"""Remote Technical Support Report - ledger, DOCX + PDF build and QA.

  python rts.py doctor                       check every requirement; installs nothing
  python rts.py setup                        install what is missing for this user (packages, fonts, brand skill)
  python rts.py root                         where reports and ledgers live
  python rts.py settings [--technical-name N --technical-designation D]   (Technical = Nocoly Sdn. Bhd.)
  python rts.py init --code ACME --end-user "..." --partner "..." --purchased 10 --ref PO-1 --purchase-date 2026-10-01
  python rts.py topup --code ACME --man-days 5 --ref PO-2 --date 2026-12-01
  python rts.py list                         every contract with its balance
  python rts.py show --code ACME             one contract: purchases, sessions, next report number
  python rts.py preview session.json         validate + show numbering and man-day maths, writes nothing
  python rts.py build session.json           DOCX + PDF into the customer folder, ledger update, QA images
  python rts.py qa report.pdf [--session s.json]
  python rts.py void --code ACME --report RTS-ACME-004 --reason "duplicate"

Global option --root overrides the reports folder (default: <OneDrive for Business>/Remote Support Reports).
"""
from __future__ import annotations

import sys

sys.dont_write_bytecode = True  # keep __pycache__ out of the synced skill folder

import argparse  # noqa: E402
import json  # noqa: E402
import shutil  # noqa: E402
import tempfile  # noqa: E402
from pathlib import Path  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))

import rts_ledger as L  # noqa: E402
from rts_model import build_model  # noqa: E402


def _out(text=""):
    print(text, flush=True)


def _fail(msg, code=2):
    print(f"ERROR: {msg}", file=sys.stderr, flush=True)
    sys.exit(code)


def cmd_root(a, root):
    _out(str(root))


def cmd_doctor(a, root):
    import rts_setup

    _out("Remote Technical Support Report: requirements")
    ready = rts_setup.report(rts_setup.check(), _out)
    _out(f"Reports folder: {root}")
    sys.exit(0 if ready else 1)


def cmd_setup(a, root):
    import rts_setup

    _out("Installing what is missing (current user only, no admin rights needed)...")
    items = rts_setup.setup(_out)
    _out("")
    _out("Remote Technical Support Report: requirements")
    sys.exit(0 if rts_setup.report(items, _out) else 1)


def cmd_settings(a, root):
    s = L.load_settings(root)
    changed = False
    if a.technical_name is not None:
        s["technical_signer"]["name"] = a.technical_name.strip()
        changed = True
    if a.technical_designation is not None:
        s["technical_signer"]["designation"] = a.technical_designation.strip()
        changed = True
    if a.low_balance_ratio is not None:
        s["low_balance_ratio"] = a.low_balance_ratio
        changed = True
    if changed:
        L.save_settings(root, s)
    _out(json.dumps(s, indent=2, ensure_ascii=False))


def cmd_init(a, root):
    code = L.check_code(a.code)
    if L.ledger_path(root, code).exists():
        _fail(f"Ledger {code} already exists: {L.ledger_path(root, code)}")
    s = L.load_settings(root)
    ledger = L.new_ledger(code, a.end_user, a.partner, a.purchased, a.ref, a.purchase_date, a.opening_used,
                          s.get("hours_per_man_day", 8))
    L.save_ledger(root, ledger)
    _out(f"Created {L.ledger_path(root, code)}")
    cmd_show(argparse.Namespace(code=code), root)


def cmd_topup(a, root):
    ledger = L.load_ledger(root, L.check_code(a.code))
    L.add_purchase(ledger, a.man_days, a.ref, a.date)
    L.save_ledger(root, ledger)
    t = L.totals(ledger)
    _out(f"{ledger['code']}: +{L.fmt(L.q2(a.man_days))} man-days ({a.ref or 'no ref'}, {a.date}). "
         f"Purchased {L.fmt(t['purchased'])}, used {L.fmt(t['used'])}, remaining {L.fmt(t['remaining'])}.")


def cmd_list(a, root):
    codes = L.list_codes(root)
    if not codes:
        _out(f"No ledgers yet in {root}")
        return
    _out(f"{'CODE':<12} {'PURCHASED':>9} {'USED':>8} {'REMAINING':>9}  LAST REPORT          END-USER")
    for code in codes:
        lg = L.load_ledger(root, code)
        t = L.totals(lg)
        last = lg["sessions"][-1] if lg["sessions"] else None
        last_txt = f"{last['report_no']} {last['date']}" if last else "-"
        _out(f"{code:<12} {L.fmt(t['purchased']):>9} {L.fmt(t['used']):>8} {L.fmt(t['remaining']):>9}  "
             f"{last_txt:<20} {lg['end_user']['company']}")


def cmd_show(a, root):
    lg = L.load_ledger(root, L.check_code(a.code))
    t = L.totals(lg)
    _out(f"{lg['code']}  End-User: {lg['end_user']['company']}  Partner: {lg['partner']['company']}")
    _out(f"Folder: {L.ledger_path(root, lg['code']).parent}")
    _out(f"Opening used: {lg.get('opening_used_man_days', '0.00')}  Hours per man-day: {lg['hours_per_man_day']}")
    _out("Purchases:")
    for p in lg["purchases"]:
        _out(f"  {p['date']}  {p['man_days']:>7}  {p.get('reference') or '-'}")
    _out("Sessions:")
    for s in lg["sessions"]:
        _out(f"  {s['report_no']}  {s['date']} {s['start']}-{s['end']}  {s['hours']} h = {s['man_days']} md  "
             f"{s['enquiries']} enquiries, {s['open_items']} open")
    if not lg["sessions"]:
        _out("  (none)")
    for v in lg.get("voided", []):
        _out(f"  VOID {v['report_no']}  {v['date']}  ({v.get('void_reason', '')})")
    _out(f"Totals: purchased {L.fmt(t['purchased'])}, used {L.fmt(t['used'])}, remaining {L.fmt(t['remaining'])}")
    _out(f"Next report number: {L.next_report_no(lg)}")
    sg = lg.get("signers", {})
    _out(f"Last signers: partner {sg.get('partner')}, end-user {sg.get('end_user')}")


def _load_session(path: Path, root: Path, allow_duplicate=False):
    session = L.read_json(path)
    code = L.check_code(session.get("code", ""))
    ledger = L.load_ledger(root, code)
    settings = L.load_settings(root)
    res = build_model(session, ledger, settings, allow_duplicate=allow_duplicate)
    return session, ledger, settings, res


def _print_result(res):
    m = res["model"]
    _out(f"Report: {m['report_no']}  End-User: {m['cover']['subtitle']}")
    for label, value in m["cover"]["meta"]:
        _out(f"  {label}: {value}")
    if m["attendees"]:
        _out(f"  Attendees: {m['attendees']}")
    _out("Man-days: " + " | ".join(f"{k} {v}" for k, v in m["figures"]))
    _out(f"Enquiries: {m['stats']}")
    for p in m["persons"]:
        _out(f"  Person {p['index']} {p['name']}" + (f" ({p['meta']})" if p["meta"] else ""))
        for it in p["items"]:
            q = " ".join(it["question"])
            _out(f"    Question {it['n']}: {q[:84]}{'...' if len(q) > 84 else ''}")
            _out(f"    Answer {it['n']}: {it['status']}" + (f" - {it['ticket']}" if it["ticket"] else ""))
    for f in m["follow_ups"]:
        _out(f"  Follow-up Person {f['person']} Question {f['q']}: {f['action']} | {f['owner']} | {f['due']}")
    _out("Signers: " + "; ".join(f"{s['role']} {s['name'] or '(blank)'} {s['designation']}".strip()
                                   for s in m["signers"]))
    for w in res["warnings"]:
        _out(f"WARNING: {w}")


def cmd_preview(a, root):
    _, _, _, res = _load_session(Path(a.session), root, a.allow_duplicate)
    if res["errors"]:
        _fail("Session file needs fixing:\n  - " + "\n  - ".join(res["errors"]))
    _print_result(res)


def cmd_build(a, root):
    import rts_brand as B
    from rts_pdf import PdfError, to_pdf
    try:
        from rts_docx import write_report
        from rts_qa import run_qa
        import fitz  # noqa: F401  (PDF checks)
    except ImportError as e:
        _fail(f"Python package missing ({e.name}). Run: python scripts/rts.py doctor, then "
              "python scripts/rts.py setup (with the user's OK).")

    src = Path(a.session)
    session, ledger, settings, res = _load_session(src, root, a.allow_duplicate)
    if res["errors"]:
        _fail("Session file needs fixing:\n  - " + "\n  - ".join(res["errors"]))
    m = res["model"]
    try:
        fonts, logo = B.pick_fonts(), B.find_logo(dark=True)
    except B.BrandError as e:
        _fail(str(e))

    # Stamp the number into the source so a rebuild updates this report instead of adding one.
    if session.get("report_no") != m["report_no"]:
        session["report_no"] = m["report_no"]
        L.write_json(src, session)

    folder = L.ledger_path(root, ledger["code"]).parent
    docx = folder / f"{m['file_stem']}.docx"
    pdf = docx.with_suffix(".pdf")
    from rts_qa import page2_state

    def render(extra_mm, compact=False):
        try:
            write_report(m, fonts, logo, docx, embed=not a.no_embed_fonts, page2_extra_mm=extra_mm,
                         compact=compact)
        except PermissionError:
            _fail(f"{docx.name} is open in Word. Close it and run again.")
        if a.no_pdf:
            return "skipped"
        try:
            return to_pdf(docx, pdf, a.engine)
        except PdfError as e:
            _fail(f"DOCX written to {docx}, but the PDF failed: {e}\nLedger not updated.")

    # Page 2 must use the whole page: render once, measure the free space under it, then render
    # again with that space shared between the page-2 gaps. If it overflowed, go compact first.
    compact = False
    engine = render(0.0)
    if not a.no_pdf:
        overflowed, free = page2_state(pdf)
        if overflowed:
            compact = True
            engine = render(0.0, compact)
            overflowed, free = page2_state(pdf)
        if not overflowed and free > 2:
            engine = render(free, compact)

    copy = folder / f"{m['file_stem']}.json"
    if copy.resolve() != src.resolve():
        shutil.copyfile(src, copy)
    record = dict(res["record"], files={"docx": docx.name, "pdf": pdf.name if not a.no_pdf else None,
                                        "session": copy.name})
    old = next((s for s in ledger["sessions"] if s["report_no"] == m["report_no"]), None)
    L.upsert_session(ledger, record)
    sg = res["signers"]
    for key in ("partner", "end_user"):
        name, des = sg[key]
        if name:
            ledger.setdefault("signers", {})[key] = {"name": name, "designation": des}
    L.save_ledger(root, ledger)
    t_name, t_des = sg["technical"]
    if t_name and not settings["technical_signer"].get("name"):
        settings["technical_signer"] = {"name": t_name, "designation": t_des}
        L.save_settings(root, settings)

    _out(f"DOCX: {docx}")
    _out(f"PDF:  {pdf if not a.no_pdf else '(skipped)'}  [{engine}]")
    _out(f"Session copy: {copy}")
    _out(f"Fonts: {fonts['regular']} / {fonts['medium']} / CJK {fonts['cjk']}"
         + ("" if fonts["cjk_installed"] else " (not installed)"))
    if old and old.get("files") and old["files"].get("docx") not in (None, docx.name):
        _out(f"NOTE: older files of this report remain: {old['files']}")
    _print_result(res)
    if not a.no_pdf:
        qa_dir = Path(a.qa_dir) if a.qa_dir else Path(tempfile.gettempdir()) / "rts-qa" / m["report_no"]
        qa = run_qa(pdf, m, qa_dir)
        _out(f"QA: {qa['pages']} page(s), fonts {', '.join(qa['fonts'])}")
        for p in qa["problems"]:
            _out(f"QA PROBLEM: {p}")
        if not qa["problems"]:
            _out("QA: automated checks passed. Now review every page image:")
        for png in qa["pngs"]:
            _out(f"  {png}")


def cmd_qa(a, root):
    from rts_qa import run_qa

    model = None
    if a.session:
        _, _, _, res = _load_session(Path(a.session), root, True)
        model = res["model"]
    pdf = Path(a.pdf)
    qa_dir = Path(a.qa_dir) if a.qa_dir else Path(tempfile.gettempdir()) / "rts-qa" / pdf.stem
    qa = run_qa(pdf, model, qa_dir)
    _out(json.dumps(qa, indent=2, ensure_ascii=False))


def cmd_void(a, root):
    ledger = L.load_ledger(root, L.check_code(a.code))
    hit = L.void_session(ledger, a.report, a.reason)
    L.save_ledger(root, ledger)
    _out(f"Voided {hit['report_no']} ({hit['man_days']} man-day). Its files were left in place.")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--root", help="reports folder (default: OneDrive for Business / Remote Support Reports)")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("doctor")
    sub.add_parser("setup")
    sub.add_parser("root")
    p = sub.add_parser("settings")
    p.add_argument("--technical-name")
    p.add_argument("--technical-designation")
    p.add_argument("--low-balance-ratio", type=float)

    p = sub.add_parser("init")
    p.add_argument("--code", required=True)
    p.add_argument("--end-user", required=True)
    p.add_argument("--partner", required=True)
    p.add_argument("--purchased", required=True)
    p.add_argument("--ref", default="")
    p.add_argument("--purchase-date", required=True)
    p.add_argument("--opening-used", default="0")

    p = sub.add_parser("topup")
    p.add_argument("--code", required=True)
    p.add_argument("--man-days", required=True)
    p.add_argument("--ref", default="")
    p.add_argument("--date", required=True)

    sub.add_parser("list")
    p = sub.add_parser("show")
    p.add_argument("--code", required=True)

    for name in ("preview", "build"):
        p = sub.add_parser(name)
        p.add_argument("session")
        p.add_argument("--allow-duplicate", action="store_true")
        if name == "build":
            p.add_argument("--engine", choices=["auto", "word", "libreoffice"], default="auto")
            p.add_argument("--no-pdf", action="store_true")
            p.add_argument("--no-embed-fonts", action="store_true")
            p.add_argument("--qa-dir")

    p = sub.add_parser("qa")
    p.add_argument("pdf")
    p.add_argument("--session")
    p.add_argument("--qa-dir")

    p = sub.add_parser("void")
    p.add_argument("--code", required=True)
    p.add_argument("--report", required=True)
    p.add_argument("--reason", required=True)

    a = ap.parse_args(argv)
    root = L.reports_root(a.root)
    try:
        globals()[f"cmd_{a.cmd}"](a, root)
    except L.LedgerError as e:
        _fail(str(e))


if __name__ == "__main__":
    main()
