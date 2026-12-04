"""Review and release a local fictional roster. No delivery or staff authentication."""
import argparse
import hashlib
from io import BytesIO
import json
from datetime import date, timedelta
from pathlib import Path
import sqlite3
import sys
from zipfile import BadZipFile

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
WEEK_COLUMNS = ("Period", "Date", "Slot", "Role", "Required", "Seat 1", "Seat 2", "Open")
AVAIL_COLUMNS = ("Period", "Staff", "Availability")


def require(test, message):
    if not test:
        raise ValueError(message)


def rows(sheet, headers):
    require(tuple(sheet.cell(5, c).value for c in range(2, len(headers) + 2)) == headers,
            f"{sheet.title} headers differ from the required schema")
    for row in sheet.iter_rows(min_row=6, min_col=2):
        vals = tuple(cell.value for cell in row)
        if any(value is not None for value in vals):
            require(not any(value is not None for value in vals[len(headers):]), "Unexpected populated column")
            yield row[0].row, vals[:len(headers)]


def checked_source(raw):
    source = json.loads(raw)
    start = date.fromisoformat(source["start"])
    days = {(start + timedelta(days=i)).isoformat() for i in range(7)}
    people = source["staff"]
    require(isinstance(people, dict) and people, "An independent staff register is required")
    for person, roles in people.items():
        require(isinstance(person, str) and person.strip() and isinstance(roles, list) and roles
                and all(isinstance(r, str) and r.strip() for r in roles), "Invalid staff or qualifications")
    periods = {}
    for p in source["periods"]:
        ident = p["id"]
        require(isinstance(ident, str) and ident.strip() and ident not in periods, "Invalid or repeated period")
        require(p["date"] in days and p["slot"] in {"AM", "PM"} and isinstance(p["role"],str)
                and p["role"].strip() and type(p["required"]) is int and 0 <= p["required"] <= 2,
                "Invalid period, role or two-seat capacity")
        periods[ident] = (p["date"], p["slot"], p["role"], p["required"])
    require({p[0] for p in periods.values()} == days, "A source period is required for each of seven days")
    return periods, people


def inspect_week(book_path, source_path):
    # Parse and identify exactly the same immutable input bytes.
    raw_book = Path(book_path).read_bytes()
    raw_source = Path(source_path).read_bytes()
    digest = hashlib.sha256(raw_book).hexdigest() + "." + hashlib.sha256(raw_source).hexdigest()
    periods, people = checked_source(raw_source)
    book = load_workbook(BytesIO(raw_book), data_only=False)
    try:
        require(set(book.sheetnames) == {"Week", "Availability"}, "Unexpected workbook sheets")
        allowed = {}
        for _, (period, staff, state) in rows(book["Availability"], AVAIL_COLUMNS):
            key = (period, staff)
            require(period in periods and staff in people and key not in allowed, "Invalid availability identity")
            require(state in {"Available", "Unavailable"}, "Invalid availability status")
            allowed[key] = state == "Available"
        require(len(allowed) == len(periods)*len(people), "Missing availability entries")
        current, busy, seen, gaps = [], set(), set(), {}
        for number, values in rows(book["Week"], WEEK_COLUMNS):
            period, day, slot, role, required, first, second, displayed = values
            require(period in periods and period not in seen, "Missing, unknown or duplicate week identity")
            seen.add(period)
            require(type(required) is int and periods[period] == (day, slot, role, required),
                    "Period differs from the reviewed source")
            require(displayed == f"=MAX(0,F{number}-COUNTA(G{number}:H{number}))", "Open-seat formula changed")
            assigned = [v for v in (first, second) if v is not None]
            require(len(assigned) <= required, "More assignments than required seats")
            for member in assigned:
                require(member in people and role in people[member], f"Unqualified assignment in {period}")
                require(allowed[period, member], f"Unavailable assignment in {period}")
                entry = (day, slot, member)
                require(entry not in busy, f"Duplicate assignment in {period}")
                busy.add(entry)
            shortage = required - len(assigned)
            if shortage:
                gaps[period] = shortage
            current.append({"period":period, "date":day, "slot":slot, "role":role, "required":required,
                            "assigned":assigned, "open":shortage})
        require(seen == set(periods), "Missing expected week period")
        return {"snapshot":digest, "week_start":min(p[0] for p in periods.values()), "periods":current, "open":gaps}
    finally:
        book.close()


def review_snapshot(roster, ledger):
    """Bind a replacement proposal to the approved roster visible at review time."""
    if ledger is None:
        return roster["snapshot"]
    current = None
    ledger = Path(ledger)
    if ledger.exists():
        db = sqlite3.connect(ledger.resolve().as_uri() + "?mode=ro", uri=True)
        try:
            if db.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='current_week'").fetchone():
                current = db.execute("SELECT snapshot FROM current_week WHERE week_start=?",
                                     (roster["week_start"],)).fetchone()
        finally:
            db.close()
    return roster["snapshot"] + "@" + (current[0] if current else "initial")


def approval_key(content, predecessor):
    # A repeated transport request names the same decision. Restoring the same
    # file after another approval names a different decision.
    key = f"roster-approval-v2:{content}@{predecessor}".encode()
    return "r2-" + hashlib.sha256(key).hexdigest()


def ensure_ledger(db):
    db.execute("""CREATE TABLE IF NOT EXISTS approvals
                (snapshot TEXT PRIMARY KEY, reviewer TEXT NOT NULL, roster TEXT NOT NULL,
                 released INTEGER NOT NULL, previous_approval TEXT)""")
    columns = {row[1] for row in db.execute("PRAGMA table_info(approvals)")}
    if "previous_approval" not in columns:
        # Old rows retain their keys, reviewer, payload and release state.
        db.execute("ALTER TABLE approvals ADD COLUMN previous_approval TEXT")
    db.execute("CREATE TABLE IF NOT EXISTS current_week (week_start TEXT PRIMARY KEY, snapshot TEXT NOT NULL)")


def approval_history(week, ledger):
    """Return the fictional week’s decisions without creating or modifying a ledger."""
    require(ledger is not None, "Supply --ledger to read approval history")
    history = []
    if Path(ledger).exists():
        db = sqlite3.connect(Path(ledger).resolve().as_uri() + "?mode=ro", uri=True)
        try:
            db.execute("BEGIN")
            columns = {row[1] for row in db.execute("PRAGMA table_info(approvals)")}
            if columns:
                parent = "previous_approval" if "previous_approval" in columns else "NULL"
                head = db.execute("SELECT snapshot FROM current_week WHERE week_start=?", (week,)).fetchone()
                for key, reviewer, raw, released, previous in db.execute(
                    f"SELECT snapshot, reviewer, roster, released, {parent} FROM approvals ORDER BY rowid"
                ):
                    roster = json.loads(raw)
                    if roster["week_start"] == week:
                        history.append({"approval_id": key, "previous_approval": previous,
                                        "content_snapshot": roster["snapshot"], "reviewer": reviewer,
                                        "released": bool(released), "current": bool(head and head[0] == key),
                                        "open": roster["open"]})
        finally:
            db.close()
    return {"week_start": week, "approvals": history}


def transition(action, roster, db_path, snapshot, reviewer=None, open_periods=()):
    content, _, previous = snapshot.partition("@")
    require(content == roster["snapshot"], "Reviewed snapshot is stale. Review the current workbook and source.")
    require(action in {"approve", "release"}, "Unknown roster transition")
    if action == "approve":
        require(bool(reviewer and reviewer.strip()), "A reviewer name is required")
        reviewer = reviewer.strip()
        require(sorted(open_periods) == sorted(roster["open"]), "Explicitly acknowledge every open period")

    basis = previous or "initial"
    proposal = approval_key(content, basis)
    week = roster["week_start"]
    with sqlite3.connect(db_path) as db:
        db.execute("BEGIN IMMEDIATE")
        ensure_ledger(db)
        head = db.execute("""SELECT c.snapshot, a.reviewer, a.roster, a.released
                            FROM current_week c LEFT JOIN approvals a ON a.snapshot=c.snapshot
                            WHERE c.week_start=?""", (week,)).fetchone()
        if head:
            require(head[2] is not None, "Current approval is missing from the ledger")
        head_key = head[0] if head else "initial"
        # Old ledgers keyed their one approval of each unique edition by content.
        # A legacy receipt remains usable only while that exact decision is current.
        same_decision = head and (
            head_key == proposal or head_key == content
            or (basis == head_key and json.loads(head[2])["snapshot"] == content)
        )
        if same_decision:
            require(json.loads(head[2]) == roster, "Stored approval and current roster differ")
            decision, owner, _, released = head
            if action == "approve":
                require(owner == reviewer, "Snapshot already approved by a different reviewer")
        else:
            retired = db.execute("SELECT 1 FROM approvals WHERE snapshot=?", (proposal,)).fetchone()
            if action == "release":
                retired = retired or db.execute("SELECT 1 FROM approvals WHERE snapshot=?", (content,)).fetchone()
            require(not retired, "This reviewed edition was superseded for the week")
            require(action == "approve", "Exact current snapshot has no approval")
            require(basis == head_key, "The approved roster changed. Review the proposed workbook again with --ledger.")
            decision, owner, released = proposal, reviewer, False
            db.execute("""INSERT INTO approvals (snapshot, reviewer, roster, released, previous_approval)
                          VALUES (?, ?, ?, 0, ?)""", (decision, owner, json.dumps(roster, sort_keys=True), basis))
            db.execute("""INSERT INTO current_week VALUES (?, ?) ON CONFLICT(week_start)
                          DO UPDATE SET snapshot=excluded.snapshot""", (week, decision))

        if action == "approve":
            return {"status": "released" if released else "approved", "snapshot": snapshot,
                    "content_snapshot": content, "approval_id": decision, "reviewer": owner, "open": roster["open"]}
        if not released:
            db.execute("UPDATE approvals SET released=1 WHERE snapshot=?", (decision,))
        return {"status": "released", "already_released": bool(released), "reviewer": owner,
                "approval_id": decision, **roster, "snapshot": snapshot, "content_snapshot": content}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("action",choices=("review","approve","release","history"))
    cli.add_argument("--book",type=Path,default=BASE/"synthetic-week.xlsx")
    cli.add_argument("--source",type=Path,default=BASE/"week-source.json")
    cli.add_argument("--ledger",type=Path,help="Local SQLite file for approval and release")
    cli.add_argument("--snapshot",help="Identifier printed when the current proposal was reviewed")
    cli.add_argument("--reviewer",help="Operator-entered name for the fictional exercise")
    cli.add_argument("--accept-open",action="append",default=[],metavar="PERIOD")
    args=cli.parse_args()
    try:
        result=inspect_week(args.book,args.source)
        if args.action=="review":
            result["snapshot"]=review_snapshot(result,args.ledger)
        elif args.action == "history":
            result = approval_history(result["week_start"], args.ledger)
        else:
            require(args.ledger is not None and args.snapshot, "Supply --ledger and --snapshot")
            result=transition(args.action,result,args.ledger,args.snapshot,args.reviewer,args.accept_open)
        print(json.dumps(result,indent=2))
    except (ValueError,KeyError,TypeError,OSError,BadZipFile,sqlite3.Error) as exc:
        print(json.dumps({"error":str(exc)}),file=sys.stderr)
        return 1
    return 0


if __name__=="__main__":
    raise SystemExit(main())
