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


def transition(action, roster, db_path, snapshot, reviewer=None, open_periods=()):
    snapshot, _, previous = snapshot.partition("@")
    require(snapshot == roster["snapshot"], "Reviewed snapshot is stale. Review the current workbook and source.")
    if action == "approve":
        require(bool(reviewer and reviewer.strip()), "A reviewer name is required")
        require(sorted(open_periods) == sorted(roster["open"]), "Explicitly acknowledge every open period")
    with sqlite3.connect(db_path) as db:
        db.execute("BEGIN IMMEDIATE")
        db.execute("""CREATE TABLE IF NOT EXISTS approvals
                    (snapshot TEXT PRIMARY KEY, reviewer TEXT NOT NULL, roster TEXT NOT NULL, released INTEGER NOT NULL)""")
        record = db.execute("SELECT reviewer, roster, released FROM approvals WHERE snapshot=?", (snapshot,)).fetchone()
        db.execute("CREATE TABLE IF NOT EXISTS current_week (week_start TEXT PRIMARY KEY, snapshot TEXT NOT NULL)")
        week = roster["week_start"]
        head = db.execute("SELECT snapshot FROM current_week WHERE week_start=?", (week,)).fetchone()
        if record:
            require(head and head[0] == snapshot, "This reviewed edition was superseded for the week")
        if action == "approve":
            if not record:
                expected = head[0] if head else "initial"
                require((previous or "initial") == expected,
                        "The approved roster changed. Review the proposed workbook again with --ledger.")
                db.execute("""INSERT INTO current_week VALUES (?, ?) ON CONFLICT(week_start)
                           DO UPDATE SET snapshot=excluded.snapshot""", (week, snapshot))
                db.execute("INSERT INTO approvals VALUES (?, ?, ?, 0)",
                           (snapshot, reviewer.strip(), json.dumps(roster, sort_keys=True)))
            else:
                require(record[0] == reviewer.strip(), "Snapshot already approved by a different reviewer")
            return {"status":"released" if record and record[2] else "approved", "snapshot":snapshot,
                    "reviewer":reviewer.strip(), "open":roster["open"]}
        require(action == "release" and record is not None, "Exact current snapshot has no approval")
        require(json.loads(record[1]) == roster, "Stored approval and current roster differ")
        if not record[2]:
            db.execute("UPDATE approvals SET released=1 WHERE snapshot=?", (snapshot,))
        return {"status":"released", "already_released":bool(record[2]), "reviewer":record[0], **roster}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("action",choices=("review","approve","release"))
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
