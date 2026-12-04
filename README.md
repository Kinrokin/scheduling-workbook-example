# A seven-day roster that keeps a shortage visible

A Monday guide calls in. A replacement is available. Sunday is already short a shift lead. Repairing Monday should keep Sunday’s shortage on the schedule that a reviewer signs off.

[Download the fictional Excel workbook](https://raw.githubusercontent.com/Kinrokin/scheduling-workbook-example/main/synthetic-week.xlsx) · [Read the independent register of periods and qualifications](week-source.json)

## Try it in Excel

Open the workbook. **Week** contains seven periods and six assignments. **Availability** records who can work each period. Save a working copy before trying the call-in.

1. On **Availability**, change Monday’s FIC-A entry in D6 to `Unavailable`.
2. On **Week**, clear G6. Monday and Sunday now each show one open seat.
3. Enter `FIC-C` in G6. Monday closes. Sunday still needs one lead. FIC-D has the required role but is unavailable that day.

| Open seats | Monday | Sunday |
|---|---:|---:|
| Original roster | 0 | 1 |
| After the call-in | 1 | 1 |
| After the replacement | 0 | 1 |

Microsoft Excel 16.0 and LibreOffice independently recalculated all three states. The workbook contains fictional people, roles and dates.

## Review and release a working copy

With Python 3.10 or newer, install the one dependency and run the checks from the repository folder.

```sh
python -m pip install -r requirements.txt
python -m unittest discover -v
python week_review.py review --book synthetic-week.xlsx --ledger review.sqlite3
```

The review checks every assigned person against their role, availability and other appointments. It also checks every expected period against the separate register. Removing the only open period from the workbook causes review to fail. The JSON output names the shortages and gives you a snapshot identifier.

For the original roster, replace `SNAPSHOT` below with the full identifier from the review. A release with a shortage requires the reviewer to name that period.

```sh
python week_review.py approve --book synthetic-week.xlsx --ledger review.sqlite3 --snapshot SNAPSHOT --reviewer "Demo reviewer" --accept-open WK-07
python week_review.py release --book synthetic-week.xlsx --ledger review.sqlite3 --snapshot SNAPSHOT
```

Open the same ledger for each review. If two people review different replacements against the same roster, only the first approval can advance. The second reviewer can inspect the winner and review their proposal again. Retrying a completed release returns the approved roster once.

This is a local scheduling example. The reviewer name is entered by the operator. The exercise records approvals in SQLite and sends no shifts to staff.

### Restore a previous roster

Keep a copy of the approved workbook before a temporary replacement. When the replacement ends, review the saved workbook against the current ledger, acknowledge its open periods again, and release the new approval. Use the original independent register as well if it changed during the temporary arrangement.

```sh
python week_review.py review --book original-week.xlsx --ledger review.sqlite3
python week_review.py approve --book original-week.xlsx --ledger review.sqlite3 --snapshot NEW_SNAPSHOT --reviewer "Demo reviewer" --accept-open WK-07
python week_review.py release --book original-week.xlsx --ledger review.sqlite3 --snapshot NEW_SNAPSHOT
python week_review.py history --book original-week.xlsx --ledger review.sqlite3
```

Replace `NEW_SNAPSHOT` with the identifier from the fresh review. The restored workbook keeps its content fingerprint and gets a new approval ID. History shows the original decision, temporary replacement and restoration in order. Each new decision records the approval it supersedes. Older ledgers retain their original reviewers, stored rosters and release states. A blank predecessor in an older record means the earlier software did not record that link.
