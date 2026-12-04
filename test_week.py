"""Exercise distributed entry points using only fictional records and a temporary ledger."""
import concurrent.futures
import json
from pathlib import Path
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent

class SchedulingExampleTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.work = Path(folder.name)
        self.week = self.work / "week.xlsx"
        self.db = self.work / "review.sqlite3"
        shutil.copyfile(ROOT / "synthetic-week.xlsx", self.week)

    def call(self, script, args, ok=True):
        result = subprocess.run([sys.executable,str(ROOT/script),*map(str,args)],capture_output=True,text=True)
        self.assertEqual(result.returncode, 0 if ok else 1, result.stdout+result.stderr)
        return json.loads(result.stdout or result.stderr)

    def edit(self, path, callback):
        book=load_workbook(path)
        try:
            callback(book)
            book.save(path)
        finally:
            book.close()

    def week_cmd(self, action="review", *extra, ok=True):
        return self.call("week_review.py",[action,"--book",self.week,"--ledger",self.db,*extra],ok)

    def approve(self, snapshot, *opens, ok=True):
        args=["--snapshot",snapshot,"--reviewer","Fictional reviewer"]
        for period in opens:
            args.extend(["--accept-open",period])
        return self.week_cmd("approve",*args,ok=ok)

    def release(self, snapshot, ok=True):
        return self.week_cmd("release","--snapshot",snapshot,ok=ok)

    def test_week_reconciliation(self):
        roster=self.week_cmd()
        self.assertEqual(len(roster["periods"]),7)
        self.assertEqual(sum(len(p["assigned"]) for p in roster["periods"]),6)
        self.assertEqual(roster["open"],{"WK-07":1})

    def test_competing_fresh_reviews_require_a_new_review_before_replacement(self):
        first = self.week_cmd()["snapshot"]
        self.assertFalse(self.db.exists(), "Review must be read-only")
        alternate = self.work / "alternate.xlsx"
        shutil.copyfile(self.week, alternate)
        self.edit(alternate, lambda b: b["Week"].__setitem__("G6", "FIC-C"))
        second = self.week_cmd("review", "--book", alternate)["snapshot"]
        def submit(item):
            path, token = item
            return subprocess.run([sys.executable, str(ROOT / "week_review.py"), "approve", "--book", str(path),
                                   "--ledger", str(self.db), "--snapshot", token, "--reviewer", "Demo",
                                   "--accept-open", "WK-07"], capture_output=True, text=True)
        candidates = [(self.week, first), (alternate, second)]
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
            outcomes = list(pool.map(submit, candidates))
        self.assertEqual(sorted(result.returncode for result in outcomes), [0, 1])
        loser = next(i for i, result in enumerate(outcomes) if result.returncode)
        self.assertIn("approved roster changed", outcomes[loser].stderr)
        path, token = candidates[loser]
        # A legacy detached snapshot must also fail to overwrite the accepted winner.
        self.assertEqual(submit((path, token.partition("@")[0])).returncode, 1)
        refreshed = self.week_cmd("review", "--book", path)["snapshot"]
        self.assertEqual(submit((path, refreshed)).returncode, 0)
        released = self.week_cmd("release", "--book", path, "--snapshot", refreshed)
        self.assertEqual(released["periods"][0]["assigned"], ["FIC-A" if loser == 0 else "FIC-C"])

    def test_week_rejects_omitted_only_short_period(self):
        self.edit(self.week,lambda b:b["Week"].delete_rows(12))
        self.assertIn("Missing expected",self.week_cmd(ok=False)["error"])

    def test_formula_guard(self):
        self.edit(self.week,lambda b:b["Week"].__setitem__("I12","=0"))
        self.assertIn("formula",self.week_cmd(ok=False)["error"])

    def test_ineligible_person_cannot_cover_open_period(self):
        self.edit(self.week,lambda b:b["Week"].__setitem__("G12","FIC-A"))
        self.assertIn("Unqualified",self.week_cmd(ok=False)["error"])

    def test_qualified_but_unavailable_person_cannot_fill_open_period(self):
        self.edit(self.week,lambda b:b["Week"].__setitem__("G12","FIC-D"))
        self.assertIn("Unavailable",self.week_cmd(ok=False)["error"])

    def test_cannot_approve_or_release_by_dashboard_style_count(self):
        review=self.week_cmd()
        self.assertIn("stale",self.approve("1","WK-07",ok=False)["error"])
        self.assertIn("no approval",self.release(review["snapshot"],ok=False)["error"])
        self.assertIn("acknowledge",self.approve(review["snapshot"],ok=False)["error"])

    def test_rejects_missing_or_duplicate_availability(self):
        self.edit(self.week,lambda b:b["Availability"].delete_rows(6))
        self.assertIn("Missing availability",self.week_cmd(ok=False)["error"])

    def test_call_in_new_approval_restarts_and_blocks_stale_backup(self):
        old=self.week_cmd()
        backup=self.work/"stale.xlsx"
        shutil.copyfile(self.week,backup)
        self.approve(old["snapshot"],"WK-07")
        self.edit(self.week,lambda b:b["Availability"].__setitem__("D6","Unavailable"))
        self.assertIn("Unavailable",self.release(old["snapshot"],ok=False)["error"])
        self.edit(self.week,lambda b:b["Week"].__setitem__("G6",None))
        gaps=self.week_cmd()
        self.assertEqual(gaps["open"],{"WK-01":1,"WK-07":1})
        self.edit(self.week,lambda b:b["Week"].__setitem__("G6","FIC-C"))
        updated=self.week_cmd()
        self.assertEqual(updated["open"],{"WK-07":1})
        self.assertIn("stale",self.release(old["snapshot"],ok=False)["error"])
        self.assertIn("no approval",self.release(updated["snapshot"],ok=False)["error"])
        self.approve(updated["snapshot"],"WK-07")
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as executor:
            runs=list(executor.map(self.release,[updated["snapshot"]]*2))
        self.assertEqual(sorted(r["already_released"] for r in runs),[False,True])
        self.assertEqual(runs[0]["periods"],updated["periods"])
        self.assertEqual(runs[0]["periods"][0]["assigned"],["FIC-C"])
        with sqlite3.connect(self.db) as db:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM approvals WHERE released=1").fetchone()[0],1)
        shutil.copyfile(backup,self.week)
        self.assertIn("superseded",self.release(old["snapshot"],ok=False)["error"])

    def test_later_independent_week_edition_supports_a_new_period(self):
        source=json.loads((ROOT/"week-source.json").read_text())
        source["periods"].append({**source["periods"][0],"id":"EXTRA","slot":"PM"})
        path=self.work/"approved-expanded.json"; path.write_text(json.dumps(source))
        def extend(b):
            b["Week"].append([None,"EXTRA","2030-01-07","PM","Guide",1,"FIC-A",None,
                              "=MAX(0,F13-COUNTA(G13:H13))"])
            for name in source["staff"]:
                b["Availability"].append([None,"EXTRA",name,"Available"])
        self.edit(self.week,extend)
        self.assertIn("identity",self.week_cmd(ok=False)["error"])
        result=self.week_cmd("review","--source",path)
        self.assertEqual(len(result["periods"]),8)
        # A second same-slot booking for this person must still fail.
        source["periods"][-1]["slot"]="AM"; path.write_text(json.dumps(source))
        self.edit(self.week,lambda b:b["Week"].__setitem__("D13","AM"))
        self.assertIn("Duplicate assignment",self.week_cmd("review","--source",path,ok=False)["error"])

    def test_fresh_restoration_requires_current_review_and_retains_all_decisions(self):
        original = self.week.read_bytes()
        self.assertEqual(self.week_cmd("history")["approvals"], [])
        self.assertFalse(self.db.exists())
        a1 = self.week_cmd()["snapshot"]
        first = self.approve(a1, "WK-07")
        self.release(a1)
        self.edit(self.week, lambda b: b["Week"].__setitem__("G6", "FIC-C"))
        b1 = self.week_cmd()["snapshot"]
        second = self.approve(b1, "WK-07")
        self.week.write_bytes(original)
        self.approve(a1, "WK-07", ok=False)
        self.release(a1, ok=False)
        restore = self.week_cmd()["snapshot"]
        self.assertNotEqual(restore, a1)
        self.approve(restore, ok=False)  # The Sunday gap still needs consent.
        self.release(restore, ok=False)
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
            approvals = list(pool.map(lambda _: self.approve(restore, "WK-07"), range(2)))
        self.assertEqual(approvals[0], approvals[1])
        self.assertNotEqual(approvals[0]["approval_id"], first["approval_id"])
        self.assertEqual(approvals[0]["open"], {"WK-07": 1})
        released = self.release(approvals[0]["snapshot"])
        self.assertFalse(released["already_released"])
        self.assertEqual(released["content_snapshot"], a1.partition("@")[0])
        self.assertTrue(self.release(released["snapshot"])["already_released"])
        self.assertEqual(self.approve(self.week_cmd()["snapshot"], "WK-07")["approval_id"],
                         approvals[0]["approval_id"])
        self.approve(a1, "WK-07", ok=False)
        self.release(a1, ok=False)
        history = self.week_cmd("history")["approvals"]
        self.assertEqual([r["approval_id"] for r in history],
                         [first["approval_id"], second["approval_id"], approvals[0]["approval_id"]])
        self.assertEqual([r["previous_approval"] for r in history],
                         ["initial", first["approval_id"], second["approval_id"]])
        self.assertEqual([r["current"] for r in history], [False, False, True])
        self.assertEqual([r["released"] for r in history], [True, False, True])
        self.assertEqual(history[0]["content_snapshot"], history[2]["content_snapshot"])

    def test_unsubmitted_sibling_stays_stale_after_aba(self):
        original = self.week.read_bytes()
        a1 = self.week_cmd()["snapshot"]
        self.approve(a1, "WK-07")
        self.edit(self.week, lambda b: b["Week"].__setitem__("G6", None))
        c = self.week.read_bytes()
        c1 = self.week_cmd()["snapshot"]
        self.edit(self.week, lambda b: b["Week"].__setitem__("G6", "FIC-C"))
        self.approve(self.week_cmd()["snapshot"], "WK-07")
        self.week.write_bytes(original)
        self.approve(self.week_cmd()["snapshot"], "WK-07")
        self.week.write_bytes(c)
        self.assertIn("approved roster changed", self.approve(c1, "WK-01", "WK-07", ok=False)["error"])
        self.assertEqual(len(self.week_cmd("history")["approvals"]), 3)
        self.approve(self.week_cmd()["snapshot"], "WK-01", "WK-07")

    def test_existing_ledger_keeps_original_reviewer_payload_and_release(self):
        original = self.week.read_bytes()
        roster = self.week_cmd()
        content = roster["snapshot"].partition("@")[0]
        roster["snapshot"] = content
        encoded_roster = json.dumps(roster, sort_keys=True)
        with sqlite3.connect(self.db) as db:
            db.execute("CREATE TABLE approvals(snapshot TEXT PRIMARY KEY, reviewer TEXT NOT NULL, "
                       "roster TEXT NOT NULL, released INTEGER NOT NULL)")
            db.execute("CREATE TABLE current_week(week_start TEXT PRIMARY KEY, snapshot TEXT NOT NULL)")
            db.execute("INSERT INTO approvals VALUES(?, 'Original reviewer', ?, 1)", (content, encoded_roster))
            db.execute("INSERT INTO current_week VALUES(?, ?)", (roster["week_start"], content))
        history = self.week_cmd("history")["approvals"]
        self.assertIsNone(history[0]["previous_approval"])
        self.assertTrue(self.release(content + "@initial")["already_released"])
        self.edit(self.week, lambda b: b["Week"].__setitem__("G6", "FIC-C"))
        self.approve(self.week_cmd()["snapshot"], "WK-07")
        self.week.write_bytes(original)
        self.approve(self.week_cmd()["snapshot"], "WK-07")
        self.release(content, ok=False)
        self.approve(content + "@initial", "WK-07", ok=False)
        with sqlite3.connect(self.db) as db:
            self.assertEqual(db.execute("SELECT reviewer, roster, released FROM approvals WHERE snapshot=?",
                                        (content,)).fetchone(), ("Original reviewer", encoded_roster, 1))
        restored = self.week_cmd("history")["approvals"]
        self.assertEqual([r["previous_approval"] for r in restored], [None, content, restored[1]["approval_id"]])
