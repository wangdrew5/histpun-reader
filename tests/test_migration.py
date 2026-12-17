"""Migration from the old progress files into the field cache, on fixtures."""
import copy
import hashlib
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import migrate_tracking  # noqa: E402
from field_tracker import DONE, PENDING, get_record, load_tracker, save_tracker, store_fields  # noqa: E402
from migrate_tracking import apply_plan, parse_status_note, plan_migration  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import PatternFill  # noqa: E402

HEADERS = ["Name", "Race", "Crime", "Parish", "Home Address", "Status Notes", "File Name"]


class MigrationFixture(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        r = self.root = Path(self.tmp.name)
        self.crime_images = r / "images"
        self.comp_images = r / "images_complexion"
        self.crime_images.mkdir()
        self.comp_images.mkdir()
        for n in ("3.jpg", "5.jpg", "7.jpg", "9.jpg", "11.jpg"):
            (self.crime_images / n).write_bytes(n.encode())
        for n in ("2.jpg", "4.jpg", "6.jpg"):
            (self.comp_images / n).write_bytes(n.encode())

        # Workbook: hand rows (no File Name), 3.jpg x2, 5.jpg x2 at a drifted
        # position, 7.jpg x3 (but 2 recorded), 9.jpg split in two blocks.
        wb = Workbook()
        ws = wb.active
        ws.append(HEADERS)
        ws.append(["Hand Entered", "Blk", "Theft", "X", "Y", None, None])
        ws.append([None, None, "Larceny", "Allen", "Alexandria", "OK", "3.jpg"])
        ws.append([None, None, "Burglary", "", "Moreland", "REVIEW: parish smudged; complexion: faint", "3.jpg"])
        ws.append([None, None, "Arson", "Caddo", "Lucas", "REVIEW: complexion uncertain", "5.jpg"])
        ws.append([None, None, "Perjury", "Orleans", "New Orleans", "checked by RW", "5.jpg"])
        for i in range(3):
            ws.append([None, None, f"o{i}", "p", "r", "OK", "7.jpg"])
        ws.append([None, None, "a", "p", "r", "OK", "9.jpg"])
        ws.append([None, None, "b", "p", "r", "OK", "11.jpg"])
        ws.append([None, None, "c", "p", "r", "OK", "9.jpg"])
        self.workbook = r / "workbook.xlsx"
        wb.save(self.workbook)

        self.crime_progress = {
            "1.jpg": {"status": "done", "excel_rows": [2, 2], "rows_written": 1},  # image missing
            "3.jpg": {"status": "done", "excel_rows": [3, 4], "rows_written": 2},
            "5.jpg": {"status": "done", "excel_rows": [9, 10], "rows_written": 2},  # drifted, still usable
            "7.jpg": {"status": "done", "excel_rows": [7, 8], "rows_written": 2},  # count mismatch
            "9.jpg": {"status": "done", "excel_rows": [10, 10], "rows_written": 2},  # split
            "11.jpg": {"status": "in_progress", "started": "x"},  # interrupted write
            "13.jpg": {"status": "error", "message": "boom"},
        }
        # Old export: 2.jpg (one cell highlighted), 4.jpg.
        wb = Workbook()
        ws = wb.active
        ws.append(["Image", "Complexion"])
        ws.append(["2.jpg", "Blk"])
        ws.append(["2.jpg", "Griff"])
        ws.cell(3, 2).fill = PatternFill("solid", fgColor="FFFF00")
        ws.append(["4.jpg", "Yellow"])
        self.export = r / "complexion_export.xlsx"
        wb.save(self.export)
        self.comp_progress = {
            "6.jpg": {"status": "conflict", "paired_with": "7.jpg",
                      "extracted": [{"row_number": 1, "complexion": "Fair", "status": "ok", "notes": ""}]},
            "4.jpg": {"status": "misaligned", "paired_with": "5.jpg",
                      "extracted": [{"row_number": 1, "complexion": "Black", "status": "ok", "notes": ""}]},
            "8.jpg": {"status": "done", "excel_rows": [3, 4], "rows_written": 2, "manually_marked": True},
        }

    def tearDown(self):
        self.tmp.cleanup()

    def plan(self):
        return plan_migration(self.crime_progress, self.comp_progress, self.crime_images, self.comp_images,
                              self.workbook, self.export)

    def by_name(self, plan):
        return {(i["name"], i["half"]): i for i in plan["cache"]}


class PlanTest(MigrationFixture):
    def test_crime_fields_come_from_matching_file_name_blocks_only(self):
        plan = self.plan()
        cache = self.by_name(plan)
        self.assertEqual({n for n, h in cache if h == "right"}, {"3.jpg", "5.jpg"})
        three = cache[("3.jpg", "right")]["values"]
        self.assertEqual([c["value"] for c in three["offence"]], ["Larceny", "Burglary"])
        self.assertEqual(three["parish"][1], {"value": "", "status": "review", "note": "parish smudged"})
        five = cache[("5.jpg", "right")]["values"]
        self.assertEqual(five["offence"][0]["status"], "ok")  # only a complexion note -> ok for crime
        self.assertEqual(five["offence"][1], {"value": "Perjury", "status": "review",
                                              "note": "Status Notes: checked by RW"})

    def test_everything_unusable_is_listed_with_its_reason(self):
        reasons = {r["image"]: r["reason"] for r in self.plan()["reconcile"]}
        self.assertIn("isn't in", reasons["1.jpg"])
        self.assertIn("has 3 rows", reasons["7.jpg"])
        self.assertIn("split into 2 blocks", reasons["9.jpg"])
        self.assertIn("interrupted workbook write", reasons["11.jpg"])
        self.assertIn("disagree", reasons["4.jpg"])  # export says Yellow, saved reading says Black
        self.assertNotIn("13.jpg", reasons)  # never read: nothing to reconcile

    def test_race_from_export_and_saved_readings(self):
        cache = self.by_name(self.plan())
        two = cache[("2.jpg", "left")]["values"]["race"]
        self.assertEqual([c["value"] for c in two], ["Blk", "Griff"])
        self.assertEqual(two[1]["status"], "review")
        self.assertEqual(cache[("6.jpg", "left")]["values"]["race"][0]["value"], "Fair")
        self.assertNotIn(("4.jpg", "left"), cache)

    def test_legacy_done_without_values_is_not_treated_as_a_reading(self):
        plan = self.plan()
        self.assertNotIn(("8.jpg", "left"), self.by_name(plan))
        self.assertTrue(any(line.startswith("8.jpg") and "no reading was saved" in line for line in plan["info"]))

    def test_drift_is_reported(self):
        self.assertTrue(any("sit at different rows" in line for line in self.plan()["info"]))


class ApplyTest(MigrationFixture):
    def test_apply_fills_cache_and_never_overwrites_done_fields(self):
        tracker = load_tracker(self.root / "c.json")
        rec, _ = get_record(tracker, self.comp_images / "2.jpg", "left")
        store_fields(rec, {"race": [{"value": "Mulatto", "status": "ok", "note": ""}] * 2}, "earlier")
        skipped = apply_plan(tracker, self.plan())
        self.assertTrue(any("2.jpg: race already done" in s for s in skipped))
        self.assertEqual(rec["fields"]["race"]["rows"][0]["value"], "Mulatto")
        three = tracker["images"][str((self.crime_images / "3.jpg").resolve())]
        self.assertEqual(three["fields"]["offence"]["status"], DONE)
        self.assertEqual(three["fields"]["occupation"]["status"], PENDING)  # never handled by old workflows
        self.assertEqual(three["row_count"], 2)

    def test_main_previews_by_default_then_applies_without_touching_legacy_files(self):
        cache = self.root / "field_cache.json"
        crime_cfg = {"images_folder": str(self.crime_images), "workbook_path": str(self.workbook),
                     "progress_file": str(self.root / "progress.json"), "backup_dir": str(self.root / "bk"),
                     "field_cache_file": str(cache)}
        comp_cfg = {"images_folder": str(self.comp_images), "progress_file": str(self.root / "pc.json"),
                    "field_cache_file": str(cache)}
        (self.root / "progress.json").write_text(json.dumps(self.crime_progress))
        (self.root / "pc.json").write_text(json.dumps(self.comp_progress))
        (self.root / "crime.json").write_text(json.dumps(crime_cfg))
        (self.root / "comp.json").write_text(json.dumps(comp_cfg))
        legacy = [self.root / "progress.json", self.root / "pc.json", self.workbook, self.export]
        before = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in legacy}
        argv = ["m", "--config", str(self.root / "crime.json"), "--complexion-config",
                str(self.root / "comp.json"), "--complexion-export", str(self.export)]

        with mock.patch.object(sys, "argv", argv), redirect_stdout(io.StringIO()) as out:
            migrate_tracking.main()
        self.assertFalse(cache.exists())
        self.assertIn("Preview only", out.getvalue())
        self.assertIn("NEEDS RECONCILIATION (5)", out.getvalue())

        with mock.patch.object(sys, "argv", argv + ["--apply"]), redirect_stdout(io.StringIO()):
            migrate_tracking.main()
        self.assertEqual(len(load_tracker(cache)["images"]), 4)  # 3.jpg, 5.jpg, 2.jpg, 6.jpg

        with mock.patch.object(sys, "argv", argv + ["--apply"]), redirect_stdout(io.StringIO()):
            migrate_tracking.main()  # re-running is harmless; the old cache is backed up first
        self.assertEqual(len(list((self.root / "bk").glob("field_cache_backup_*.json"))), 1)
        self.assertEqual({p: hashlib.sha256(p.read_bytes()).hexdigest() for p in legacy}, before)


class StatusNoteTest(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(parse_status_note(None), ("ok", ""))
        self.assertEqual(parse_status_note("OK"), ("ok", ""))
        self.assertEqual(parse_status_note("REVIEW"), ("review", ""))
        self.assertEqual(parse_status_note("REVIEW: parish smudged"), ("review", "parish smudged"))
        self.assertEqual(parse_status_note("REVIEW: complexion: faint"), ("ok", ""))
        self.assertEqual(parse_status_note("REVIEW: a; complexion uncertain"), ("review", "a"))
        self.assertEqual(parse_status_note("hand note"), ("review", "Status Notes: hand note"))


if __name__ == "__main__":
    unittest.main()
