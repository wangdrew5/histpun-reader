"""The existing commands on top of the field cache: reuse without re-reading,
extraction kept separate from workbook/export writes, interrupted writes,
conflicts, and malformed readings."""
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import export_complexion  # noqa: E402
import process_complexion  # noqa: E402
import process_reports  # noqa: E402
from common import load_progress  # noqa: E402
from fake_sheet import FakeBook, FakeSheet  # noqa: E402
from field_tracker import DONE, ERROR, get_record, load_tracker, save_tracker, store_fields  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

CRIME_HEADERS = ["Name", "Race", "Crime", "Parish", "Home Address", "Status Notes", "File Name"]


def crime_rows(n):
    return [{"row_number": i + 1, "crime": f"c{i}", "parish": "P", "home_address": "A",
             "status": "ok", "notes": ""} for i in range(n)]


def counting(result):
    calls = []

    def extract(img_path, on_row):
        calls.append(img_path.name)
        return result
    extract.calls = calls
    return extract


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.tracker_path = self.root / "field_cache.json"

    def tearDown(self):
        self.tmp.cleanup()

    def image(self, folder, name, data=None):
        folder = self.root / folder
        folder.mkdir(exist_ok=True)
        path = folder / name
        path.write_bytes(data or name.encode())
        return path

    def quiet(self, fn, *a, **k):
        with redirect_stdout(io.StringIO()) as buf:
            result = fn(*a, **k)
        self.output = buf.getvalue()
        return result


class CrimePipelineTest(Base):
    def run_crime(self, paths, extract, sheet, book, progress, start_row=2):
        tracker = load_tracker(self.tracker_path)
        return self.quiet(process_reports.process_images, paths, sheet, book, sheet.header_map, start_row,
                          progress, self.root / "progress.json", extract, tracker, self.tracker_path)

    def test_reading_is_saved_before_the_workbook_and_reused_after_a_failed_write(self):
        img = self.image("images", "3.jpg")
        sheet, book, progress = FakeSheet(CRIME_HEADERS), FakeBook(), {}
        book.save = mock.Mock(side_effect=OSError("Excel busy"))
        ext = counting({"kind": "ok", "rows": crime_rows(2)})
        with self.assertRaises(SystemExit):
            self.run_crime([img], ext, sheet, book, progress)
        self.assertEqual(load_progress(self.root / "progress.json")["3.jpg"]["status"], "in_progress")
        rec = load_tracker(self.tracker_path)["images"][str(img.resolve())]
        self.assertEqual([rec["fields"][f]["status"] for f in ("offence", "parish", "residence")], [DONE] * 3)

        # The interrupted write is NOT skipped just because the reading is done:
        # the image is still in_progress in progress.json, so it's processed
        # again (after the manual check), from the cache, with no new reading.
        clean = FakeSheet(CRIME_HEADERS)
        ext2 = counting({"kind": "error", "message": "should not be called"})
        progress = load_progress(self.root / "progress.json")
        summary = self.run_crime([img], ext2, clean, FakeBook(), progress)
        self.assertEqual(ext2.calls, [])
        self.assertFalse(summary["stopped"])
        self.assertEqual([clean.get(r, "Crime") for r in (2, 3)], ["c0", "c1"])
        self.assertEqual(load_progress(self.root / "progress.json")["3.jpg"]["status"], "done")
        self.assertIn("field cache", self.output)

    def test_in_progress_entry_still_triggers_the_manual_check(self):
        with mock.patch("builtins.input", return_value="n"), self.assertRaises(SystemExit):
            self.quiet(process_reports.confirm_unfinished, {"3.jpg": {"status": "in_progress"}})

    def test_malformed_reading_is_an_error_and_the_run_continues(self):
        a, b = self.image("images", "3.jpg"), self.image("images", "5.jpg")
        results = iter([{"kind": "ok", "rows": []}, {"kind": "ok", "rows": crime_rows(1)}])
        sheet = FakeSheet(CRIME_HEADERS)
        self.run_crime([a, b], lambda p, on_row: next(results), sheet, FakeBook(), {})
        progress = load_progress(self.root / "progress.json")
        self.assertEqual(progress["3.jpg"]["status"], "error")
        self.assertIn("no rows", progress["3.jpg"]["message"])
        self.assertEqual(progress["5.jpg"]["status"], "done")
        self.assertEqual(sheet.get(2, "File Name"), "5.jpg")  # nothing written for the bad page
        rec = load_tracker(self.tracker_path)["images"][str(a.resolve())]
        self.assertEqual(rec["fields"]["offence"]["status"], ERROR)

    def test_conviction_fields_with_a_different_count_block_the_crime_reading(self):
        img = self.image("images", "3.jpg")
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, img, "right")
        store_fields(rec, {"occupation": [{"value": "Farmer", "status": "ok", "note": ""}] * 3}, "t")
        save_tracker(self.tracker_path, tracker)
        sheet = FakeSheet(CRIME_HEADERS)
        self.run_crime([img], counting({"kind": "ok", "rows": crime_rows(2)}), sheet, FakeBook(), {})
        self.assertEqual(load_progress(self.root / "progress.json")["3.jpg"]["status"], "error")
        self.assertEqual(sheet.writes, [])
        rec = load_tracker(self.tracker_path)["images"][str(img.resolve())]
        self.assertEqual(rec["fields"]["occupation"]["status"], DONE)  # completed field untouched


class ComplexionPipelineTest(Base):
    def setUp(self):
        super().setUp()
        headers = ["Race", "Status Notes", "File Name"]
        self.sheet = FakeSheet(headers, [{"File Name": "75.jpg", "Status Notes": "OK"}] * 2)
        self.crime = {75: {"filename": "75.jpg", "status": "done", "excel_rows": [2, 3], "rows_written": 2}}
        self.img = self.image("images_complexion", "74.jpg")

    def run_complexion(self, extract, progress=None):
        tracker = load_tracker(self.tracker_path)
        progress = {} if progress is None else progress
        summary = self.quiet(process_complexion.process_images, [self.img], self.sheet, FakeBook(),
                             self.sheet.header_map, self.crime, progress, self.root / "pc.json", extract,
                             tracker, self.tracker_path)
        return summary, load_progress(self.root / "pc.json")

    def seed_race(self, values):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.img, "left")
        store_fields(rec, {"race": [{"value": v, "status": "ok", "note": ""} for v in values]}, "export")
        save_tracker(self.tracker_path, tracker)

    def test_race_read_by_the_export_is_reused(self):
        self.seed_race(["Blk", "Griff"])
        ext = counting({"kind": "error", "message": "should not be called"})
        summary, progress = self.run_complexion(ext)
        self.assertEqual(ext.calls, [])
        self.assertEqual([self.sheet.get(r, "Race") for r in (2, 3)], ["Blk", "Griff"])
        self.assertEqual(progress["74.jpg"]["status"], "done")

    def test_conflict_keeps_the_reading_done(self):
        self.seed_race(["Blk", "Griff"])
        self.sheet.set_record(3, {"Race": "Yellow"})
        summary, progress = self.run_complexion(counting(None))
        self.assertTrue(summary["stopped"])
        self.assertEqual(progress["74.jpg"]["status"], "conflict")
        rec = load_tracker(self.tracker_path)["images"][str(self.img.resolve())]
        self.assertEqual(rec["fields"]["race"]["status"], DONE)  # extraction done; output isn't

    def test_cached_reading_with_wrong_count_stops_and_says_how_to_re_read(self):
        self.seed_race(["Blk"])
        summary, progress = self.run_complexion(counting(None))
        self.assertTrue(summary["stopped"])
        self.assertIn("came from the field cache", self.output)
        rec = load_tracker(self.tracker_path)["images"][str(self.img.resolve())]
        self.assertEqual(rec["fields"]["race"]["status"], DONE)

    def test_malformed_reading_stops_without_caching(self):
        rows = [{"row_number": 2, "complexion": "Blk", "status": "ok"}]
        summary, progress = self.run_complexion(counting({"kind": "ok", "rows": rows}))
        self.assertTrue(summary["stopped"])
        self.assertEqual(progress["74.jpg"]["status"], "error")
        self.assertEqual(self.sheet.writes, [])
        rec = load_tracker(self.tracker_path)["images"][str(self.img.resolve())]
        self.assertEqual(rec["fields"]["race"]["status"], ERROR)


class ComplexionExportTest(Base):
    def setUp(self):
        super().setUp()
        for n in ("2.jpg", "4.jpg", "6.jpg"):
            self.image("images_complexion", n)
        self.config = self.root / "config.json"
        self.config.write_text(json.dumps({"images_folder": str(self.root / "images_complexion"),
                                           "field_cache_file": str(self.tracker_path)}))
        self.out = self.root / "complexion_export.xlsx"

    def run_export(self, result, out=None):
        calls = []

        def fake(p, *a, on_row=None, **k):
            calls.append(p.name)
            return result
        argv = ["x", "--config", str(self.config), "--out", str(out or self.out)]
        with mock.patch.object(export_complexion, "call_claude_vision", side_effect=fake), \
                mock.patch.object(sys, "argv", argv):
            self.quiet(export_complexion.main)
        return calls

    def rows(self, path=None):
        return [list(r) for r in load_workbook(path or self.out).active.iter_rows(values_only=True)]

    def test_legacy_rows_are_kept_and_not_re_read(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["Image", "Complexion"])
        ws.append(["4.jpg", "Blk"])
        ws.append(["4.jpg", "Griff"])
        wb.save(self.out)
        ok = {"kind": "ok", "rows": [{"row_number": 1, "complexion": "Yellow", "status": "ok"}]}
        calls = self.run_export(ok)
        self.assertEqual(calls, ["2.jpg", "6.jpg"])
        self.assertEqual(self.rows()[1:], [["2.jpg", "Yellow"], ["4.jpg", "Blk"], ["4.jpg", "Griff"],
                                           ["6.jpg", "Yellow"]])

    def test_new_out_is_rebuilt_from_cache_without_calls(self):
        ok = {"kind": "ok", "rows": [{"row_number": 1, "complexion": "Blk", "status": "review"}]}
        self.run_export(ok)
        other = self.root / "fresh.xlsx"
        self.assertEqual(self.run_export(ok, out=other), [])
        self.assertEqual(self.rows(other), self.rows())
        self.assertEqual(load_workbook(other).active.cell(2, 2).fill.fgColor.rgb, "00FFFF00")


if __name__ == "__main__":
    unittest.main()
