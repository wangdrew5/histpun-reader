"""Per-field tracking: the new exports, cache reuse, image identity, row
alignment, output-vs-extraction separation, and malformed readings."""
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

import field_export  # noqa: E402
from field_tracker import (  # noqa: E402
    DONE, ERROR, NOT_ON_PAGE, PENDING, TrackerError, from_crime_rows, get_record,
    load_tracker, save_tracker, store_fields, to_crime_rows,
)
from openpyxl import load_workbook  # noqa: E402
from prompts import build_field_prompt, build_field_schema  # noqa: E402

AGE_BP = ["age", "birthplace"]
AGE_BP_HEAD = ["Age", "Birthplace"]


def cell(value, status="ok", note=""):
    return {"value": value, "status": status, "note": note}


class FieldExtractor:
    """Fake extract(img, fields, on_row). pages = {image name: {field: [values]}};
    a value can be a (value, note) pair to come back as "review"."""

    def __init__(self, pages, override=None):
        self.pages, self.override, self.calls = pages, override or {}, []

    def __call__(self, img_path, fields, on_row):
        self.calls.append((img_path.name, list(fields)))
        if img_path.name in self.override:
            return self.override[img_path.name]
        page = self.pages[img_path.name]
        n = len(next(iter(page.values())))
        rows = []
        for i in range(n):
            row = {"row_number": i + 1}
            for f in fields:
                v = page[f][i]
                row[f] = cell(v[0], "review", v[1]) if isinstance(v, tuple) else cell(v)
            rows.append(row)
        return {"kind": "ok", "rows": rows}


class ExportBase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = Path(self.tmp.name)
        self.folder = root / "images_complexion"
        self.folder.mkdir()
        self.pages = {
            "2.jpg": {"age": ["29", "22"], "birthplace": ["Texas", ("", "torn")]},
            "4.jpg": {"age": ["18", "31", "40"], "birthplace": ["La.", "Miss.", "La."]},
        }
        for name in self.pages:
            (self.folder / name).write_bytes(f"scan {name}".encode())
        self.tracker_path = root / "field_cache.json"
        self.out = root / "age_birthplace_export.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def export(self, extractor, only=None, limit=None, out=None):
        with redirect_stdout(io.StringIO()) as buf:
            summary = field_export.run_field_export(
                fields=AGE_BP, headings=AGE_BP_HEAD, half="left", images_folder=self.folder,
                tracker_path=self.tracker_path, out_path=out or self.out, only=only, limit=limit,
                extract=extractor)
        self.output = buf.getvalue()
        return summary

    def tracker(self):
        return load_tracker(self.tracker_path)

    def record(self, name, folder=None):
        return self.tracker()["images"][str(((folder or self.folder) / name).resolve())]

    def rows(self, path=None):
        ws = load_workbook(path or self.out).active
        return [list(r) for r in ws.iter_rows(values_only=True)]


class AgeBirthplaceExportTest(ExportBase):
    def test_reads_both_fields_and_writes_the_export(self):
        ext = FieldExtractor(self.pages)
        self.export(ext)
        self.assertEqual(ext.calls, [("2.jpg", AGE_BP), ("4.jpg", AGE_BP)])
        rows = self.rows()
        self.assertEqual(rows[0], ["Image", "Row Number", "Age", "Birthplace", "Status", "Notes"])
        self.assertEqual(rows[1], ["2.jpg", 1, "29", "Texas", "ok", None])
        self.assertEqual(rows[2], ["2.jpg", 2, "22", None, "review", "Birthplace: torn"])
        self.assertEqual([r[0] for r in rows[1:]], ["2.jpg"] * 2 + ["4.jpg"] * 3)
        ws = load_workbook(self.out).active
        self.assertEqual(ws.cell(3, 4).fill.fgColor.rgb, "00FFFF00")  # uncertain birthplace highlighted
        self.assertNotEqual(ws.cell(3, 3).fill.fgColor.rgb, "00FFFF00")  # its age isn't

    def test_race_done_does_not_block_age_or_birthplace(self):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.folder / "2.jpg", "left")
        store_fields(rec, {"race": [cell("Blk"), cell("Griff")]}, "test")
        save_tracker(self.tracker_path, tracker)

        ext = FieldExtractor(self.pages)
        self.export(ext, only="2.jpg")
        self.assertEqual(ext.calls, [("2.jpg", AGE_BP)])
        rec = self.record("2.jpg")
        self.assertEqual([c["value"] for c in rec["fields"]["race"]["rows"]], ["Blk", "Griff"])
        self.assertEqual(rec["fields"]["age"]["status"], DONE)

    def test_age_done_birthplace_pending_reads_only_birthplace(self):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.folder / "2.jpg", "left")
        store_fields(rec, {"age": [cell("29"), cell("22")]}, "earlier run")
        save_tracker(self.tracker_path, tracker)

        ext = FieldExtractor(self.pages)
        self.export(ext, only="2.jpg")
        self.assertEqual(ext.calls, [("2.jpg", ["birthplace"])])
        self.assertEqual(self.record("2.jpg")["fields"]["age"]["source"], "earlier run")  # reused, not re-read
        self.assertEqual(self.rows()[1][:4], ["2.jpg", 1, "29", "Texas"])

    def test_all_fields_done_makes_no_call(self):
        self.export(FieldExtractor(self.pages))
        ext = FieldExtractor(self.pages)
        self.export(ext)
        self.assertEqual(ext.calls, [])
        with self.assertRaises(SystemExit):  # --only on a finished image says so
            self.export(ext, only="2.jpg")
        self.assertEqual(ext.calls, [])

    def test_new_out_is_filled_from_cache_alone(self):
        self.export(FieldExtractor(self.pages))
        other = Path(self.tmp.name) / "copy.xlsx"
        ext = FieldExtractor(self.pages)
        self.export(ext, out=other)
        self.assertEqual(ext.calls, [])
        self.assertEqual(self.rows(other), self.rows())

    def test_failed_output_save_is_retried_without_re_reading(self):
        real_save = field_export.save_workbook_atomic
        with mock.patch.object(field_export, "save_workbook_atomic", side_effect=OSError("disk full")):
            with self.assertRaises(OSError):
                self.export(FieldExtractor(self.pages), only="2.jpg")
        self.assertEqual(self.record("2.jpg")["fields"]["birthplace"]["status"], DONE)  # reading was kept
        self.assertFalse(self.out.exists())

        self.assertIs(field_export.save_workbook_atomic, real_save)
        ext = FieldExtractor(self.pages)
        self.export(ext, only="4.jpg")
        self.assertEqual(ext.calls, [("4.jpg", AGE_BP)])  # 2.jpg not read again
        self.assertEqual([r[0] for r in self.rows()[1:]], ["2.jpg"] * 2 + ["4.jpg"] * 3)

    def test_failed_save_leaves_previous_export_intact(self):
        self.export(FieldExtractor(self.pages), only="2.jpg")
        before = self.rows()
        with mock.patch("openpyxl.workbook.workbook.Workbook.save", side_effect=OSError("disk full")):
            with self.assertRaises(OSError):
                self.export(FieldExtractor(self.pages), only="4.jpg")
        self.assertEqual(self.rows(), before)
        self.assertEqual([p.name for p in Path(self.tmp.name).iterdir() if p.name.endswith(".tmp")], [])

    def test_out_of_order_only_runs_stay_ordered_and_deduplicated(self):
        self.export(FieldExtractor(self.pages), only="4.jpg")
        self.export(FieldExtractor(self.pages), only="2.jpg")
        self.export(FieldExtractor(self.pages))
        images = [(r[0], r[1]) for r in self.rows()[1:]]
        self.assertEqual(images, [("2.jpg", 1), ("2.jpg", 2), ("4.jpg", 1), ("4.jpg", 2), ("4.jpg", 3)])

    def test_limit(self):
        ext = FieldExtractor(self.pages)
        self.export(ext, limit=1)
        self.assertEqual(ext.calls, [("2.jpg", AGE_BP)])


class AlignmentAndIdentityTest(ExportBase):
    def test_row_count_disagreement_stops_and_keeps_completed_fields(self):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.folder / "2.jpg", "left")
        store_fields(rec, {"race": [cell("Blk"), cell("Griff")]}, "test")
        save_tracker(self.tracker_path, tracker)

        three_rows = {"2.jpg": {"age": ["29", "22", "30"], "birthplace": ["a", "b", "c"]}, **{
            "4.jpg": self.pages["4.jpg"]}}
        ext = FieldExtractor(three_rows)
        summary = self.export(ext)
        self.assertTrue(summary["stopped"])
        self.assertEqual(ext.calls, [("2.jpg", AGE_BP)])  # stopped before 4.jpg
        rec = self.record("2.jpg")
        self.assertEqual(rec["fields"]["race"]["status"], DONE)
        self.assertEqual(rec["row_count"], 2)
        self.assertEqual(rec["fields"]["age"]["status"], ERROR)
        self.assertIn("this reading has 3 rows", rec["fields"]["age"]["message"])
        self.assertEqual(len(rec["fields"]["age"]["rejected_reading"]), 3)  # kept as evidence
        self.assertIn("STOPPED", self.output)

    def test_changed_image_invalidates_its_readings(self):
        self.export(FieldExtractor(self.pages))
        (self.folder / "2.jpg").write_bytes(b"a re-photographed scan")
        ext = FieldExtractor(self.pages)
        self.export(ext)
        self.assertEqual(ext.calls, [("2.jpg", AGE_BP)])
        rec = self.record("2.jpg")
        self.assertEqual(len(rec["superseded"]), 1)
        self.assertEqual(rec["superseded"][0]["fields"]["age"]["status"], DONE)
        self.assertIn("image file changed", self.output)

    def test_changed_image_drops_out_of_export_until_re_read(self):
        self.export(FieldExtractor(self.pages))
        (self.folder / "2.jpg").write_bytes(b"replacement")
        self.export(FieldExtractor(self.pages, override={"2.jpg": {"kind": "error", "message": "x"}}))
        self.assertEqual({r[0] for r in self.rows()[1:]}, {"4.jpg"})

    def test_same_basename_in_two_folders_are_separate_images(self):
        other = Path(self.tmp.name) / "other_batch"
        other.mkdir()
        (other / "2.jpg").write_bytes(b"a different page")
        tracker = load_tracker(self.tracker_path)
        a, _ = get_record(tracker, self.folder / "2.jpg", "left")
        b, _ = get_record(tracker, other / "2.jpg", "left")
        store_fields(a, {"age": [cell("29"), cell("22")]}, "test")
        self.assertIsNot(a, b)
        self.assertEqual(b["fields"]["age"]["status"], PENDING)
        self.assertEqual(len(tracker["images"]), 2)

    def test_fields_not_on_this_half_are_marked_absent_and_refused(self):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.folder / "2.jpg", "left")
        self.assertEqual(rec["fields"]["occupation"]["status"], NOT_ON_PAGE)
        self.assertEqual(rec["fields"]["age"]["status"], PENDING)
        with self.assertRaises(TrackerError):
            field_export.needed_fields(rec, ["occupation"])
        with self.assertRaises(TrackerError):  # same file can't be both halves
            get_record(tracker, self.folder / "2.jpg", "right")


class MalformedReadingTest(ExportBase):
    def run_with(self, bad):
        ext = FieldExtractor(self.pages, override={"2.jpg": bad})
        self.export(ext)
        return self.record("2.jpg")["fields"]

    def test_empty_reading_is_an_error(self):
        f = self.run_with({"kind": "ok", "rows": []})
        self.assertEqual(f["age"]["status"], ERROR)
        self.assertIn("no rows", f["age"]["message"])

    def test_bad_row_numbers_are_an_error(self):
        rows = [{"row_number": 1, "age": cell("1"), "birthplace": cell("x")},
                {"row_number": 3, "age": cell("2"), "birthplace": cell("y")}]
        f = self.run_with({"kind": "ok", "rows": rows})
        self.assertEqual(f["birthplace"]["status"], ERROR)
        self.assertIn("1..2 in order", f["birthplace"]["message"])

    def test_missing_field_or_bad_status_is_an_error(self):
        self.assertEqual(self.run_with({"kind": "ok", "rows": [{"row_number": 1, "age": cell("1")}]})
                         ["age"]["status"], ERROR)

    def test_bad_status(self):
        rows = [{"row_number": 1, "age": cell("1", status="maybe"), "birthplace": cell("x")}]
        self.assertEqual(self.run_with({"kind": "ok", "rows": rows})["age"]["status"], ERROR)

    def test_retry_after_error_keeps_other_fields(self):
        tracker = load_tracker(self.tracker_path)
        rec, _ = get_record(tracker, self.folder / "2.jpg", "left")
        store_fields(rec, {"age": [cell("29"), cell("22")]}, "kept")
        save_tracker(self.tracker_path, tracker)
        self.export(FieldExtractor(self.pages, override={"2.jpg": {"kind": "error", "message": "x"}}), only="2.jpg")
        self.assertEqual(self.record("2.jpg")["fields"]["birthplace"]["status"], ERROR)
        ext = FieldExtractor(self.pages)
        self.export(ext, only="2.jpg")
        self.assertEqual(ext.calls, [("2.jpg", ["birthplace"])])
        fields = self.record("2.jpg")["fields"]
        self.assertEqual(fields["age"]["source"], "kept")
        self.assertEqual(fields["birthplace"]["status"], DONE)

    def test_two_errors_in_a_row_stop(self):
        self.pages["6.jpg"] = self.pages["2.jpg"]
        (self.folder / "6.jpg").write_bytes(b"six")
        err = {"kind": "error", "message": "x"}
        ext = FieldExtractor(self.pages, override={"2.jpg": err, "4.jpg": err})
        summary = self.export(ext)
        self.assertTrue(summary["stopped"])
        self.assertEqual([c[0] for c in ext.calls], ["2.jpg", "4.jpg"])

    def test_rate_limit_leaves_fields_pending(self):
        ext = FieldExtractor(self.pages, override={"2.jpg": {"kind": "rate_limit", "message": "resets 9pm"}})
        summary = self.export(ext)
        self.assertTrue(summary["stopped"])
        self.assertEqual(self.record("2.jpg")["fields"]["age"]["status"], PENDING)


class ConversionAndPromptTest(unittest.TestCase):
    def test_crime_rows_round_trip_through_the_cache(self):
        rows = [{"row_number": 1, "crime": "Larceny", "parish": "Allen", "home_address": "Alexandria",
                 "status": "ok", "notes": ""},
                {"row_number": 2, "crime": "", "parish": "", "home_address": "Moreland",
                 "status": "review", "notes": "offence smudged"}]
        with tempfile.TemporaryDirectory() as d:
            img = Path(d) / "1.jpg"
            img.write_bytes(b"x")
            tracker = load_tracker(Path(d) / "c.json")
            rec, _ = get_record(tracker, img, "right")
            store_fields(rec, from_crime_rows(rows), "t")
            self.assertEqual(to_crime_rows(rec), rows)

    def test_time_of_conviction_prompt_names_the_exact_column(self):
        prompt = build_field_prompt(["time_of_conviction"], "right")
        self.assertIn('"TIME OF CONVICTION"', prompt)
        self.assertIn("Term of Imprisonment", prompt)  # named only to say it's NOT this column
        self.assertIn("{image_path}", prompt)
        prompt.format(image_path="/x.jpg")  # no stray braces
        schema = build_field_schema(["occupation", "when_received"])
        self.assertEqual(schema["properties"]["rows"]["items"]["required"],
                         ["row_number", "occupation", "when_received"])

    def test_birthplace_prompt_excludes_parents_columns(self):
        prompt = build_field_prompt(["birthplace"], "left")
        self.assertIn("not \"Birthplace of Father\"", prompt)
        self.assertNotIn("age:", prompt)  # only the requested field is asked for


class ConvictionExportTest(unittest.TestCase):
    def test_conviction_columns_on_right_halves(self):
        with tempfile.TemporaryDirectory() as d:
            folder = Path(d) / "images"
            folder.mkdir()
            (folder / "101.jpg").write_bytes(b"r")
            fields = ["occupation", "time_of_conviction", "when_received"]
            ext = FieldExtractor({"101.jpg": {"occupation": ["Farmer", "Laborer"],
                                              "time_of_conviction": ["June 18/1913", "June 18/1913"],
                                              "when_received": ["June 22/1913", ""]}})
            out = Path(d) / "conviction_export.xlsx"
            with redirect_stdout(io.StringIO()):
                field_export.run_field_export(
                    fields=fields, headings=["Occupation", "Time of Conviction", "When Received"],
                    half="right", images_folder=folder, tracker_path=Path(d) / "c.json", out_path=out,
                    extract=ext)
            rows = [list(r) for r in load_workbook(out).active.iter_rows(values_only=True)]
            self.assertEqual(rows[0], ["Image", "Row Number", "Occupation", "Time of Conviction",
                                       "When Received", "Status", "Notes"])
            self.assertEqual(rows[2], ["101.jpg", 2, "Laborer", "June 18/1913", None, "ok", None])
            tracker = json.loads((Path(d) / "c.json").read_text())
            rec = next(iter(tracker["images"].values()))
            self.assertEqual(rec["fields"]["offence"]["status"], PENDING)  # not touched by this command
            self.assertEqual(rec["fields"]["age"]["status"], NOT_ON_PAGE)


if __name__ == "__main__":
    unittest.main()
