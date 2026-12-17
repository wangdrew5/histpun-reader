"""Reading chosen columns on chosen scans (the Reader page's checkbox flow):
build_workbook.py --read-missing --fields ... --images ..., and the page's
"read" command. Claude is never called; a fake reading stands in."""
import io
import json
import sys
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_workbook  # noqa: E402
import test_new_workbook_and_web as W  # noqa: E402  (only its fixtures; its tests run from their own file)
import web_app  # noqa: E402


def fake_reader(asked):
    def fake(img, folder, schema, prompt, on_row=None):
        wanted = schema["properties"]["rows"]["items"]["required"][1:]
        asked.append((img.name, wanted))
        return {"kind": "ok", "rows": [{"row_number": i + 1, **{f: {"value": f"{f}{i}", "status": "ok", "note": ""}
                                                               for f in wanted}} for i in range(2)]}
    return fake


class ReadColumnsTest(W.Fixture):
    def setUp(self):
        super().setUp()
        for n in (100, 102, 104):
            self.img("L", f"{n}.jpg")
        for n in (101, 103, 105):
            self.img("R", f"{n}.jpg")

    def run_cli(self, *args, fake=None):
        argv = ["b", "--config", str(self.right_cfg), "--complexion-config", str(self.left_cfg), *args]
        boom = mock.Mock(side_effect=AssertionError("Claude must not be called"))
        with mock.patch.object(sys, "argv", argv), mock.patch.object(build_workbook, "call_claude_vision", fake or boom), \
                redirect_stdout(io.StringIO()) as out:
            build_workbook.main()
        return out.getvalue()

    def test_only_the_ticked_columns_on_the_picked_scans_in_number_order(self):
        asked = []
        out = self.root / "fresh.xlsx"
        self.run_cli("--out", str(out), "--read-missing", "--fields", "age,parish",
                     "--images", "104.jpg,100.jpg,105.jpg", fake=fake_reader(asked))
        self.assertEqual(asked, [("100.jpg", ["age"]), ("104.jpg", ["age"]), ("105.jpg", ["parish"])])
        self.assertTrue(out.exists())

    def test_saved_columns_are_skipped(self):
        self.seed(self.root / "L" / "100.jpg", "left", ["age"])
        asked = []
        text = self.run_cli("--out", str(self.root / "o.xlsx"), "--read-missing", "--fields", "age,race",
                            "--images", "100.jpg", fake=fake_reader(asked))
        self.assertEqual(asked, [("100.jpg", ["race"])])              # age is saved already
        asked.clear()
        text = self.run_cli("--out", str(self.root / "o.xlsx"), "--read-missing", "--fields", "age",
                            "--images", "100.jpg", fake=fake_reader(asked))
        self.assertEqual(asked, [])
        self.assertIn("Nothing to read here", text)

    def test_a_column_on_the_other_half_reads_nothing_there(self):
        asked = []
        self.run_cli("--out", str(self.root / "o.xlsx"), "--read-missing", "--fields", "offence",
                     "--images", "100.jpg", fake=fake_reader(asked))      # offence is on right pages
        self.assertEqual(asked, [])

    def test_bad_selections_are_refused(self):
        for args in (["--fields", "age"], ["--images", "100.jpg"],
                     ["--read-missing", "--fields", "shoe_size"], ["--read-missing", "--images", "999.jpg"]):
            with self.subTest(args=args), self.assertRaises(SystemExit):
                self.run_cli("--out", str(self.root / "o.xlsx"), *args)


class OneHalfPagesTest(W.Fixture):
    def build(self):
        from common import list_images
        from field_export import write_new_workbook
        from field_tracker import load_tracker
        from openpyxl import load_workbook
        out = self.root / "new.xlsx"
        result = write_new_workbook(load_tracker(self.cache), list_images(self.root / "L", "left"),
                                    list_images(self.root / "R", "right"), out)
        wb = load_workbook(out)
        rows = [list(r) for r in wb["Records"].iter_rows(min_row=2, values_only=True)]
        states = {(r[0] or r[1]): r[3] for r in wb["Pages"].iter_rows(min_row=2, values_only=True)}
        return result, rows, states, wb["Records"]

    def test_left_half_read_right_not_yet(self):
        self.seed(self.img("L", "6.jpg"), "left", ["birthplace"], n=3)
        self.img("R", "7.jpg")                                          # never read
        result, rows, states, ws = self.build()
        self.assertEqual(result["included"], 1)
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[0][8], "birthplace0")                    # Birthplace column
        self.assertEqual(rows[0][10], "incomplete")
        self.assertIn("right half not read yet (rows not checked against it)", rows[0][11])
        self.assertIn("not read yet: Name, Age, Race", rows[0][11])
        self.assertNotIn("Offence", rows[0][11])                       # the unread half isn't listed column by column
        self.assertEqual(rows[0][12:], ["6.jpg", "7.jpg", 1])
        self.assertEqual(ws.cell(2, 6).fill.fgColor.rgb, "00D9D9D9")    # Offence: grey, not read
        self.assertEqual(states["6.jpg"], "included (right half not read yet (rows not checked against it))")

    def test_right_half_only_and_page_without_a_left_scan(self):
        self.img("L", "8.jpg")
        self.seed(self.img("R", "9.jpg"), "right", ["offence"], n=2)
        self.seed(self.img("R", "45.jpg"), "right", ["offence"], n=1)  # no 44.jpg at all
        result, rows, states, ws = self.build()
        self.assertEqual(result["included"], 2)
        self.assertEqual([r[5] for r in rows], ["offence0", "offence1", "offence0"])
        self.assertIn("left half not read yet", rows[0][11])
        self.assertIn("no left scan for this page", rows[2][11])
        self.assertEqual(rows[2][12:], [None, "45.jpg", 1])

    def test_disagreeing_halves_and_shared_numbers_are_still_left_out(self):
        self.seed(self.img("L", "50.jpg"), "left", ["age"], n=21)
        self.seed(self.img("R", "51.jpg"), "right", ["offence"], n=22)
        self.seed(self.img("L", "60.jpg"), "left", ["age"], n=2)
        self.img("R", "61.jpg")
        self.img("R", "61_copy.jpg")                                    # two right scans numbered 61
        result, rows, states, ws = self.build()
        self.assertEqual(result["included"], 0)
        self.assertIn("row counts disagree: left 21, right 22", states["50.jpg"])
        self.assertIn("share number 61", states["60.jpg"])


class ReadCommandOnThePageTest(W.Fixture):
    def setUp(self):
        super().setUp()
        self.img("L", "100.jpg")
        self.img("R", "101.jpg")
        self.ctx = web_app.make_context(self.right_cfg, self.left_cfg, root=self.root)

    def test_read_command_argv(self):
        argv = web_app.build_argv(self.ctx, "read", {"fields": ["parish", "age"], "images": ["101.jpg", "100.jpg"],
                                                     "out": "mine.xlsx"})
        self.assertEqual(argv[0], str(self.root / "run_new_workbook.sh"))
        self.assertIn("--read-missing", argv)
        i = argv.index("--fields")
        self.assertEqual(argv[i + 1], "age,parish")                   # workbook column order
        i = argv.index("--images")
        self.assertEqual(argv[i + 1], "100.jpg,101.jpg")              # number order
        self.assertIn(str(self.root / "mine.xlsx"), argv)

    def test_read_command_refuses_bad_input(self):
        for params in ({"fields": [], "images": ["100.jpg"]}, {"fields": ["age"], "images": []},
                       {"fields": ["nope"], "images": ["100.jpg"]}, {"fields": ["age"], "images": ["../x.jpg"]},
                       {"fields": ["age"], "images": ["999.jpg"]}, {"fields": ["age"], "images": "100.jpg"},
                       {"fields": ["age"], "images": ["100.jpg"], "only": "100.jpg"}):
            with self.subTest(params=params), self.assertRaises(ValueError):
                web_app.build_argv(self.ctx, "read", params)

    def test_status_lists_read_as_the_main_command(self):
        st = web_app.build_status(self.ctx)
        primary = [c for c in st["commands"] if c["primary"]]
        self.assertEqual([c["id"] for c in primary], ["read"])
        self.assertEqual(json.loads(json.dumps(primary[0]["options"])), ["fields", "images", "out"])


if __name__ == "__main__":
    unittest.main()
