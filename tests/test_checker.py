"""Histpun Checker tests: a fake `claude` on PATH, temporary scans and
temporary workbooks. Nothing contacts Claude, opens Excel, or reads the real
workbook, scans or caches.

Every test that writes an annotated copy also checks that no value or
formula changed (the Checker verifies this itself too).
"""
import csv
import datetime as dt
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.formatting.rule import CellIsRule  # noqa: E402
from openpyxl.styles import PatternFill  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

import checker  # noqa: E402,F401
from checker import cli  # noqa: E402
from checker.normalize import compare, compare_date_part, parse_date, strip_counters  # noqa: E402

FAKE = ROOT / "tests" / "fake_claude_checker.py"
HEADERS = ["Name", "Age", "Imprisonment Day", "Imprisonment Month", "Imprisonment Year", "Imprisonment Place",
           "Birthplace", "Race", "Crime", "Parish", "Home Address", "Status Notes", "File Name", "Check"]
COL = {h: i + 1 for i, h in enumerate(HEADERS)}
DITTO = '"'

# What the register "really" says (two ledger pages, five people each).
PAGE1 = [
    dict(name="Smith, John", age="21", race="Blk", birthplace="La", toc="Oct 19/1912", offence="Burglary",
         parish="Orleans", residence="New Orleans"),
    dict(name="Brown, Will", age="30", race="Griff", birthplace="Miss", toc={"raw": DITTO, "ditto": True, "value": "Oct 19/1912"},
         offence="Larceny", parish={"raw": DITTO, "ditto": True, "value": "Orleans"}, residence="Algiers"),
    dict(name="Jones, Sam", age="17", race="Fair", birthplace="Tex", toc="Oct 21/1912", offence="Murder",
         parish="Caddo", residence="Shreveport"),
    dict(name="Green, Ed", age="45", race="Dk Griff", birthplace="Ala", toc="Nov 2/1912",
         offence={"raw": "Burglary (2nd)", "value": "Burglary"}, parish="Caddo", residence="Mooringsport"),
    dict(name="White, Tom", age="25", race="Ruddy", birthplace="Ga", toc="Nov 3/1912", offence="Forgery",
         parish="Rapides", residence="Alexandria"),
]
PAGE2 = [
    dict(name="Lewis, Henry", age="19", race="Yellow", birthplace="La", toc="Dec 1/1912", offence="Robbery",
         parish="Iberia", residence="New Iberia"),
    dict(name="Hall, Creery", age="33", race="Sallow", birthplace="Ark", toc="Dec 4/1912", offence="Arson",
         parish="Ouachita", residence="Monroe"),
    dict(name="Turner, Levy", age="28", race="Lgt Griff", birthplace="S C", toc="Dec 9/1912", offence="Manslaughter",
         parish="Morehouse", residence="Oak Ridge"),
    dict(name="Bell, Wesley", age="52", race="Fair", birthplace="Ohio", toc="Dec 11/1912", offence="Embezzlement",
         parish="Calcasieu", residence="Lake Charles"),
    dict(name="Flowers, Alex", age="16", race="Blk", birthplace="Tenn", toc="Dec 12/1912", offence="Bigamy",
         parish="Webster", residence="Minden"),
]
LEFT_F = ["name", "age", "race", "birthplace"]
RIGHT_F = ["toc", "offence", "parish", "residence"]
FIELD_KEY = {"toc": "time_of_conviction"}


def value_of(spec):
    return spec if isinstance(spec, str) else spec.get("value", "")


def sheet_row(person, full_date=False):
    """Spreadsheet values for a person, following the sheet's conventions."""
    last, first = value_of(person["name"]).split(", ")
    y, m, d = parse_date(value_of(person["toc"]))
    month = ["", "Jan", "Feb", "Mar", "Apr", "May", "June", "July", "Aug", "Sept", "Oct", "Nov", "Dec"][m]
    return {
        "Name": f"{first} {last}", "Age": int(value_of(person["age"])),
        "Imprisonment Day": dt.datetime(y, m, d) if full_date else d,
        "Imprisonment Month": None if full_date else month, "Imprisonment Year": None if full_date else y,
        "Imprisonment Place": "West Feliciana, Louisiana, United States",
        "Birthplace": value_of(person["birthplace"]), "Race": value_of(person["race"]),
        "Crime": value_of(person["offence"]), "Parish": value_of(person["parish"]),
        "Home Address": value_of(person["residence"]), "Status Notes": "OK",
    }


def default_rows():
    return [sheet_row(p) for p in PAGE1] + [sheet_row(p, full_date=True) for p in PAGE2]


def make_workbook(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(HEADERS)
    for i, r in enumerate(rows):
        ws.append([r.get(h) for h in HEADERS[:-1]] + [f"=B{i + 2}+1"])
    ws["I3"].fill = PatternFill("solid", fgColor="FF0000")   # a checked cell that already has a fill
    ws["L4"].fill = PatternFill("solid", fgColor="FF0000")   # an unchecked cell with a fill
    ws.conditional_formatting.add("J2:J20", CellIsRule(operator="equal", formula=['"zzz"'],
                                                       fill=PatternFill("solid", fgColor="00FF00")))
    wb.save(path)


def fixture_pages(page1=PAGE1, page2=PAGE2, pn=("50", "50", "51", "51")):
    def side(people, fields):
        return [{FIELD_KEY.get(f, f): p[f] for f in fields} for p in people]
    return {
        "100": {"page_number": {"value": pn[0], "legibility": "clear"}, "rows": side(page1, LEFT_F)},
        "101": {"page_number": {"value": pn[1], "legibility": "clear"}, "rows": side(page1, RIGHT_F)},
        "102": {"page_number": {"value": pn[2], "legibility": "clear"}, "rows": side(page2, LEFT_F)},
        "103": {"page_number": {"value": pn[3], "legibility": "clear"}, "rows": side(page2, RIGHT_F)},
    }


class Env:
    def __init__(self, rows=None, pages=None, fail=None):
        self.dir = Path(tempfile.mkdtemp(prefix="checker-test-"))
        self.left, self.right = self.dir / "left", self.dir / "right"
        self.left.mkdir()
        self.right.mkdir()
        for n in (100, 102):
            self.image(self.left / f"{n}.jpg", n)
        for n in (101, 103):
            self.image(self.right / f"{n}.jpg", n)
        self.book = self.dir / "book.xlsx"
        make_workbook(self.book, rows or default_rows())
        self.bin = self.dir / "bin"
        self.bin.mkdir()
        # A /bin/sh wrapper: a "#!" line can't hold the venv path (it has a
        # space), and an unusable fake would let the OS fall through to the
        # REAL claude further down PATH. run() also calls it by absolute path.
        self.fake = self.bin / "claude"
        self.fake.write_text(f'#!/bin/sh\nexec "{sys.executable}" "{FAKE}" "$@"\n')
        self.fake.chmod(0o755)
        self.fixture = self.dir / "fixture.json"
        self.set_fixture(pages or fixture_pages(), fail)
        self.log = self.dir / "calls.log"
        self.config = self.dir / "config.json"
        self.config.write_text(json.dumps({
            "left_images_folder": str(self.left), "right_images_folder": str(self.right),
            "spreadsheet": str(self.book), "cache_dir": str(self.dir / "cache"),
            "output_dir": str(self.dir / "out"), "backup_dir": str(self.dir / "backups"),
        }))
        self.output = []

    def image(self, path, seed):
        im = Image.new("RGB", (600, 800), "white")
        ImageDraw.Draw(im).text((20, 20 + seed % 50), f"scan {seed}", fill="black")
        im.save(path, quality=90)

    def set_fixture(self, pages, fail=None):
        self.fixture.write_text(json.dumps({"pages": pages, "fail": fail or []}))

    def run(self, *args, before_write=None):
        env = {"PATH": f"{self.bin}{os.pathsep}{os.environ['PATH']}", "CHECKER_FAKE_FIXTURE": str(self.fixture),
               "CHECKER_FAKE_LOG": str(self.log), "CHECKER_FAKE_STATE": str(self.dir / "fake_state.json"),
               "CHECKER_FAKE_PYPATH": str(ROOT)}
        self.output = []
        import claude_cli
        real_build = claude_cli.build_cli_cmd

        def build(*a, **kw):
            cmd = real_build(*a, **kw)
            assert cmd[0] == "claude"
            return [str(self.fake), *cmd[1:]]

        with mock.patch.dict(os.environ, env), mock.patch.object(claude_cli, "build_cli_cmd", build):
            code = cli.main(["--config", str(self.config), *args], out=self.output.append,
                            before_write=before_write)
        return code

    def calls(self):
        if not self.log.exists():
            return []
        return [json.loads(line) for line in self.log.read_text().splitlines()]

    def outputs(self):
        return sorted((self.dir / "out").glob("*.xlsx"))

    def latest(self):
        out = self.outputs()
        return out[-1] if out else None

    def report_rows(self):
        csvs = sorted((self.dir / "out").glob("*.audit.csv"))
        with open(csvs[-1]) as f:
            return list(csv.DictReader(f))

    def colors(self):
        return {r["cell"]: r["color"] for r in self.report_rows()}

    def cleanup(self):
        shutil.rmtree(self.dir, ignore_errors=True)


def fill_of(ws, ref):
    f = ws[ref].fill
    return str(f.fgColor.rgb)[-6:].upper() if f.fill_type == "solid" else None


class CheckerTestCase(unittest.TestCase):
    def make_env(self, **kw):
        env = Env(**kw)
        self.addCleanup(env.cleanup)
        return env

    def assert_contents_identical(self, src, out):
        a, b = load_workbook(src), load_workbook(out)
        for sa, sb in zip(a.worksheets, b.worksheets):
            self.assertEqual(sa.max_row, sb.max_row)
            for r in range(1, max(sa.max_row, sb.max_row) + 1):
                for c in range(1, max(sa.max_column, sb.max_column) + 1):
                    self.assertEqual(sa.cell(r, c).value, sb.cell(r, c).value, f"{sa.title} r{r} c{c}")


class NormalizeTest(unittest.TestCase):
    def test_conventions(self):
        self.assertEqual(compare("name", "John Smith", "Smith, John"), "equivalent")
        self.assertEqual(compare("offence", "Burglary and Larceny", "Burglary(2) and Larceny(1)"), "equivalent")
        self.assertEqual(compare("offence", "Burglary & Larceny", "Burglary and Larceny"), "equivalent")
        self.assertEqual(compare("text", "E.B.Rouge", "E. B. Rouge"), "equivalent")
        self.assertEqual(compare("text", "Louisiana", "La."), "abbreviation")
        self.assertEqual(compare("text", "South Carolina", "S C"), "abbreviation")
        self.assertEqual(compare("text", "Griffe", "Griff"), "abbreviation")
        self.assertEqual(compare("age", 21.0, "21"), "exact")
        self.assertEqual(compare("age", 21, "22"), "mismatch")
        self.assertEqual(compare("date", dt.datetime(1912, 6, 10), "June 10/1912"), "equivalent")
        self.assertEqual(compare("date", dt.datetime(1912, 6, 10), "June 10/12"), "equivalent")
        self.assertEqual(compare("date", dt.datetime(1912, 6, 10), "Oct 10/1912"), "mismatch")
        self.assertEqual(compare("text", None, "Orleans"), "sheet_blank")
        self.assertEqual(compare("text", "Larceny", "Burglary and Larceny"), "mismatch")
        self.assertEqual(strip_counters("Larceny of property Value $25.00"), "Larceny of property Value $25.00")

    def test_counts_and_sentences_are_left_out_of_offence(self):
        for written in ("Burglary 2 counts 6 years each", "Burglary (2 counts)", "Burglary on two counts",
                        "Burglary, 3 cts., 1 yr. 6 mos. each", "Burglary - life", "Burglary 5 years consecutive",
                        "Burglary (2nd) 2 counts 1 year each"):
            self.assertEqual(compare("offence", "Burglary", written), "equivalent", written)
        self.assertEqual(compare("offence", "Burglary & Larceny", "Burglary - 18 Months & Larceny - 6 Months"),
                         "equivalent")
        self.assertEqual(compare("offence", "Burglary and Larceny", "Burglary (18) Months & Larceny (6) Months"),
                         "equivalent")
        self.assertEqual(compare("offence", "Larceny", "Burglary 2 counts 6 years each"), "mismatch")
        self.assertEqual(compare("offence", "Larceny", "Burglary and Larceny 2 counts"), "mismatch")
        # ages, acts and years are part of the offence and stay
        for kept in ("Carnal knowledge of unmarried female between age 12 and 18 years",
                     "Permitting female under 18 years of age to enter assignation house",
                     "Violating Act 9 of 1912", "Shooting at", "Larceny of property Value $25.00"):
            self.assertEqual(strip_counters(kept), kept)
        self.assertEqual(compare("offence", "Violating Act 9 of 1912", "Violating Act 9 of 1890"), "mismatch")

    def test_date_parts(self):
        self.assertEqual(compare_date_part(19, "Oct 19/1912", 0), "equivalent")
        self.assertEqual(compare_date_part("Oct", "Oct 19/1912", 1), "equivalent")
        self.assertEqual(compare_date_part(1912, "Oct 19/1912", 2), "equivalent")
        self.assertEqual(compare_date_part(18, "Oct 19/1912", 0), "mismatch")
        self.assertEqual(compare_date_part(None, "Oct 19/1912", 0), "sheet_blank")


class ReaderCompatibilityTest(unittest.TestCase):
    def test_reader_command_is_unchanged(self):
        import claude_cli
        cmd = claude_cli.build_cli_cmd("P", {"a": 1}, Path("/imgs"))
        self.assertEqual(cmd, [
            "claude", "-p", "P", "--output-format", "stream-json", "--include-partial-messages", "--verbose",
            "--json-schema", '{"a": 1}', "--allowedTools", "Read", "--add-dir", "/imgs",
            str(claude_cli.RESIZE_CACHE_DIR), "--no-session-persistence", "--strict-mcp-config",
            "--disable-slash-commands", "--effort", "low", "--exclude-dynamic-system-prompt-sections"])

    def test_checker_command_adds_model_effort_and_crop_dir(self):
        import claude_cli
        cmd = claude_cli.build_cli_cmd("P", {}, Path("/imgs"), model="claude-opus-5-5", effort="medium",
                                       extra_dirs=[Path("/cache")])
        self.assertEqual(cmd[cmd.index("--model") + 1], "claude-opus-5-5")
        self.assertEqual(cmd[cmd.index("--effort") + 1], "medium")
        self.assertIn("/cache", cmd)

    def test_checker_never_uses_reader_caches_mappings_or_prompts(self):
        import ast
        reader_only = {"prompts", "field_export", "process_reports", "process_complexion", "export_complexion",
                       "export_age_birthplace", "export_conviction", "build_workbook", "migrate_tracking",
                       "excel_sheet", "web_app"}
        for path in (ROOT / "checker").glob("*.py"):
            tree = ast.parse(path.read_text())
            docstrings = {id(n.body[0].value) for n in ast.walk(tree)
                          if isinstance(n, (ast.Module, ast.FunctionDef, ast.ClassDef)) and n.body
                          and isinstance(n.body[0], ast.Expr) and isinstance(n.body[0].value, ast.Constant)}
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    names = {a.name.split(".")[0] for a in node.names}
                elif isinstance(node, ast.ImportFrom) and node.module:
                    names = {node.module.split(".")[0]}
                else:
                    names = set()
                self.assertEqual(names & reader_only, set(), path.name)
                if isinstance(node, ast.Constant) and isinstance(node.value, str) and id(node) not in docstrings:
                    for name in ("field_cache.json", "progress.json", "progress_complexion.json", ".resize_cache"):
                        self.assertNotIn(name, node.value, f"{path.name} refers to {name}")


class CorrectSheetTest(CheckerTestCase):
    def test_all_blue_and_only_fills_change(self):
        env = self.make_env()
        before = env.book.read_bytes()
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        self.assertEqual(env.book.read_bytes(), before, "the original must never be modified")
        out = env.latest()
        self.assertIsNotNone(out)
        self.assert_contents_identical(env.book, out)
        colors = env.colors()
        # 5 rows x (4 left + 3 date parts + 3) + 5 rows x (4 left + 1 full date + 3)
        self.assertEqual(len(colors), 90)
        self.assertEqual(set(colors.values()), {"blue"}, [r for r in env.report_rows() if r["color"] != "blue"])
        ws, src = load_workbook(out).active, load_workbook(env.book).active
        self.assertEqual(fill_of(ws, "A2"), "9BC2E6")
        self.assertEqual(fill_of(ws, "C2"), "9BC2E6")                # Day of a split date
        self.assertEqual(fill_of(ws, "C7"), "9BC2E6")                # whole date in the Day cell
        self.assertIsNone(fill_of(ws, "D7"))                         # blank Month next to a whole date: unchecked
        self.assertEqual(fill_of(ws, "L4"), "FF0000")                # unrelated existing fill kept
        for ref in ("F2", "L2", "M2", "N2", "A1"):                  # unchecked columns and the header
            self.assertEqual(fill_of(ws, ref), fill_of(src, ref))
        self.assertEqual(ws["N2"].value, "=B2+1")                    # formula kept as a formula
        self.assertEqual(len(ws.conditional_formatting), 1)
        rows = {r["cell"]: r for r in env.report_rows()}
        self.assertEqual(rows["I3"]["original_fill"], "solid:00FF0000")
        self.assertTrue(rows["J2"]["conditional_formatting"])
        self.assertIn("confirmed (page 50", next((env.dir / "out").glob("*.audit.md")).read_text())
        passes = [c["pass"] for c in env.calls()]
        self.assertEqual(passes.count("page"), 4)
        self.assertEqual(passes.count("strips"), 4)
        self.assertEqual(passes.count("adjudicate"), 0)
        self.assertTrue(all(c["model"] == "claude-opus-5-5" for c in env.calls()))


class ErrorsTest(CheckerTestCase):
    def test_red_yellow_and_conventions(self):
        rows = default_rows()
        rows[1]["Name"] = "Bill Brown"            # clearly wrong
        rows[2]["Age"] = None                     # missing
        rows[4]["Birthplace"] = "Georgia"         # register writes "Ga"
        rows[5]["Crime"] = "Larceny"              # readings say Robbery, adjudication disputes
        page1 = [dict(p) for p in PAGE1]
        page1[3]["race"] = {"value": "Dk Griff", "legibility": "uncertain", "alternatives": ["Lt Griff"]}
        page1[0]["residence"] = {"value": "New Orleans", "p2": {"value": "New Orleana"}}
        page2 = [dict(p) for p in PAGE2]
        page2[0]["offence"] = {"value": "Robbery", "adj": {"value": "Larceny"}}
        env = self.make_env(rows=rows, pages=fixture_pages(page1, page2))
        self.assertEqual(env.run("--include-blank"), 0, "\n".join(env.output))
        self.assert_contents_identical(env.book, env.latest())
        rows_by = {r["cell"]: r for r in env.report_rows()}
        self.assertEqual(rows_by["A3"]["color"], "red")
        self.assertEqual(rows_by["A3"]["reason"], "mismatch_confirmed")
        self.assertEqual(rows_by["A3"]["suggested_correction"], "Brown, Will")
        self.assertEqual(rows_by["B4"]["color"], "red")
        self.assertEqual(rows_by["B4"]["reason"], "missing_confirmed")
        self.assertEqual(rows_by["B4"]["suggested_correction"], "17")
        self.assertEqual(rows_by["H5"]["color"], "yellow")
        self.assertEqual(rows_by["H5"]["reason"], "uncertain_handwriting")
        self.assertEqual(rows_by["G6"]["color"], "yellow")
        self.assertEqual(rows_by["G6"]["reason"], "abbreviation_difference")
        self.assertEqual(rows_by["G6"]["suggested_correction"], "Ga")
        self.assertEqual(rows_by["K2"]["reason"], "readings_disagree")
        self.assertEqual(rows_by["I7"]["color"], "yellow")
        self.assertEqual(rows_by["I7"]["reason"], "mismatch_disputed")
        # conventions: resolved dittos and omitted counter are BLUE
        for ref in ("C3", "D3", "E3", "J3", "I5"):
            self.assertEqual(rows_by[ref]["color"], "blue", rows_by[ref])
        ws = load_workbook(env.latest()).active
        self.assertEqual(fill_of(ws, "A3"), "FF8B8B")
        self.assertEqual(fill_of(ws, "H5"), "FFE699")
        self.assertEqual(ws["A3"].value, "Bill Brown")           # never corrected in the sheet
        self.assertIsNone(ws["B4"].value)
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("Brown, Will", md)

    def test_offence_with_counts_and_sentence_is_blue(self):
        page2 = [dict(p) for p in PAGE2]
        page2[0]["offence"] = {"raw": "Robbery 2 counts 6 years each", "value": "Robbery 2 counts 6 years each"}
        page2[1]["offence"] = {"raw": "Arson 2 counts 6 years each", "value": "Arson 2 counts 6 years each"}
        rows = default_rows()
        rows[6]["Crime"] = "Arson 2 counts 6 years each"   # also fine the other way round
        env = self.make_env(rows=rows, pages=fixture_pages([dict(p) for p in PAGE1], page2))
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        colors = env.colors()
        self.assertEqual((colors["I7"], colors["I8"]), ("blue", "blue"))

    def test_skip_names_leaves_name_column_alone(self):
        rows = default_rows()
        rows[1]["Name"] = "Bill Brown"            # wrong, but names are switched off
        rows[1]["Age"] = 99                       # wrong, still checked
        env = self.make_env(rows=rows)
        self.assertEqual(env.run("--skip-names"), 0, "\n".join(env.output))
        self.assert_contents_identical(env.book, env.latest())
        first_calls = len(env.calls())
        colors = env.colors()
        self.assertFalse([c for c in colors if c.startswith("A")], colors)   # no Name cell checked
        self.assertEqual(colors["B3"], "red")
        ws = load_workbook(env.latest()).active
        self.assertIsNone(fill_of(ws, "A3"))
        self.assertTrue(any("Names are not checked" in line for line in env.output))
        md = sorted((env.dir / "out").glob("*.audit.md"))[-1].read_text()
        self.assertIn("Names: not checked this run", md)
        # Switching names back on reuses every reading: only the name
        # adjudication is new, and A3 is red as usual.
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        new = env.calls()[first_calls:]
        self.assertTrue(all(c.get("pass") not in ("page", "strips") for c in new), new)
        self.assertEqual(env.colors()["A3"], "red")
        self.assertEqual(env.colors()["B3"], "red")

    def test_abbreviation_convention_can_be_accepted(self):
        rows = default_rows()
        rows[4]["Birthplace"] = "Georgia"
        env = self.make_env(rows=rows)
        cfg = json.loads(env.config.read_text())
        cfg["conventions"] = {"accept_abbreviation_expansion": True}
        env.config.write_text(json.dumps(cfg))
        env.run()
        self.assertEqual(env.colors()["G6"], "blue")


class PartialAdjudicationTest(CheckerTestCase):
    TARGETS = [{"id": "t1", "candidates": [{"label": "A", "text": "x"}, {"label": "B", "text": "y"}]},
               {"id": "t2", "candidates": [{"label": "A", "text": "p"}, {"label": "B", "text": "q"}]}]

    @staticmethod
    def row(tid, labels, legibility="clear"):
        return {"target_id": tid, "transcription": "x", "legibility": legibility, "note": "",
                "candidates": [{"label": l, "verdict": "consistent", "evidence": "e"} for l in labels]}

    def test_incomplete_target_is_left_out_not_the_batch(self):
        from checker import vision
        out, problems = vision.parse_adjudication({"rows": [self.row("t1", ["A"]), self.row("t2", ["A", "B"])]},
                                                  self.TARGETS)
        self.assertEqual(list(out), ["t2"])
        self.assertEqual(problems, ["target t1: no usable verdict for candidate(s) B"])

    def test_label_and_case_variants_are_accepted(self):
        from checker import vision
        r1 = self.row("t1", ["Candidate A", "b:"], legibility="Clear")
        r1["candidates"][1]["verdict"] = "Inconsistent"
        out, problems = vision.parse_adjudication({"rows": [r1, self.row("t2", ['"A"', " B "])]}, self.TARGETS)
        self.assertEqual(problems, [])
        self.assertEqual(out["t1"]["verdicts"]["B"]["verdict"], "inconsistent")
        self.assertEqual(out["t1"]["legibility"], "clear")

    def test_candidate_text_used_as_label(self):
        from checker import vision
        targets = [{"id": "t1", "candidates": [{"label": "A", "text": "Miss."}, {"label": "B", "text": "Ark."},
                                               {"label": "C", "text": ""}]}]
        out, problems = vision.parse_adjudication(
            {"rows": [self.row("t1", ["Miss.", 'B: "Ark."', "C"])]}, targets)
        self.assertEqual(problems, [])
        self.assertEqual(sorted(out["t1"]["verdicts"]), ["A", "B", "C"])

    def test_duplicate_row_does_not_undo_a_good_one(self):
        from checker import vision
        out, problems = vision.parse_adjudication(
            {"rows": [self.row("t1", ["A", "B"]), self.row("t1", ["A"]), self.row("t2", ["A", "B"])]}, self.TARGETS)
        self.assertEqual((sorted(out), problems), (["t1", "t2"], []))

    def test_nothing_usable_is_still_an_error(self):
        from checker import vision
        with self.assertRaises(vision.BadReply):
            vision.parse_adjudication({"rows": [self.row("t1", ["A"])]}, self.TARGETS)

    def test_end_to_end_keeps_the_rest_and_saves_the_reply(self):
        rows = default_rows()
        rows[5]["Crime"] = "Larceny"               # disputed by adjudication
        rows[6]["Crime"] = "Theft"                 # register says Arson; this target's reply is incomplete
        page2 = [dict(p) for p in PAGE2]
        page2[0]["offence"] = {"value": "Robbery", "adj": {"value": "Larceny"}}
        page2[1]["offence"] = {"value": "Arson", "adj_drop_verdicts": True}
        env = self.make_env(rows=rows, pages=fixture_pages([dict(p) for p in PAGE1], page2))
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        rows_by = {r["cell"]: r for r in env.report_rows()}
        self.assertEqual(rows_by["I7"]["reason"], "mismatch_disputed")        # kept from the same reply
        self.assertEqual(rows_by["I8"]["color"], "yellow")
        self.assertEqual(rows_by["I8"]["reason"], "mismatch_unadjudicated")
        self.assertTrue(any("adjudication kept 1 of 2 cells" in line for line in env.output), env.output)
        saved = list((env.dir / "cache" / "bad_replies").glob("*.json"))
        self.assertEqual(len(saved), 1)
        self.assertIn("no usable verdict", json.loads(saved[0].read_text())["problem"])


class DittoTest(CheckerTestCase):
    MISSED = {"raw": "", "value": "", "ditto": False}       # the whole-page reading saw a blank cell

    def test_adopt_missed_dittos(self):
        from checker.verdict import adopt_missed_dittos
        blank = {"raw": "", "value": "", "ditto": False, "legibility": "blank", "alternatives": []}
        mark = {"raw": DITTO, "value": "Orleans", "ditto": True, "legibility": "clear", "alternatives": []}
        word = {"raw": "Caddo", "value": "Caddo", "ditto": False, "legibility": "clear", "alternatives": []}
        out = adopt_missed_dittos([word, blank], [word, mark])
        self.assertTrue(out[1]["ditto"])
        self.assertEqual(out[1]["value"], "")                 # resolved later from pass 1's own row above
        self.assertEqual(adopt_missed_dittos([blank, blank], [mark, mark])[0], blank)        # first row
        self.assertEqual(adopt_missed_dittos([word, word], [word, mark])[1], word)            # pass 1 read a value
        self.assertEqual(adopt_missed_dittos([word, mark], [word, blank])[1], mark)           # only pass 1 sees it
        unsure = {**mark, "legibility": "uncertain"}
        self.assertEqual(adopt_missed_dittos([word, blank], [word, unsure])[1], blank)       # mark not clear

    def test_ditto_missed_by_page_reading(self):
        rows = default_rows()
        rows[3]["Home Address"] = "Mooringsport"              # register: ditto of Shreveport -> wrong
        page1 = [dict(p) for p in PAGE1]
        page1[1]["parish"] = {**PAGE1[1]["parish"], "p1": self.MISSED}
        page1[3]["residence"] = {"raw": DITTO, "ditto": True, "value": "Shreveport", "p1": self.MISSED}
        env = self.make_env(rows=rows, pages=fixture_pages(page1, [dict(p) for p in PAGE2]))
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        rows_by = {r["cell"]: r for r in env.report_rows()}
        self.assertEqual((rows_by["J3"]["color"], rows_by["J3"]["reason"]), ("blue", "match"))
        self.assertEqual((rows_by["K5"]["color"], rows_by["K5"]["reason"]), ("red", "mismatch_confirmed"))
        self.assertEqual(rows_by["K5"]["suggested_correction"], "Shreveport")

    def test_only_one_reading_sees_a_ditto_stays_yellow(self):
        page1 = [dict(p) for p in PAGE1]
        page1[1]["parish"] = {**PAGE1[1]["parish"], "p2": self.MISSED}   # full resolution sees no mark
        env = self.make_env(pages=fixture_pages(page1, [dict(p) for p in PAGE2]))
        env.run()
        self.assertNotEqual(env.colors()["J3"], "blue")

    def test_ditto_mark_typed_in_the_sheet(self):
        rows = default_rows()
        rows[3]["Parish"] = DITTO                  # repeats Caddo from the row above: right
        rows[4]["Parish"] = "do."                  # also repeats Caddo, register says Rapides: wrong
        env = self.make_env(rows=rows)
        self.assertEqual(env.run(), 0, "\n".join(env.output))
        rows_by = {r["cell"]: r for r in env.report_rows()}
        self.assertEqual(rows_by["J5"]["color"], "blue")
        self.assertIn("ditto mark repeats 'Caddo'", rows_by["J5"]["notes"])
        self.assertEqual(rows_by["J6"]["color"], "red")
        ws = load_workbook(env.latest()).active
        self.assertEqual((ws["J5"].value, ws["J6"].value), (DITTO, "do."))   # never written out in the sheet


class AlignmentTest(CheckerTestCase):
    def test_right_half_shifted_down_one_row(self):
        rows = default_rows()
        right = ["Imprisonment Day", "Imprisonment Month", "Imprisonment Year", "Crime", "Parish", "Home Address"]
        shifted = [{h: None for h in right}] + [{h: rows[5 + i][h] for h in right} for i in range(5)]
        for i in range(5):
            rows[5 + i].update(shifted[i])
        rows.append({h: None for h in HEADERS} | shifted[5])  # the last person's right half spills to row 12
        env = self.make_env(rows=rows)
        env.run("--include-blank")
        self.assert_contents_identical(env.book, env.latest())
        colors = env.colors()
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("halves shifted", md)
        for r in range(7, 12):
            for col in "CIJK":
                self.assertNotEqual(colors.get(f"{col}{r}"), "blue", f"{col}{r}")
            self.assertEqual(colors[f"A{r}"], "blue")                  # names are where they belong
        self.assertEqual(colors["I8"], "red")                          # row 8 holds the previous person's offence
        self.assertEqual(colors["I7"], "red")                          # row 7's offence is missing
        self.assertEqual(colors["I12"], "yellow")                      # spill row: its name is elsewhere
        self.assertEqual({colors[f"A{r}"] for r in range(2, 7)}, {"blue"})

    def test_missing_duplicated_and_reordered_records(self):
        rows = default_rows()
        p1 = rows[:5]
        p2 = rows[5:]
        p1 = [p1[0], p1[1], p1[2], p1[4], p1[3]]         # page 1: last two records swapped
        p2 = [p2[0], p2[1], p2[1], p2[3], p2[4]]         # page 2: record 2 duplicated, record 3 missing
        env = self.make_env(rows=p1 + p2)
        env.run()
        self.assert_contents_identical(env.book, env.latest())
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("sheet rows 5 and 6 are swapped", md)              # page 1's two records traded places
        self.assertIn("duplicate row", md)
        self.assertIn("missing row", md)
        colors = env.colors()
        # the duplicate (row 9) is never blue; the swapped rows are orange, never blue
        for col in "AB":
            self.assertNotEqual(colors.get(f"{col}9"), "blue")
        self.assertEqual({colors[f"{col}{r}"] for r in (5, 6) for col in "ABGHIJK"}, {"orange"})
        self.assertEqual(colors["A2"], "blue")

    def test_contradicted_page_pairing_blocks_blue(self):
        env = self.make_env(pages=fixture_pages(pn=("50", "50", "51", "57")))
        env.run()
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("contradicted", md)
        colors = env.colors()
        self.assertEqual(colors["A7"], "yellow")
        self.assertEqual(colors["A2"], "blue")


class SwappedRowsTest(CheckerTestCase):
    """Two rows that are each entirely wrong, but right if exchanged: ORANGE."""

    def align(self, order):
        from checker.align import align_half
        from checker.config import FIELD_KIND
        people = [("John Smith", "23", "W"), ("Mary Jones", "31", "B"), ("Ben Joseph", "19", "B"),
                  ("Henry Brown", "45", "W"), ("Sam Lee", "28", "B"), ("Paul Green", "52", "W"),
                  ("Louis Dupre", "36", "B"), ("Jules Hebert", "22", "W")]
        page = [{"name": n, "age": a, "race": r} for n, a, r in people]
        sheet = [(1, {"name": "Someone Else", "age": "60", "race": "W"})] + \
                [(10 + i, dict(page[k])) for i, k in enumerate(order)]
        fields = ["name", "age", "race"]
        conv = {"name_order_free": True, "ampersand_equals_and": True, "strip_offence_counters": True}
        return align_half(page, sheet, fields, {f: 1.0 for f in fields}, FIELD_KIND, conv)

    def test_alignment_finds_swaps_near_and_far(self):
        for order, rows in (([0, 1, 3, 2, 4, 5, 6, 7], [12, 13]),       # next to each other
                            ([0, 6, 2, 3, 4, 5, 1, 7], [11, 16]),       # far apart
                            ([1, 0, 2, 3, 4, 5, 6, 7], [10, 11]),       # the page's first two rows
                            ([0, 1, 2, 3, 4, 5, 7, 6], [16, 17])):      # the page's last two rows
            with self.subTest(order=order):
                al = self.align(order)
                swaps = [a for a in al["anomalies"] if a["type"] == "swapped_rows"]
                self.assertEqual([a["rows"] for a in swaps], [rows])
                self.assertEqual([a["type"] for a in al["anomalies"]], ["swapped_rows"])   # nothing else reported
                for k, info in al["pairs"].items():
                    self.assertEqual(info["row"], 10 + order.index(k))   # each person found where they are
                    self.assertTrue(info["strong"])
                    self.assertEqual(info.get("swapped_with") is not None, info["row"] in rows)

    def test_a_moved_row_is_not_a_swap(self):
        al = self.align([0, 1, 3, 4, 2, 5, 6, 7])                        # row 3 moved down two places
        self.assertFalse([a for a in al["anomalies"] if a["type"] == "swapped_rows"])
        self.assertFalse(any(info.get("swapped_with") for info in al["pairs"].values()))

    def test_swapped_rows_are_orange_and_a_real_error_inside_stays_red(self):
        rows = default_rows()
        rows[5], rows[9] = rows[9], rows[5]                              # sheet rows 7 and 11 traded places
        rows[9] = dict(rows[9], Crime="Theft")                           # ...and row 11's offence is also wrong
        env = self.make_env(rows=rows)
        env.run()
        self.assert_contents_identical(env.book, env.latest())
        colors = env.colors()
        self.assertEqual({colors[f"{c}7"] for c in "ABCGHIJK"}, {"orange"})
        self.assertEqual({colors[f"{c}11"] for c in "ABCGHJK"}, {"orange"})
        self.assertEqual(colors["I11"], "red")                           # wrong even after the swap
        self.assertEqual({colors[f"A{r}"] for r in (2, 3, 4, 5, 6, 8, 9, 10)}, {"blue"})
        cell = next(r for r in env.report_rows() if r["cell"] == "A7")
        self.assertEqual(cell["reason"], "rows_swapped")
        self.assertIn("rows 7 and 11 are swapped", cell["explanation"])
        ws = load_workbook(env.latest()).active
        self.assertEqual(fill_of(ws, "A7"), "F8A350")
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("## ORANGE: swapped rows (1 pair(s), 15 cells)", md)
        self.assertTrue(any("orange" in line for line in env.output))

    def test_only_the_names_swapped(self):
        rows = default_rows()
        left = ["Name", "Age", "Race", "Birthplace"]
        a, b = ({h: rows[i][h] for h in left} for i in (1, 2))
        rows[1].update(b)
        rows[2].update(a)                                                # left-half columns of rows 3 and 4 traded
        env = self.make_env(rows=rows)
        env.run()
        colors = env.colors()
        self.assertEqual({colors[f"{c}{r}"] for r in (3, 4) for c in "ABGH"}, {"orange"})
        self.assertEqual({colors[f"{c}{r}"] for r in (3, 4) for c in "IJK"}, {"blue"})   # right half is in place


class ResumeAndCacheTest(CheckerTestCase):
    def test_interrupted_run_resumes_without_rereading(self):
        fail = [{"pass": "page", "stem": "102", "mode": "rate_limit", "times": 1},
                {"pass": "strips", "stem": "101", "mode": "error", "times": 1}]
        env = self.make_env(fail=fail)
        self.assertEqual(env.run(), 2)                                # stops at the usage limit on 102
        self.assertTrue(any("usage limit" in line for line in env.output))
        self.assert_contents_identical(env.book, env.latest())
        colors = env.colors()
        self.assertEqual(colors["A2"], "yellow")                      # page read, not yet at full resolution
        self.assertNotIn("A7", colors)                                # page 2 not read: left uncolored
        n = len(env.calls())
        self.assertEqual(env.run(), 0)                                # resumes; strips 101 crashes once
        later = env.calls()[n:]
        self.assertEqual(sorted((c["pass"], c["stem"]) for c in later),
                         [("page", "102"), ("page", "103"), ("strips", "100"), ("strips", "101"),
                          ("strips", "102"), ("strips", "103")])
        colors = env.colors()
        self.assertEqual(colors["A2"], "blue")
        self.assertEqual(colors["I2"], "yellow")                      # 101 lacks its full-res reading
        n = len(env.calls())
        self.assertEqual(env.run(), 0)
        self.assertEqual([(c["pass"], c["stem"]) for c in env.calls()[n:]], [("strips", "101")])
        self.assertEqual(set(env.colors().values()), {"blue"})

    def test_dry_run_calls_nothing_and_writes_nothing(self):
        env = self.make_env()
        self.assertEqual(env.run("--dry-run"), 0)
        self.assertEqual(env.calls(), [])
        self.assertFalse((env.dir / "out").exists())
        self.assertFalse((env.dir / "cache").exists())
        self.assertTrue(any("DRY RUN" in line for line in env.output))

    def test_no_read_uses_cache_only(self):
        env = self.make_env()
        env.run()
        n = len(env.calls())
        env.run("--no-read")
        self.assertEqual(len(env.calls()), n)
        self.assertEqual(set(env.colors().values()), {"blue"})

    def test_changed_scan_and_changed_cell_invalidate_only_what_they_affect(self):
        env = self.make_env()
        env.run()
        n = len(env.calls())
        env.image(env.right / "103.jpg", 999)                     # re-photographed scan
        env.run()
        again = env.calls()[n:]
        self.assertEqual(sorted((c["pass"], c["stem"]) for c in again), [("page", "103"), ("strips", "103")])
        n = len(env.calls())
        wb = load_workbook(env.book)
        wb.active["A3"] = "Bill Brown"
        wb.save(env.book)
        env.run()
        again = env.calls()[n:]
        self.assertEqual([(c["pass"], c["stem"]) for c in again], [("adjudicate", "100")])
        self.assertEqual(env.colors()["A3"], "red")
        n = len(env.calls())
        env.run()
        self.assertEqual(env.calls()[n:], [])                     # adjudication reused too

    def test_cells_are_rechecked_before_coloring(self):
        env = self.make_env()
        env.run()                                                 # warm the cache

        def edit_source():
            wb = load_workbook(env.book)
            wb.active["A2"] = "Wrong Person"
            wb.active["E3"] = 1913
            wb.save(env.book)

        env.run("--no-read", before_write=edit_source)
        out = env.latest()
        ws = load_workbook(out).active
        self.assertEqual(ws["A2"].value, "Wrong Person")          # the copy is of the CURRENT file
        self.assert_contents_identical(env.book, out)
        colors = env.colors()
        self.assertNotEqual(colors["A2"], "blue")
        self.assertNotEqual(colors["E3"], "blue")
        self.assertTrue(any("changed on disk" in line for line in env.output))


class SelectionTest(CheckerTestCase):
    def test_selected_fields_and_images(self):
        env = self.make_env()
        env.run("--fields", "name", "--images", "100.jpg")
        self.assertEqual({(c["pass"], c["stem"]) for c in env.calls()}, {("page", "100"), ("strips", "100")})
        colors = env.colors()
        self.assertEqual(set(colors), {f"A{r}" for r in range(2, 7)})
        ws = load_workbook(env.latest()).active
        self.assertIsNone(fill_of(ws, "B2"))
        self.assertIsNone(fill_of(ws, "A7"))

    def test_in_place_backs_up_first(self):
        env = self.make_env()
        before = env.book.read_bytes()
        env.run("--in-place")
        self.assertNotEqual(env.book.read_bytes(), before)
        backups = list((env.dir / "backups").glob("*.xlsx"))
        self.assertEqual(len(backups), 1)
        self.assertEqual(backups[0].read_bytes(), before)
        self.assert_contents_identical(backups[0], env.book)


class SkipTest(CheckerTestCase):
    def test_blank_cells_are_skipped_and_left_alone(self):
        rows = default_rows()
        rows[2]["Age"] = None
        env = self.make_env(rows=rows)
        env.run()
        colors = env.colors()
        self.assertNotIn("B4", colors)
        self.assertIsNone(fill_of(load_workbook(env.latest()).active, "B4"))
        self.assertNotIn("D7", colors)                            # blank Month next to a whole date
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("were blank", md)

    def test_rerun_on_checked_copy_skips_blue_cells_and_their_work(self):
        rows = default_rows()
        rows[1]["Name"] = "Bill Brown"                            # will be RED
        env = self.make_env(rows=rows)
        env.run()
        first_copy = env.latest()
        self.assertEqual(env.colors()["A3"], "red")
        n = len(env.calls())
        # Second run on the annotated copy, with no cache: page readings are
        # needed to locate rows, but no full-resolution pass for pages that are
        # all blue, and only the RED cell is checked again.
        shutil.rmtree(env.dir / "cache")
        cfg = json.loads(env.config.read_text())
        cfg["spreadsheet"] = str(first_copy)
        env.config.write_text(json.dumps(cfg))
        env.run()
        again = sorted((c["pass"], c["stem"]) for c in env.calls()[n:])
        self.assertEqual(again, [("adjudicate", "100"), ("page", "100"), ("page", "101"), ("page", "102"),
                                 ("page", "103"), ("strips", "100")])
        colors = env.colors()
        self.assertEqual(colors, {"A3": "red"})
        ws = load_workbook(env.latest()).active
        self.assertEqual(fill_of(ws, "A2"), "9BC2E6")             # blue kept as it was
        self.assertEqual(fill_of(ws, "A3"), "FF8B8B")
        self.assert_contents_identical(env.book, env.latest())
        md = next((env.dir / "out").glob("*.audit.md")).read_text()
        self.assertIn("already had a blue fill", md)

    def test_person_marked_blue_cell_skipped_and_include_blue_overrides(self):
        rows = default_rows()
        rows[1]["Name"] = "Bill Brown"
        env = self.make_env(rows=rows)
        wb = load_workbook(env.book)
        wb.active["A3"].fill = PatternFill("solid", fgColor="BDD7EE")   # Excel's "light blue"
        wb.save(env.book)
        env.run()
        self.assertNotIn("A3", env.colors())
        env.run("--include-blue")
        self.assertEqual(env.colors()["A3"], "red")

    def test_blue_detection(self):
        from checker.normalize import is_blue
        for rgb in ("9BC2E6", "BDD7EE", "4472C4", "0000FF", "DDEBF7", "5B9BD5"):
            self.assertTrue(is_blue(rgb), rgb)
        for rgb in ("FFFFFF", "FF0000", "FFE699", "FF8B8B", "D9D9D9", "00FF00", "7030A0", None, "FFC000"):
            self.assertFalse(is_blue(rgb), rgb)


class LoginDetectionTest(CheckerTestCase):
    def test_expired_login_stops_the_run_with_a_clear_message(self):
        env = self.make_env()
        fx = json.loads(env.fixture.read_text())
        fx["auth_error"] = True
        env.fixture.write_text(json.dumps(fx))
        self.assertEqual(env.run(), 2)
        self.assertTrue(any(line.startswith("LOGIN PROBLEM") for line in env.output))
        self.assertEqual(len(env.calls()), 1)                     # stops at once, not after every image
        summary = json.loads(next((env.dir / "out").glob("*.audit.json")).read_text())
        self.assertIn("authenticate", summary["auth_problem"])


class GoogleSheetsTest(unittest.TestCase):
    def test_copy_then_background_only_requests(self):
        from checker.sheet_gsheets import GoogleSheet

        class Req:
            def __init__(self, fn):
                self.fn = fn

            def execute(self):
                return self.fn()

        state = {"values": {"orig": [["Name", "Age"], ["John Smith", "21"], ["Sam Jones", "17"]]},
                 "updates": [], "copies": []}

        class Values:
            def get(self, spreadsheetId, range, valueRenderOption):
                return Req(lambda: {"values": [list(r) for r in state["values"][spreadsheetId]]})

        class Sheets:
            def get(self, spreadsheetId, fields=None, ranges=None):
                return Req(lambda: {"properties": {"title": "Register"},
                                    "sheets": [{"properties": {"sheetId": 7, "title": "S", "index": 0}}]})

            def values(self):
                return Values()

            def batchUpdate(self, spreadsheetId, body):
                state["updates"].append((spreadsheetId, body))
                return Req(lambda: {})

        class Svc:
            def spreadsheets(self):
                return Sheets()

        class Files:
            def copy(self, fileId, body, supportsAllDrives):
                state["copies"].append(fileId)
                state["values"]["copy1"] = [list(r) for r in state["values"][fileId]]
                state["values"]["copy1"][2][0] = "Changed Meanwhile"
                return Req(lambda: {"id": "copy1"})

        class Drive:
            def files(self):
                return Files()

        g = GoogleSheet("gsheet:orig", 0, 1, {}, sheets_service=Svc(), drive_service=Drive())
        self.assertEqual(g.headers, {"Name": 1, "Age": 2})
        self.assertEqual(g.value(2, 2), "21")
        res = g.apply_colors({(2, 1): "9BC2E6", (3, 1): "FF8B8B"},
                             {(2, 1): repr("John Smith"), (3, 1): repr("Sam Jones")})
        self.assertEqual(state["copies"], ["orig"])
        self.assertEqual(res["skipped"], ["A3"])
        (sid, body), = state["updates"]
        self.assertEqual(sid, "copy1")
        self.assertEqual(len(body["requests"]), 1)
        req = body["requests"][0]["repeatCell"]
        self.assertEqual(req["fields"], "userEnteredFormat.backgroundColor")
        self.assertEqual(set(req["cell"]), {"userEnteredFormat"})
        self.assertEqual(set(req["cell"]["userEnteredFormat"]), {"backgroundColor"})


if __name__ == "__main__":
    unittest.main()
