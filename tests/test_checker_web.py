"""The Checker web page: request safety, command validation, sign-in
checks, and a real run started from the page. A fake `claude` (a /bin/sh
script) stands in for the CLI; nothing contacts Claude."""
import http.client
import json
import os
import sys
import tempfile
import threading
import time
import unittest
from http.server import ThreadingHTTPServer
from pathlib import Path
from unittest import mock
from urllib.parse import quote

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "tests"))

import checker  # noqa: E402,F401
from checker import web_app  # noqa: E402
import test_checker as T  # noqa: E402


def fake_claude_bin(directory: Path, status_json: str, reply: str = '{"type":"result","is_error":false,"result":"OK"}'):
    directory.mkdir(parents=True, exist_ok=True)
    script = directory / "claude"
    script.write_text(f"""#!/bin/sh
if [ "$1" = "--version" ]; then echo "9.9.9 (fake)"; exit 0; fi
if [ "$1" = "auth" ] && [ "$2" = "status" ]; then echo '{status_json}'; exit 0; fi
if [ "$1" = "auth" ] && [ "$2" = "login" ]; then echo "Open this link to sign in: https://example.invalid/x"; printf "Paste code: "; read code; echo "got $code"; exit 0; fi
if [ "$1" = "-p" ]; then
  if [ -n "$ANTHROPIC_API_KEY" ]; then echo '{{"type":"result","is_error":true,"result":"API KEY LEAKED"}}'; exit 1; fi
  echo '{reply}'; exit 0
fi
exit 3
""")
    script.chmod(0o755)
    return directory


class Server:
    def __init__(self, ctx):
        self.ctx = ctx
        self.httpd = ThreadingHTTPServer(("127.0.0.1", 0), web_app.make_handler(ctx))
        self.port = self.httpd.server_address[1]
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()

    def request(self, method, path, body=None, token=True, host="127.0.0.1", raw=None, filename=None):
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=30)
        headers = {"Host": f"{host}:{self.port}", "Content-Type": "application/json"}
        if token:
            headers["X-Token"] = self.ctx["token"]
        if raw is not None:
            headers["Content-Type"] = "application/octet-stream"
            headers["X-Filename"] = quote(filename or "")
        conn.request(method, path, body=raw if raw is not None else (json.dumps(body) if body is not None else None),
                     headers=headers)
        res = conn.getresponse()
        data = res.read()
        try:
            return res.status, json.loads(data)
        except ValueError:
            return res.status, data

    def close(self):
        self.httpd.shutdown()
        self.httpd.server_close()


class WebTestCase(unittest.TestCase):
    def setUp(self):
        self.env = T.Env()
        self.addCleanup(self.env.cleanup)
        self.ctx = web_app.make_context(self.env.config, root=ROOT)
        self.server = Server(self.ctx)
        self.addCleanup(self.server.close)


class RequestSafetyTest(WebTestCase):
    def test_page_carries_token_and_api_needs_it(self):
        status, body = self.server.request("GET", "/", token=False)
        self.assertEqual(status, 200)
        self.assertIn(self.ctx["token"].encode(), body)
        status, _ = self.server.request("GET", "/api/status", token=False)
        self.assertEqual(status, 403)
        status, _ = self.server.request("POST", "/api/run", {"command": "dry_run"}, token=False)
        self.assertEqual(status, 403)
        status, body = self.server.request("GET", "/api/status")
        self.assertEqual(status, 200)
        self.assertEqual((body["scans"]["left"], body["scans"]["right"]), (2, 2))
        self.assertEqual([f["name"] for f in body["scans"]["files"]], ["100.jpg", "101.jpg", "102.jpg", "103.jpg"])

    def test_other_host_names_rejected(self):
        status, _ = self.server.request("GET", "/", host="evil.example")
        self.assertEqual(status, 403)

    def test_reader_stylesheet_is_shared(self):
        status, body = self.server.request("GET", "/app.css", token=False)
        self.assertEqual(status, 200)
        self.assertEqual(body, (ROOT / "web" / "app.css").read_bytes())

    def test_files_outside_the_output_and_crop_folders_are_refused(self):
        status, _ = self.server.request("GET", "/api/crop?path=/etc/passwd")
        self.assertEqual(status, 404)
        status, _ = self.server.request("GET", "/api/run-detail?id=../../config.json")
        self.assertEqual(status, 404)
        status, _ = self.server.request("POST", "/api/reveal", {"path": "/etc/passwd"})
        self.assertEqual(status, 400)


class ArgvTest(WebTestCase):
    def argv(self, command="check", **params):
        return web_app.build_argv(self.ctx, command, params)

    def test_options_become_validated_flags(self):
        argv = self.argv(images=["103.jpg", "100.jpg"], range="90-120", limit="3", fields=["name", "age"],
                         model="claude-sonnet-5-5", effort="low", no_adjudicate=True, include_blue=True,
                         include_blank=True)
        self.assertEqual(argv[0], str(ROOT / "run_checker.sh"))
        self.assertEqual(argv[1:3], ["--config", str(self.env.config.resolve())])
        for pair in (["--images", "100.jpg,103.jpg"], ["--range", "90-120"], ["--limit", "3"],
                     ["--fields", "name,age"], ["--model", "claude-sonnet-5-5"], ["--effort", "low"]):
            i = argv.index(pair[0])
            self.assertEqual(argv[i:i + 2], pair)
        for flag in ("--no-adjudicate", "--include-blue", "--include-blank"):
            self.assertIn(flag, argv)
        self.assertNotIn("--spreadsheet", argv)            # the original: config default
        self.assertEqual(self.argv("recolor")[1], "--no-read")
        self.assertEqual(self.argv("dry_run")[1], "--dry-run")
        self.assertIn("--skip-names", self.argv(skip_names=True))
        self.assertNotIn("--skip-names", self.argv(skip_names=False))

    def test_bad_values_are_refused(self):
        for params in ({"images": "../../etc/passwd"}, {"images": "a;rm -rf"}, {"images": ["999.jpg"]},
                       {"images": ["10?.jpg"]}, {"images": {"x": 1}}, {"range": "1-2-3"},
                       {"limit": "0"}, {"limit": "x"}, {"fields": ["nope"]}, {"model": "gpt-9"},
                       {"effort": "huge"}, {"spreadsheet": "/etc/passwd"}, {"shell": "ls"}):
            with self.subTest(params=params), self.assertRaises(ValueError):
                self.argv(**params)
        with self.assertRaises(ValueError):
            web_app.build_argv(self.ctx, "rm", {})

    def test_spreadsheet_must_be_the_original_or_a_checked_copy(self):
        self.env.run()                                     # makes a checked copy
        choices = web_app.spreadsheet_choices(self.ctx)
        self.assertEqual([c["kind"] for c in choices], ["original", "copy"])
        argv = self.argv(spreadsheet=choices[1]["id"])
        i = argv.index("--spreadsheet")
        self.assertEqual(argv[i + 1], choices[1]["path"])


class LoginTest(WebTestCase):
    def test_status_test_call_and_api_key_removed(self):
        bindir = fake_claude_bin(self.env.dir / "fakebin", '{"loggedIn": true, "authMethod": "claude.ai", "email": "a@b.c"}')
        with mock.patch.dict(os.environ, {"PATH": f"{bindir}{os.pathsep}{os.environ['PATH']}",
                                          "ANTHROPIC_API_KEY": "sk-test-not-real"}):
            status, body = self.server.request("GET", "/api/login-status")
            self.assertEqual(status, 200)
            self.assertTrue(body["logged_in"])
            self.assertEqual(body["auth_method"], "claude.ai")
            self.assertEqual(body["email"], "a@b.c")
            self.assertEqual(body["api_key_in_env"], ["ANTHROPIC_API_KEY"])
            status, body = self.server.request("POST", "/api/login-test", {"model": "claude-opus-5-5"})
            self.assertTrue(body["ok"], body)                 # the fake fails if the key leaked through

    def test_not_signed_in_and_failed_test(self):
        bindir = fake_claude_bin(self.env.dir / "fakebin", '{"loggedIn": false, "authMethod": "none"}',
                                 reply='{"type":"result","is_error":true,"result":"Failed to authenticate: OAuth session expired"}')
        with mock.patch.dict(os.environ, {"PATH": f"{bindir}{os.pathsep}{os.environ['PATH']}"}):
            _s, body = self.server.request("GET", "/api/login-status")
            self.assertFalse(body["logged_in"])
            _s, body = self.server.request("POST", "/api/login-test", {"model": "claude-opus-5-5"})
            self.assertFalse(body["ok"])
            self.assertIn("OAuth session expired", body["message"])

    def test_sign_in_job_takes_a_pasted_code(self):
        bindir = fake_claude_bin(self.env.dir / "fakebin", '{"loggedIn": true, "authMethod": "claude.ai"}')
        with mock.patch.dict(os.environ, {"PATH": f"{bindir}{os.pathsep}{os.environ['PATH']}"}):
            status, body = self.server.request("POST", "/api/run", {"command": "login", "params": {}})
            self.assertEqual(status, 200, body)
            deadline = time.time() + 10
            while time.time() < deadline and "Paste code" not in (web_app.job_summary(self.ctx)["partial"] or ""):
                time.sleep(0.05)
            self.assertIn("Paste code", web_app.job_summary(self.ctx)["partial"])   # prompt without a newline
            status, _ = self.server.request("POST", "/api/input", {"text": "ABC123"})
            self.assertEqual(status, 200)
            while time.time() < deadline and web_app.job_summary(self.ctx)["state"] == "running":
                time.sleep(0.05)
            job = web_app.job_summary(self.ctx)
            self.assertEqual(job["state"], "finished")
            self.assertIn("got ABC123", "\n".join(job["lines"]))
            while time.time() < deadline and not (self.ctx.get("login") or {}).get("logged_in"):
                time.sleep(0.05)
            self.assertTrue(self.ctx["login"]["logged_in"])         # re-checked after signing in

    def test_input_only_goes_to_a_sign_in_job(self):
        status, _ = self.server.request("POST", "/api/input", {"text": "x"})
        self.assertEqual(status, 409)


class RunFromPageTest(WebTestCase):
    def test_dry_run_then_results_listed(self):
        self.env.run()                                     # a run exists already (via the fake CLI)
        status, body = self.server.request("POST", "/api/run", {"command": "dry_run", "params": {}})
        self.assertEqual(status, 200, body)
        deadline = time.time() + 60
        while time.time() < deadline and web_app.job_summary(self.ctx)["state"] == "running":
            time.sleep(0.1)
        job = web_app.job_summary(self.ctx)
        self.assertEqual(job["state"], "finished", "\n".join(job["lines"]))
        self.assertTrue(any("DRY RUN" in line for line in job["lines"]))
        status, s = self.server.request("GET", "/api/status")
        self.assertEqual(len(s["runs"]), 1)                # a dry run writes nothing
        run = s["runs"][0]
        self.assertEqual(run["counts"], {"blue": 90, "yellow": 0, "red": 0, "orange": 0})
        status, detail = self.server.request("GET", f"/api/run-detail?id={run['id']}")
        self.assertEqual(len(detail["cells"]), 90)
        crop = next(c["crop"] for c in detail["cells"] if c["crop"])
        status, img = self.server.request("GET", f"/api/crop?path={crop}&token={self.ctx['token']}", token=False)
        self.assertEqual(status, 200)
        self.assertEqual(img[:2], b"\xff\xd8")             # a JPEG

    def test_one_command_at_a_time_and_api_key_stripped_from_runs(self):
        with mock.patch.dict(os.environ, {"ANTHROPIC_API_KEY": "sk-test-not-real"}):
            env = web_app.subscription_env()
        self.assertNotIn("ANTHROPIC_API_KEY", env)
        self.server.request("POST", "/api/run", {"command": "dry_run", "params": {}})
        status, body = self.server.request("POST", "/api/run", {"command": "dry_run", "params": {}})
        if web_app.job_summary(self.ctx)["state"] == "running":
            self.assertEqual(status, 409)
        deadline = time.time() + 60
        while time.time() < deadline and web_app.job_summary(self.ctx)["state"] == "running":
            time.sleep(0.1)


# A spreadsheet laid out differently from the original: a notes sheet first,
# a title row above the headers, and headers in other spellings.
RENAMED = {"Name": "NAME", "Age": "age", "Race": "Race / Complexion", "Crime": "Offense",
           "Home Address": "Residence", "Birthplace": "Place of birth"}


def other_layout_workbook(path):
    wb = Workbook()
    notes = wb.active
    notes.title = "Notes"
    notes["A1"] = "Transcribed by volunteers"
    ws = wb.create_sheet("Data")
    ws["A1"] = "Convict register, vol. 17"
    headers = [RENAMED.get(h, h) for h in T.HEADERS]
    ws.append(headers)
    for i, r in enumerate(T.default_rows()):
        ws.append([r.get(h) for h in T.HEADERS[:-1]] + [f"=B{i + 3}+1"])
    wb.save(path)
    return path


class UploadTest(WebTestCase):
    def upload(self, path, name=None, token=True):
        return self.server.request("POST", "/api/upload", raw=Path(path).read_bytes(), filename=name or Path(path).name,
                                   token=token)

    def test_upload_finds_sheet_header_row_and_columns(self):
        book = other_layout_workbook(self.env.dir / "volunteer copy.xlsx")
        status, body = self.upload(book)
        self.assertEqual(status, 200, body)
        self.assertEqual(body["id"], "upload:volunteer copy.xlsx")
        info = body["inspect"]
        self.assertEqual(info["best"], 1)                              # "Data", not "Notes"
        data = info["sheets"][1]
        self.assertEqual((data["name"], data["header_row"]), ("Data", 2))
        found = {x["field"]: x["header"] for x in data["found"]}
        self.assertEqual(found["name"], "NAME")
        self.assertEqual(found["race"], "Race / Complexion")
        self.assertEqual(found["offence"], "Offense")
        self.assertEqual(found["birthplace"], "Place of birth")
        self.assertEqual(found["time_of_conviction"], "Imprisonment Day + Imprisonment Month + Imprisonment Year")
        self.assertEqual({x["field"] for x in data["missing"]}, {"occupation", "when_received"})
        # stored unchanged, listed, and inspectable again
        stored = Path(body["path"])
        self.assertEqual(stored.read_bytes(), book.read_bytes())
        self.assertEqual(stored.parent, self.env.dir / "checker_uploads")
        _s, st = self.server.request("GET", "/api/status")
        self.assertIn("upload:volunteer copy.xlsx", [c["id"] for c in st["spreadsheets"] if c["kind"] == "upload"])
        _s, again = self.server.request("GET", "/api/inspect?id=" + quote("upload:volunteer copy.xlsx"))
        self.assertEqual(again["best"], 1)
        # the run gets the file, worksheet and header row
        argv = web_app.build_argv(self.ctx, "check", {"spreadsheet": body["id"], "sheet": "1", "header_row": "2"})
        for pair in (["--spreadsheet", str(stored)], ["--sheet", "1"], ["--header-row", "2"]):
            i = argv.index(pair[0])
            self.assertEqual(argv[i:i + 2], pair)
        with self.assertRaises(ValueError):
            web_app.build_argv(self.ctx, "check", {"spreadsheet": body["id"], "sheet": "2"})
        with self.assertRaises(ValueError):
            web_app.build_argv(self.ctx, "check", {"spreadsheet": body["id"], "header_row": "0"})

    def test_checking_an_uploaded_layout_end_to_end(self):
        _s, body = self.upload(other_layout_workbook(self.env.dir / "volunteer copy.xlsx"))
        stored = Path(body["path"])
        before = stored.read_bytes()
        code = self.env.run("--spreadsheet", str(stored), "--sheet", "1", "--header-row", "2", "--no-adjudicate")
        self.assertEqual(code, 0, "\n".join(self.env.output))
        self.assertEqual(stored.read_bytes(), before)                  # the upload itself is never touched
        out = self.env.latest()
        self.assertTrue(out.name.startswith("volunteer copy.checked-"))
        src, dst = load_workbook(stored), load_workbook(out)
        for a, b in zip(src.worksheets, dst.worksheets):
            for ra, rb in zip(a.iter_rows(), b.iter_rows()):
                self.assertEqual([c.value for c in ra], [c.value for c in rb])
        ws = dst["Data"]
        self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:], "000000")    # header row left alone
        self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "9BC2E6")    # first person's name: BLUE
        self.assertEqual(ws["B3"].fill.fgColor.rgb[-6:], "9BC2E6")
        self.assertTrue(any("Name                <- NAME" in line for line in self.env.output), self.env.output)

    def test_bad_uploads_are_refused(self):
        book = other_layout_workbook(self.env.dir / "v.xlsx")
        status, _ = self.upload(book, token=False)
        self.assertEqual(status, 403)
        status, body = self.upload(book, name="v.xls")
        self.assertEqual(status, 400)
        self.assertIn(".xlsx", body["error"])
        status, body = self.server.request("POST", "/api/upload", raw=b"not a workbook", filename="x.xlsx")
        self.assertEqual(status, 400)
        status, body = self.server.request("POST", "/api/upload", raw=b"PK\x03\x04 broken zip", filename="x.xlsx")
        self.assertEqual(status, 400)
        self.assertIn("couldn't be opened", body["error"])
        updir = self.env.dir / "checker_uploads"
        self.assertEqual([f.name for f in updir.iterdir()] if updir.exists() else [], [])   # nothing left behind
        status, body = self.upload(book, name="../../evil.xlsx")
        self.assertEqual(status, 200)
        self.assertEqual(Path(body["path"]).parent, updir)            # path parts dropped

    def test_same_name_reuses_or_numbers(self):
        a = other_layout_workbook(self.env.dir / "a.xlsx")
        _s, first = self.upload(a, name="book.xlsx")
        _s, again = self.upload(a, name="book.xlsx")
        self.assertEqual(first["id"], again["id"])
        _s, other = self.server.request("POST", "/api/upload", raw=self.env.book.read_bytes(), filename="book.xlsx")
        self.assertEqual(other["id"], "upload:book (2).xlsx")


class ScanPickerTest(WebTestCase):
    def test_scans_listed_in_page_order_with_partners_and_read_marks(self):
        _s, st = self.server.request("GET", "/api/status")
        files = st["scans"]["files"]
        self.assertEqual([(f["name"], f["side"], f["partner"]) for f in files],
                         [("100.jpg", "left", "101.jpg"), ("101.jpg", "right", "100.jpg"),
                          ("102.jpg", "left", "103.jpg"), ("103.jpg", "right", "102.jpg")])
        self.assertFalse(any(f["read"] for f in files))
        self.assertEqual(st["scans"]["warning"], "")
        self.env.run("--images", "100.jpg", "--fields", "name")      # reads the left half only
        _s, st = self.server.request("GET", "/api/status")
        self.assertEqual({f["name"] for f in st["scans"]["files"] if f["read"]}, {"100.jpg"})

    def test_picked_scans_run_in_page_order_whatever_the_pick_order(self):
        argv = web_app.build_argv(self.ctx, "check", {"images": ["103.jpg", "101.jpg", "100.jpg"]})
        self.assertEqual(argv[argv.index("--images") + 1], "100.jpg,101.jpg,103.jpg")
        self.env.run("--images", "103.jpg,100.jpg", "--no-adjudicate")
        reads = [line.split("] ")[1].split(":")[0] for line in self.env.output if line.endswith(": page reading")]
        self.assertEqual(reads, ["100.jpg", "101.jpg", "102.jpg", "103.jpg"])   # with their other halves, in order

    def test_one_folder_split_by_number(self):
        for f in list(self.env.left.iterdir()):
            f.rename(self.env.right / f.name)                         # 100-103 all in one folder
        cfg = json.loads(self.env.config.read_text())
        cfg["left_images_folder"] = cfg["right_images_folder"]
        self.env.config.write_text(json.dumps(cfg))
        ctx = web_app.make_context(self.env.config, root=ROOT)
        sl = web_app.scan_list(ctx)
        self.assertEqual([(f["name"], f["side"], f["partner"]) for f in sl["files"]],
                         [("100.jpg", "left", "101.jpg"), ("101.jpg", "right", "100.jpg"),
                          ("102.jpg", "left", "103.jpg"), ("103.jpg", "right", "102.jpg")])
        self.assertEqual((sl["warning"], sl["note"]), ("", ""))
        code = self.env.run("--no-adjudicate", "--include-blank")
        self.assertEqual(code, 0, "\n".join(self.env.output))
        self.assertTrue(any("even numbers are left pages" in line and "2 left, 2 right" in line for line in self.env.output))
        rows = self.env.report_rows()
        blue = {r["field"] for r in rows if r["color"] == "blue"}
        self.assertIn("name", blue)                                    # a left-page field, from 100.jpg / 102.jpg
        self.assertIn("parish", blue)                                  # a right-page field, from 101.jpg / 103.jpg
        self.assertTrue(any(r["field"] == "name" for r in rows) and any(r["field"] == "parish" for r in rows))

    def test_scan_with_the_wrong_number_for_its_folder_is_left_out(self):
        (self.env.left / "104.jpg").write_bytes((self.env.left / "100.jpg").read_bytes())
        (self.env.left / "105.jpg").write_bytes((self.env.left / "100.jpg").read_bytes())   # odd: a right page
        sl = web_app.scan_list(self.ctx)
        self.assertNotIn("105.jpg", [f["name"] for f in sl["files"]])
        self.assertIn("105.jpg", sl["note"])

    def test_left_halves_moved_into_the_right_folder_stop_a_run(self):
        cfg = json.loads(self.env.config.read_text())
        cfg["halves_by_number"] = False                               # halves by folder only: the old layout
        self.env.config.write_text(json.dumps(cfg))
        self.ctx = web_app.make_context(self.env.config, root=ROOT)
        self.server.ctx["cfg"] = self.ctx["cfg"]
        for f in list(self.env.left.iterdir()):
            f.rename(self.env.right / f.name)                         # 100-103 all in the right-half folder
        _s, st = self.server.request("GET", "/api/status")
        self.assertIn("look like they were moved", st["scans"]["warning"])
        self.assertEqual({f["side"] for f in st["scans"]["files"]}, {"right"})
        code = self.env.run()
        self.assertEqual(code, 2)
        self.assertTrue(any(line.startswith("STOPPED: there are no left-half scans") for line in self.env.output))
        self.assertEqual(self.env.calls(), [])                        # no Claude call, nothing written
        self.assertEqual(self.env.outputs(), [])
        self.env.run("--dry-run")
        self.assertTrue(any(line.startswith("Note: there are no left-half scans") for line in self.env.output))


class HeaderMatchTest(unittest.TestCase):
    def test_case_spacing_and_punctuation_ignored_exact_first(self):
        from checker.config import DEFAULT_CONFIG, resolve_columns
        cols = resolve_columns({"NAME": 1, "race/complexion": 2, "Imprisonment day": 3, "IMPRISONMENT MONTH": 4,
                                "Imprisonment Year.": 5, "Race": 6}, DEFAULT_CONFIG["columns"])
        self.assertEqual(cols["name"]["col"], 1)
        self.assertEqual(cols["race"]["col"], 6)                       # "Race" is the first candidate
        self.assertEqual(cols["time_of_conviction"]["cols"], [3, 4, 5])


if __name__ == "__main__":
    unittest.main()
