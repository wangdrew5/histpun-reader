"""The new-workbook builder and the local web app (fake launchers only)."""
import io
import json
import os
import re
import stat
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from contextlib import redirect_stdout
from http.server import ThreadingHTTPServer
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import build_workbook  # noqa: E402
import web_app  # noqa: E402
from common import list_images  # noqa: E402
from field_export import WORKBOOK_HEADINGS, pair_pages, write_new_workbook  # noqa: E402
from field_tracker import get_record, load_tracker, save_tracker, store_fields  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

LEFT = ["name", "age", "race", "birthplace"]
RIGHT = ["occupation", "time_of_conviction", "offence", "parish", "residence", "when_received"]


def cells(values, review_at=None):
    return [{"value": v, "status": "review" if i == review_at else "ok", "note": "faint" if i == review_at else ""}
            for i, v in enumerate(values)]


class Fixture(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        r = self.root = Path(self.tmp.name)
        (r / "L").mkdir()
        (r / "R").mkdir()
        self.cache = r / "field_cache.json"
        self.right_cfg = r / "right.json"
        self.left_cfg = r / "left.json"
        base = {"field_cache_file": str(self.cache), "backup_dir": str(r / "bk"), "workbook_path": str(r / "old.xlsx")}
        self.right_cfg.write_text(json.dumps({**base, "images_folder": str(r / "R"), "progress_file": str(r / "p.json")}))
        self.left_cfg.write_text(json.dumps({**base, "images_folder": str(r / "L"), "progress_file": str(r / "pc.json"),
                                             "crime_progress_file": str(r / "p.json")}))

    def tearDown(self):
        self.tmp.cleanup()

    def img(self, half, name):
        p = self.root / half / name
        p.write_bytes(f"{half}{name}".encode())
        return p

    def seed(self, path, half, fields, n=2, review_at=None):
        tracker = load_tracker(self.cache)
        rec, _ = get_record(tracker, path, half)
        store_fields(rec, {f: cells([f"{f}{i}" for i in range(n)], review_at) for f in fields}, "seed")
        save_tracker(self.cache, tracker)


class NewWorkbookTest(Fixture):
    def test_pairing_never_guesses(self):
        l100, r101, r101b = self.img("L", "100.jpg"), self.img("R", "101.jpg"), self.img("R", "101_copy.jpg")
        l102, r105 = self.img("L", "102.jpg"), self.img("R", "105.jpg")
        pages = pair_pages(list_images(self.root / "L"), list_images(self.root / "R"))
        problems = {(left.name if left else None, right.name if right else None): p for left, right, p in pages}
        self.assertIn("share number 101", problems[("100.jpg", None)])
        self.assertIn("no right half numbered 103", problems[("102.jpg", None)])
        self.assertIn("no left half numbered 104", problems[(None, "105.jpg")])

    def test_rows_columns_and_page_states(self):
        l100, r101 = self.img("L", "100.jpg"), self.img("R", "101.jpg")
        l102, r103 = self.img("L", "102.jpg"), self.img("R", "103.jpg")
        l104, r105 = self.img("L", "104.jpg"), self.img("R", "105.jpg")
        self.img("L", "106.jpg"), self.img("R", "107.jpg")
        self.seed(l100, "left", LEFT, review_at=1)
        self.seed(r101, "right", RIGHT)
        self.seed(l102, "left", ["race"])
        self.seed(r103, "right", ["offence", "parish", "residence"])
        self.seed(l104, "left", ["race"], n=3)
        self.seed(r105, "right", ["offence"], n=2)
        out = self.root / "new.xlsx"
        result = write_new_workbook(load_tracker(self.cache), list_images(self.root / "L"),
                                    list_images(self.root / "R"), out)
        self.assertEqual(result["included"], 2)
        wb = load_workbook(out)
        rows = [list(r) for r in wb["Records"].iter_rows(values_only=True)]
        self.assertEqual(rows[0][:10], WORKBOOK_HEADINGS)
        self.assertEqual(rows[0][:10], ["Name", "Age", "Race", "Occupation", "Time of Conviction", "Offence",
                                        "Parish", "Residence", "Birthplace", "When Received"])
        self.assertEqual(rows[1], ["name0", "age0", "race0", "occupation0", "time_of_conviction0", "offence0",
                                   "parish0", "residence0", "birthplace0", "when_received0", "ok", None,
                                   "100.jpg", "101.jpg", 1])
        self.assertEqual(rows[2][10:12], ["review", "Name: faint; Age: faint; Race: faint; Birthplace: faint"])
        self.assertEqual(wb["Records"].cell(3, 1).fill.fgColor.rgb, "00FFFF00")
        incomplete = rows[3]
        self.assertEqual(incomplete[2], "race0")
        self.assertIsNone(incomplete[0])
        self.assertEqual(incomplete[10], "incomplete")
        self.assertIn("not read yet: Name, Age, Occupation", incomplete[11])
        self.assertEqual(wb["Records"].cell(4, 1).fill.fgColor.rgb, "00D9D9D9")
        states = {r[0]: r[3] for r in wb["Pages"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(states["100.jpg"], "included")
        self.assertEqual(states["102.jpg"], "included (some fields not read yet)")
        self.assertIn("row counts disagree: left 3, right 2", states["104.jpg"])
        self.assertIn("not read yet", states["106.jpg"])

    def run_cli(self, *args, fake=None):
        argv = ["b", "--config", str(self.right_cfg), "--complexion-config", str(self.left_cfg), *args]
        boom = mock.Mock(side_effect=AssertionError("Claude must not be called"))
        with mock.patch.object(sys, "argv", argv), mock.patch.object(build_workbook, "call_claude_vision", fake or boom), \
                redirect_stdout(io.StringIO()) as out:
            build_workbook.main()
        return out.getvalue()

    def test_default_build_makes_no_claude_calls_and_skips_old_workbook(self):
        l, r = self.img("L", "100.jpg"), self.img("R", "101.jpg")
        self.seed(l, "left", LEFT)
        self.seed(r, "right", RIGHT)
        out = self.root / "fresh.xlsx"
        text = self.run_cli("--out", str(out))
        self.assertTrue(out.exists())
        self.assertFalse((self.root / "old.xlsx").exists())
        self.assertIn("1 page(s) included", text)

    def test_read_missing_reads_only_missing_fields_per_half(self):
        l, r = self.img("L", "100.jpg"), self.img("R", "101.jpg")
        self.seed(l, "left", ["race"])
        self.seed(r, "right", RIGHT)
        asked = []

        def fake(img, folder, schema, prompt, on_row=None):
            wanted = schema["properties"]["rows"]["items"]["required"][1:]
            asked.append((img.name, wanted))
            return {"kind": "ok", "rows": [{"row_number": i + 1, **{f: {"value": f"{f}{i}", "status": "ok", "note": ""}
                                                                   for f in wanted}} for i in range(2)]}
        out = self.root / "fresh.xlsx"
        self.run_cli("--out", str(out), "--read-missing", fake=fake)
        self.assertEqual(asked, [("100.jpg", ["name", "age", "birthplace"])])
        rows = list(load_workbook(out)["Records"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(rows[0][10], "ok")

    def test_only_needs_read_missing(self):
        with self.assertRaises(SystemExit):
            self.run_cli("--only", "100.jpg")


FAKE_LAUNCHER = """#!/usr/bin/env bash
if [[ "$*" == *--json* ]]; then echo '{"carry_over": {"race": 3}, "reconcile": [], "info": [], "skipped": []}'; exit 0; fi
echo "ARGS: $*"
if read -t 1 answer; then echo "STDIN: $answer"; fi
if [[ "$*" == *--read-missing* ]]; then
  trap 'echo "interrupted"; exit 130' INT
  sleep 30 & wait
fi
echo "OK (2 rows)"
"""


class WebAppTest(Fixture):
    def setUp(self):
        super().setUp()
        self.fake_root = self.root / "project"
        self.fake_root.mkdir()
        for spec in web_app.COMMANDS.values():
            p = self.fake_root / spec["launcher"]
            p.write_text(FAKE_LAUNCHER)
            p.chmod(p.stat().st_mode | stat.S_IEXEC)
        self.img("L", "100.jpg")
        self.seed(self.img("R", "101.jpg"), "right", ["offence", "parish", "residence"])
        self.ctx = web_app.make_context(self.right_cfg, self.left_cfg, root=self.fake_root)
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), web_app.make_handler(self.ctx))
        self.port = self.server.server_address[1]
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def tearDown(self):
        job = self.ctx.get("job")
        if job and job["proc"].poll() is None:
            job["proc"].kill()
        self.server.shutdown()
        self.server.server_close()
        super().tearDown()

    def call(self, path, body=None, token=True, host=None):
        headers = {"Content-Type": "application/json"}
        if token:
            headers["X-Token"] = self.ctx["token"]
        if host:
            headers["Host"] = host
        req = urllib.request.Request(f"http://127.0.0.1:{self.port}{path}", headers=headers,
                                     data=json.dumps(body).encode() if body is not None else None)
        try:
            with urllib.request.urlopen(req, timeout=10) as res:
                raw = res.read()
                return res.status, (json.loads(raw) if res.headers.get_content_type() == "application/json" else raw)
        except urllib.error.HTTPError as e:
            with e:
                return e.code, json.loads(e.read() or b"{}")

    def wait_job(self, state="running", timeout=10):
        end = time.time() + timeout
        while time.time() < end:
            _, body = self.call("/api/job")
            if body["job"] and body["job"]["state"] != state:
                return body["job"]
            time.sleep(0.1)
        self.fail("job didn't change state")

    def test_page_embeds_token_and_api_needs_it(self):
        status, page = self.call("/", token=False)
        self.assertEqual(status, 200)
        self.assertIn(self.ctx["token"].encode(), page)
        self.assertNotIn(b"__TOKEN__", page)
        self.assertEqual(self.call("/api/status", token=False)[0], 403)

    def test_other_hosts_are_refused(self):
        self.assertEqual(self.call("/api/status", host="evil.example:80")[0], 403)
        self.assertEqual(self.call("/", token=False, host="evil.example")[0], 403)

    def test_status_reflects_the_cache_and_progress(self):
        status, s = self.call("/api/status")
        self.assertEqual(status, 200)
        self.assertEqual(s["images"], {"left": 1, "right": 1})
        page = s["pages"][0]
        self.assertEqual((page["left"], page["right"]), ("100.jpg", "101.jpg"))
        self.assertEqual(page["cells"]["offence"]["s"], "done")
        self.assertEqual(page["cells"]["age"]["s"], "pending")
        self.assertEqual([f["id"] for f in s["fields"]][:3], ["name", "age", "race"])

    def test_image_detail(self):
        key = str((self.root / "R" / "101.jpg").resolve())
        status, d = self.call(f"/api/image?key={urllib.request.quote(key)}")
        self.assertEqual(status, 200)
        self.assertEqual(d["fields"]["offence"]["rows"][0]["value"], "offence0")
        self.assertNotIn("age", d["fields"])  # not on this half
        self.assertEqual(self.call("/api/image?key=/etc/passwd")[0], 404)

    def test_commands_are_validated(self):
        self.assertEqual(self.call("/api/run", {"command": "rm", "params": {}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "conviction", "params": {"only": "../x.jpg"}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "conviction", "params": {"limit": "-1"}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "conviction", "params": {"out": "/tmp/x.xlsx"}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "conviction", "params": {"out": "old.xlsx"}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "crime", "params": {"out": "x.xlsx"}})[0], 400)

    def test_run_streams_output_and_uses_this_pages_configs(self):
        status, body = self.call("/api/run", {"command": "conviction",
                                              "params": {"only": "101.jpg", "limit": "2", "out": "c.xlsx"}})
        self.assertEqual(status, 200)
        job = self.wait_job()
        self.assertEqual(job["state"], "finished")
        args = job["lines"][0]
        self.assertIn(f"--config {self.right_cfg.resolve()}", args)
        self.assertIn("--only 101.jpg --limit 2", args)
        self.assertIn(f"--out {self.fake_root / 'c.xlsx'}", args)
        self.assertIn("OK (2 rows)", job["lines"])

    def test_crime_with_interrupted_pages_needs_explicit_confirmation(self):
        (self.root / "p.json").write_text(json.dumps({"101.jpg": {"status": "in_progress"}}))
        status, body = self.call("/api/run", {"command": "crime", "params": {}})
        self.assertEqual((status, body["error"], body["stuck"]), (409, "needs_confirmation", ["101.jpg"]))
        self.assertIsNone(self.ctx["job"])
        status, _ = self.call("/api/run", {"command": "crime", "params": {"confirm": True}})
        self.assertEqual(status, 200)
        self.assertIn("STDIN: y", self.wait_job()["lines"])

    def test_without_stuck_pages_nothing_is_answered(self):
        self.call("/api/run", {"command": "crime", "params": {}})
        self.assertFalse(any(line.startswith("STDIN") for line in self.wait_job()["lines"]))

    def test_one_job_at_a_time_and_stop(self):
        self.assertEqual(self.call("/api/run", {"command": "new_workbook", "params": {"read_missing": True}})[0], 200)
        time.sleep(0.3)
        self.assertEqual(self.call("/api/run", {"command": "conviction", "params": {}})[0], 409)
        self.call("/api/stop", {})
        job = self.wait_job()
        self.assertEqual(job["state"], "stopped")
        self.assertIn("interrupted", job["lines"])

    def test_migration_apply_needs_confirmation_and_preview_works(self):
        self.assertEqual(self.call("/api/run", {"command": "migration_apply", "params": {}})[0], 409)
        status, preview = self.call("/api/migration-preview")
        self.assertEqual((status, preview["carry_over"]), (200, {"race": 3}))


if __name__ == "__main__":
    unittest.main()
