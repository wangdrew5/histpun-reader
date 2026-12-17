"""Single-page convict cards: the card layout in the tracker, the prompt,
read_cards.py (reading, checks, the workbook) and the Cards tab's API.
Fake CLI and temp folders only: no Claude, no real cache or scans."""
import io
import json
import stat
import sys
import tempfile
import threading
import unittest
import urllib.request
from contextlib import redirect_stdout
from http.server import ThreadingHTTPServer
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import read_cards  # noqa: E402
import web_app  # noqa: E402
from card_workbook import CARD_COLUMNS, CARD_HEADINGS, estimate_birth_year  # noqa: E402
from common import list_images  # noqa: E402
from field_tracker import (CARD, CARD_FIELDS, FIELDS, NOT_ON_PAGE, PENDING, SKIPPED, TrackerError,  # noqa: E402
                           check_fields, get_record, load_tracker, save_tracker, store_fields)
from openpyxl import load_workbook  # noqa: E402
from prompts import CARD_FIELD_SPECS, build_card_prompt, build_card_schema, build_field_schema  # noqa: E402

# The sample card (Register Number 21399), as the user's columns expect it.
SAMPLE = {"name": "James Lee Davis", "age": "19", "birthplace": "Texas", "race": "Negro", "received_day": "18",
          "received_month": "October", "received_year": "1931", "sex": "Male", "parish": "Sabine",
          "home_address": "St. Augustine, Tex.", "crime": "Burglary of Dwelling", "sentence": "2 YEARS",
          "discharge_year": "1933", "occupation": "Farmer"}
EXPECTED_HEADINGS = ["Name", "Age", "Birth Year (Estimated)", "Birthplace", "Race", "Imprisonment Day",
                     "Imprisonment Month", "Imprisonment Year", "Sex", "Parish", "Home Address", "Crime", "Sentence",
                     "Discharge Year", "Occupation"]


def reading(values, review=()):
    rows = [{"row_number": 1, **{
        f: {"value": v, "status": "review" if f in review else "ok", "note": "faint" if f in review else ""}
        for f, v in values.items()}}]
    page = {"is_card_front": True, "reason": "card front"}
    return {"kind": "ok", "rows": rows, "structured": {"page": page, "rows": rows}}


def back_of_card():
    page = {"is_card_front": False, "reason": "back of card: blank with handwritten 'Reported' dates"}
    return {"kind": "ok", "rows": [], "structured": {"page": page, "rows": []}}


class Fixture(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        r = self.root = Path(self.tmp.name)
        (r / "cards").mkdir()
        self.cache = r / "card_cache.json"
        self.cfg = r / "cards.json"
        self.cfg.write_text(json.dumps({"images_folder": str(r / "cards"), "field_cache_file": str(self.cache)}))
        self.out = r / "card_records.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def img(self, name, content=None):
        p = self.root / "cards" / name
        p.write_bytes((content or name).encode())
        return p

    def seed(self, path, values, review=()):
        tracker = load_tracker(self.cache)
        rec, _ = get_record(tracker, path, CARD)
        store_fields(rec, {f: [{"value": v, "status": "review" if f in review else "ok",
                                "note": "faint" if f in review else ""}] for f, v in values.items()}, "seed")
        save_tracker(self.cache, tracker)

    def run_cli(self, *args, fake=None):
        argv = ["r", "--config", str(self.cfg), "--out", str(self.out), *args]
        boom = mock.Mock(side_effect=AssertionError("Claude must not be called"))
        with mock.patch.object(sys, "argv", argv), mock.patch.object(read_cards, "call_claude_vision", fake or boom), \
                redirect_stdout(io.StringIO()) as out:
            read_cards.main()
        return out.getvalue()

    def records(self):
        wb = load_workbook(self.out)
        return wb, list(wb["Records"].iter_rows(values_only=True))


class CardLayoutTest(Fixture):
    def test_card_record_has_only_card_fields_and_ledger_is_unchanged(self):
        tracker = load_tracker(self.cache)
        rec, _ = get_record(tracker, self.img("1.jpg"), CARD)
        self.assertEqual(set(rec["fields"]), set(CARD_FIELDS))
        self.assertTrue(all(v["status"] == PENDING for v in rec["fields"].values()))
        with self.assertRaises(TrackerError):
            check_fields(rec, ["offence"])  # a ledger field isn't on a card
        left, _ = get_record(tracker, self.img("100.jpg"), "left")
        self.assertEqual(set(left["fields"]), set(FIELDS))
        self.assertEqual(left["fields"]["offence"]["status"], NOT_ON_PAGE)

    def test_a_card_scan_is_never_read_as_a_ledger_half(self):
        tracker = load_tracker(self.cache)
        p = self.img("2.jpg")
        get_record(tracker, p, CARD)
        with self.assertRaises(TrackerError):
            get_record(tracker, p, "left")

    def test_list_images_keeps_odd_and_even_cards_and_webp(self):
        for n in ["2.jpg", "1.webp", "10.png", "notes.txt"]:
            self.img(n)
        self.assertEqual([p.name for p in list_images(self.root / "cards", CARD)], ["1.webp", "2.jpg", "10.png"])

    def test_prompt_and_schema_cover_every_card_field(self):
        self.assertEqual(set(CARD_FIELD_SPECS), set(CARD_FIELDS))
        prompt = build_card_prompt(list(CARD_FIELDS))
        self.assertIn("{image_path}", prompt)
        self.assertEqual(prompt.format(image_path="/x.jpg").count("/x.jpg"), 1)
        for f in CARD_FIELDS:
            self.assertIn(f"- {f}: ", prompt)
        self.assertIn("exactly ONE row", prompt)
        self.assertIn("Date Received", CARD_FIELD_SPECS["received_year"]["guide"])
        self.assertIn("Never take it from \"Expiration Full Time\"", CARD_FIELD_SPECS["discharge_year"]["guide"])
        self.assertEqual(build_field_schema(["name"])["properties"]["rows"]["items"]["required"], ["row_number", "name"])
        card_schema = build_card_schema(["name"])
        self.assertEqual(card_schema["required"], ["page", "rows"])
        self.assertEqual(card_schema["properties"]["page"]["required"], ["is_card_front", "reason"])
        self.assertIn("BACK of a card", prompt)
        self.assertNotIn("page", build_field_schema(["name"])["properties"])  # ledger schema unchanged

    def test_columns_are_the_requested_fifteen_in_order(self):
        self.assertEqual([CARD_HEADINGS[c] for c in CARD_COLUMNS], EXPECTED_HEADINGS)

    def test_birth_year_is_only_estimated_from_plain_numbers(self):
        self.assertEqual(estimate_birth_year("19", "1931"), ("1912", None))
        self.assertEqual(estimate_birth_year(" 40 ", "1899")[0], "1859")
        for age, year in [("19 1/2", "1931"), ("19", "31"), ("", "1931"), ("19", ""), ("about 20", "1931")]:
            with self.subTest(age=age, year=year):
                estimate, why = estimate_birth_year(age, year)
                self.assertIsNone(estimate)
                self.assertTrue(why)


class ReadCardsTest(Fixture):
    def test_default_build_makes_no_claude_calls(self):
        self.seed(self.img("21399.jpg"), SAMPLE)
        text = self.run_cli()
        self.assertIn("1 card(s) included", text)
        _, rows = self.records()
        self.assertEqual(list(rows[0]), [*EXPECTED_HEADINGS, "Status", "Notes", "Image"])
        self.assertEqual(list(rows[1]), ["James Lee Davis", "19", "1912", "Texas", "Negro", "18", "October", "1931",
                                         "Male", "Sabine", "St. Augustine, Tex.", "Burglary of Dwelling", "2 YEARS",
                                         "1933", "Farmer", "ok", None, "21399.jpg"])

    def test_read_missing_reads_each_card_once_with_only_missing_fields(self):
        a, b = self.img("1.jpg"), self.img("2.jpg")
        self.seed(b, {f: SAMPLE[f] for f in ["name", "age"]})
        asked = []

        def fake(img, folder, schema, prompt, on_row=None):
            wanted = schema["properties"]["rows"]["items"]["required"][1:]
            asked.append((img.name, wanted))
            self.assertIn("LOUISIANA STATE PENITENTIARY", prompt)
            return reading({f: SAMPLE[f] for f in wanted})
        self.run_cli("--read-missing", fake=fake)
        self.assertEqual(asked[0], ("1.jpg", list(CARD_FIELDS)))
        self.assertEqual(asked[1], ("2.jpg", [f for f in CARD_FIELDS if f not in ("name", "age")]))
        self.run_cli("--read-missing")  # everything saved: no calls (boom would fail)
        _, rows = self.records()
        self.assertEqual([r[-1] for r in rows[1:]], ["1.jpg", "2.jpg"])

    def test_more_than_one_row_is_rejected_and_nothing_is_saved(self):
        self.img("1.jpg")

        def fake(img, folder, schema, prompt, on_row=None):
            r = reading(SAMPLE)
            r["rows"].append({**r["rows"][0], "row_number": 2})
            return r
        text = self.run_cli("--read-missing", fake=fake)
        self.assertIn("expected exactly 1 row(s)", text)
        rec = next(iter(load_tracker(self.cache)["images"].values()))
        self.assertEqual({v["status"] for v in rec["fields"].values()}, {"error"})
        wb, rows = self.records()
        self.assertEqual(len(rows), 1)
        self.assertIn("expected exactly 1", dict(wb["Cards"].iter_rows(min_row=2, values_only=True))["1.jpg"])

    def test_back_of_card_is_skipped_once_and_never_sent_again(self):
        self.img("1.jpg")
        self.img("2.jpg")
        calls = []

        def fake(img, folder, schema, prompt, on_row=None):
            calls.append(img.name)
            return back_of_card() if img.name == "2.jpg" else reading(SAMPLE)
        text = self.run_cli("--read-missing", fake=fake)
        self.assertIn("SKIPPED 2.jpg: not a card front (back of card", text)
        self.assertEqual(calls, ["1.jpg", "2.jpg"])
        rec = load_tracker(self.cache)["images"][str((self.root / "cards" / "2.jpg").resolve())]
        self.assertEqual({v["status"] for v in rec["fields"].values()}, {SKIPPED})
        self.run_cli("--read-missing")  # nothing left to read: boom would fail on any call
        wb, rows = self.records()
        self.assertEqual([r[-1] for r in rows[1:]], ["1.jpg"])  # Image column, and only the front
        states = dict(wb["Cards"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(states["1.jpg"], "included")
        self.assertTrue(states["2.jpg"].startswith("skipped: not a card front"))
        with self.assertRaises(SystemExit) as cm:   # --only on a skipped scan: nothing to read
            self.run_cli("--read-missing", "--only", "2.jpg")
        self.assertIn("or it was skipped", str(cm.exception.code))

    def test_a_skipped_back_does_not_count_toward_two_errors_in_a_row(self):
        for n in ["1.jpg", "2.jpg", "3.jpg", "4.jpg"]:
            self.img(n)
        replies = {"1.jpg": {"kind": "error", "message": "boom"}, "2.jpg": back_of_card(),
                   "3.jpg": {"kind": "error", "message": "boom"}, "4.jpg": reading(SAMPLE)}
        text = self.run_cli("--read-missing", fake=lambda img, *a, **k: replies[img.name])
        self.assertNotIn("Two images in a row failed", text)
        self.assertIn("1 card(s) included", text)

    def test_signed_out_stops_at_once_and_loses_nothing(self):
        for n in ["1.jpg", "2.jpg", "3.jpg"]:
            self.img(n)
        calls = []

        def fake(img, *a, **k):
            calls.append(img.name)
            return {"kind": "signed_out", "message": "Failed to authenticate: OAuth session expired"}
        text = self.run_cli("--read-missing", fake=fake)
        self.assertEqual(calls, ["1.jpg"])
        self.assertIn("NOT SIGNED IN TO CLAUDE", text)
        self.assertIn("claude auth login", text)
        self.assertNotIn("ERROR on", text)
        statuses = {v["status"] for rec in load_tracker(self.cache)["images"].values() for v in rec["fields"].values()}
        self.assertEqual(statuses, {PENDING})
        # Signed back in: the same command reads it.
        text = self.run_cli("--read-missing", fake=lambda img, *a, **k: reading(SAMPLE))
        self.assertIn("3 card(s) included", text)

    def test_a_reading_without_a_page_verdict_is_rejected(self):
        self.img("1.jpg")

        def fake(img, folder, schema, prompt, on_row=None):
            r = reading(SAMPLE)
            del r["structured"]["page"]
            return r
        text = self.run_cli("--read-missing", fake=fake)
        self.assertIn("no valid page verdict", text)
        rec = next(iter(load_tracker(self.cache)["images"].values()))
        self.assertEqual({v["status"] for v in rec["fields"].values()}, {"error"})

    def test_review_cells_are_yellow_and_birth_year_follows_its_sources(self):
        self.seed(self.img("1.jpg"), SAMPLE, review=("age",))
        self.seed(self.img("2.jpg"), {**SAMPLE, "age": "19 1/2"})
        self.run_cli()
        wb, rows = self.records()
        ws = wb["Records"]
        self.assertEqual(rows[1][2], "1912")
        self.assertEqual(ws.cell(2, 2).fill.fgColor.rgb, "00FFFF00")  # Age uncertain
        self.assertEqual(ws.cell(2, 3).fill.fgColor.rgb, "00FFFF00")  # so is the estimate
        self.assertEqual(rows[1][15], "review")
        self.assertIn("Age: faint", rows[1][16])
        self.assertIsNone(rows[2][2])
        self.assertIn("not estimated (Age \"19 1/2\" isn't a plain number)", rows[2][16])

    def test_partly_read_card_is_grey_and_incomplete(self):
        self.seed(self.img("1.jpg"), {"name": "A B", "crime": "Larceny"})
        self.img("2.jpg")
        self.run_cli()
        wb, rows = self.records()
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[1][15], "incomplete")
        self.assertIn("not read yet: Age, Birthplace", rows[1][16])
        self.assertEqual(wb["Records"].cell(2, 2).fill.fgColor.rgb, "00D9D9D9")
        states = dict(wb["Cards"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(states, {"1.jpg": "included (some fields not read yet)", "2.jpg": "not read yet"})

    def test_replaced_scan_drops_out_until_read_again(self):
        p = self.img("1.jpg")
        self.seed(p, SAMPLE)
        p.write_bytes(b"re-photographed")
        self.run_cli()
        _, rows = self.records()
        self.assertEqual(len(rows), 1)

    def test_selection_flags_need_read_missing_and_known_cards(self):
        self.img("1.jpg")
        with self.assertRaises(SystemExit):
            self.run_cli("--only", "1.jpg")
        with self.assertRaises(SystemExit) as cm:
            self.run_cli("--read-missing", "--images", "nope.jpg")
        self.assertIn("nope.jpg", str(cm.exception.code))

    def test_refuses_the_ledger_cache_and_a_missing_folder(self):
        self.cfg.write_text(json.dumps({"images_folder": str(self.root / "cards"),
                                        "field_cache_file": str(read_cards.field_cache_path({}))}))
        with self.assertRaises(SystemExit) as cm:
            self.run_cli()
        self.assertIn("their own file", str(cm.exception.code))
        self.cfg.write_text(json.dumps({"images_folder": str(self.root / "missing")}))
        with self.assertRaises(SystemExit) as cm:
            self.run_cli()
        self.assertIn("Card scans folder not found", str(cm.exception.code))


class CardsWebTest(Fixture):
    def setUp(self):
        super().setUp()
        r = self.root
        for half in ("L", "R"):
            (r / half).mkdir()
        base = {"field_cache_file": str(r / "field_cache.json"), "workbook_path": str(r / "old.xlsx")}
        self.right_cfg, self.left_cfg = r / "right.json", r / "left.json"
        self.right_cfg.write_text(json.dumps({**base, "images_folder": str(r / "R"), "progress_file": str(r / "p.json")}))
        self.left_cfg.write_text(json.dumps({**base, "images_folder": str(r / "L"), "progress_file": str(r / "pc.json")}))
        self.fake_root = r / "project"
        self.fake_root.mkdir()
        for spec in web_app.COMMANDS.values():
            p = self.fake_root / spec["launcher"]
            p.write_text('#!/usr/bin/env bash\necho "ARGS: $*"\n')
            p.chmod(p.stat().st_mode | stat.S_IEXEC)
        self.card = self.img("21399.jpg")
        self.seed(self.card, {"name": "James Lee Davis", "age": "19"}, review=("age",))
        self.img("21400.jpg")
        back = self.img("21401.jpg")
        tracker = load_tracker(self.cache)
        rec, _ = get_record(tracker, back, CARD)
        from field_tracker import mark
        mark(rec, CARD_FIELDS, SKIPPED, "not a card front (back of card)")
        save_tracker(self.cache, tracker)
        self.ctx = web_app.make_context(self.right_cfg, self.left_cfg, root=self.fake_root, cards_config=self.cfg)
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), web_app.make_handler(self.ctx))
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def tearDown(self):
        job = self.ctx.get("job")
        if job and job["proc"].poll() is None:
            job["proc"].kill()
        self.server.shutdown()
        self.server.server_close()
        super().tearDown()

    def call(self, path, body=None):
        req = urllib.request.Request(f"http://127.0.0.1:{self.server.server_address[1]}{path}",
                                     headers={"X-Token": self.ctx["token"], "Content-Type": "application/json"},
                                     data=json.dumps(body).encode() if body is not None else None)
        try:
            with urllib.request.urlopen(req, timeout=10) as res:
                return res.status, json.loads(res.read())
        except urllib.error.HTTPError as e:
            with e:
                return e.code, json.loads(e.read() or b"{}")

    def test_status_lists_cards_and_their_fields(self):
        _, s = self.call("/api/status")
        cs = s["cards"]
        self.assertTrue(cs["configured"] and cs["folder_exists"])
        self.assertEqual([c["name"] for c in cs["cards"]], ["21399.jpg", "21400.jpg", "21401.jpg"])
        self.assertEqual(cs["cards"][2]["skipped"], "not a card front (back of card)")
        self.assertEqual(cs["totals"]["skipped"], 1)
        self.assertNotIn("skipped", cs["cards"][0])
        self.assertEqual(len(cs["fields"]), len(CARD_FIELDS))
        first = cs["cards"][0]["cells"]
        self.assertEqual((first["name"]["s"], first["age"]["s"], first["crime"]["s"]), ("done", "review", "pending"))
        self.assertIsNone(cs["cards"][1]["key"])
        self.assertEqual((cs["totals"]["done"], cs["totals"]["review"], cs["totals"]["total"]),
                         (2, 1, 2 * len(CARD_FIELDS)))
        self.assertIn("Card records", [o["label"] for o in s["outputs"]])
        self.assertEqual(s["images"], {"left": 0, "right": 0})  # cards never count as ledger scans
        self.assertNotIn("cards_read", [c["id"] for c in s["commands"]])

    def test_card_detail_needs_the_card_kind(self):
        key = urllib.request.quote(str(self.card.resolve()))
        status, d = self.call(f"/api/image?key={key}&kind=card")
        self.assertEqual(status, 200)
        self.assertEqual((d["half"], d["fields"]["name"]["rows"][0]["value"]), ("card", "James Lee Davis"))
        self.assertEqual(d["fields"]["received_day"]["label"], "Imprisonment Day")
        self.assertEqual(self.call(f"/api/image?key={key}")[0], 404)  # not a ledger image

    def test_card_commands_are_validated_and_use_the_card_config(self):
        self.assertEqual(self.call("/api/run", {"command": "cards_read", "params": {}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "cards_read", "params": {"images": ["101.jpg"]}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "cards_read", "params": {"images": ["../x.jpg"]}})[0], 400)
        self.assertEqual(self.call("/api/run", {"command": "cards_build", "params": {"images": ["21399.jpg"]}})[0], 400)
        status, _ = self.call("/api/run", {"command": "cards_read",
                                           "params": {"images": ["21400.jpg", "21399.jpg"], "out": "c.xlsx"}})
        self.assertEqual(status, 200)
        self.ctx["job"]["proc"].wait(10)
        _, body = self.call("/api/job")
        line = body["job"]["lines"][0]
        self.assertIn(f"--read-missing --config {self.cfg.resolve()}", line)
        self.assertIn(f"--out {self.fake_root / 'c.xlsx'}", line)
        self.assertIn("--images 21399.jpg,21400.jpg", line)

    def test_without_a_card_config_cards_are_off(self):
        ctx = web_app.make_context(self.right_cfg, self.left_cfg, root=self.fake_root)
        self.assertFalse(web_app.build_status(ctx)["cards"]["configured"])
        with self.assertRaises(ValueError):
            web_app.build_argv(ctx, "cards_build", {})


if __name__ == "__main__":
    unittest.main()
