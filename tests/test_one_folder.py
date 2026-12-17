"""All scans in one folder: even file numbers are left pages, odd numbers
right pages. Scans moved from images_complexion/ keep their finished fields."""
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from common import list_images, page_half  # noqa: E402
from field_export import pair_pages  # noqa: E402
from field_tracker import DONE, get_record, mark, moved_record  # noqa: E402


class OneFolderTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.images = self.root / "images"
        self.images.mkdir()
        for name in ("6.jpg", "7.jpg", "45.jpg", "90.jpg", "91_copy.jpg", "100.jpg", "101.jpg", "notes.jpg"):
            (self.images / name).write_bytes(name.encode())

    def test_even_is_left_odd_is_right(self):
        self.assertEqual(page_half(Path("90.jpg")), "left")
        self.assertEqual(page_half(Path("91_copy.jpg")), "right")
        self.assertIsNone(page_half(Path("notes.jpg")))
        self.assertEqual([p.name for p in list_images(self.images, "left")], ["6.jpg", "90.jpg", "100.jpg"])
        self.assertEqual([p.name for p in list_images(self.images, "right")], ["7.jpg", "45.jpg", "91_copy.jpg", "101.jpg"])
        self.assertEqual(len(list_images(self.images)), 8)          # no half: everything, as before

    def test_pages_pair_from_one_folder(self):
        pages = pair_pages(list_images(self.images, "left"), list_images(self.images, "right"))
        pairs = [(l.name if l else None, r.name if r else None) for l, r, _ in pages]
        self.assertIn(("6.jpg", "7.jpg"), pairs)
        self.assertIn(("90.jpg", "91_copy.jpg"), pairs)
        self.assertIn(("100.jpg", "101.jpg"), pairs)
        self.assertIn((None, "45.jpg"), pairs)                        # a right page without its left half

    def test_finished_fields_follow_a_moved_scan(self):
        old = self.root / "images_complexion"
        old.mkdir()
        (old / "90.jpg").write_bytes(b"90.jpg")                       # same bytes as images/90.jpg
        tracker = {"images": {}}
        rec, _ = get_record(tracker, old / "90.jpg", "left")
        mark(rec, ["age"], DONE)
        (old / "90.jpg").unlink()                                     # moved into images/
        self.assertIsNotNone(moved_record(tracker, self.images / "90.jpg", "left"))
        rec2, note = get_record(tracker, self.images / "90.jpg", "left")
        self.assertIs(rec2, rec)
        self.assertEqual(rec2["fields"]["age"]["status"], DONE)
        self.assertEqual(list(tracker["images"]), [str((self.images / "90.jpg").resolve())])
        self.assertEqual(rec2["folder"], str(self.images.resolve()))
        self.assertEqual(rec2["moved_from"][0]["path"], str((old / "90.jpg").resolve()))

    def test_a_changed_file_is_not_taken_for_the_moved_one(self):
        old = self.root / "images_complexion"
        old.mkdir()
        (old / "100.jpg").write_bytes(b"a different photo")
        tracker = {"images": {}}
        rec, _ = get_record(tracker, old / "100.jpg", "left")
        mark(rec, ["age"], DONE)
        (old / "100.jpg").unlink()
        rec2, _ = get_record(tracker, self.images / "100.jpg", "left")
        self.assertIsNot(rec2, rec)                                   # new record; the old one is kept as it was
        self.assertEqual(len(tracker["images"]), 2)


if __name__ == "__main__":
    unittest.main()
