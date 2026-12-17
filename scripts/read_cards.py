#!/usr/bin/env python3
"""
Single-page convict cards ("LOUISIANA STATE PENITENTIARY" record cards, one
prisoner per scan): reads them into the card cache and builds
card_records.xlsx, one row per card. Separate from the two-half ledger: its
own scan folder, its own cache file (card_cache.json), its own workbook. The
ledger's field cache and both workbooks are never opened.

By default only saved readings are used (no Claude calls). --read-missing
first reads whichever card fields aren't saved yet -- all of one card's
missing fields in one Claude call -- with the same checks and error policy as
the ledger exports (a card whose reading fails is skipped, two failures in a
row stop the run), then builds.

Usage:
    ./run_cards.sh                              # build from saved readings only
    ./run_cards.sh --read-missing               # read every card not fully read, then build
    ./run_cards.sh --read-missing --limit 3
    ./run_cards.sh --read-missing --only 21399.jpg
    ./run_cards.sh --read-missing --images 1.jpg,2.jpg
    ./run_cards.sh --out cards_v2.xlsx

Each scan is first checked to be the FRONT of a card. A card's blank back
(or anything else) is marked skipped and never sent again. A front must
come back as exactly one person. Birth Year (Estimated) is
never read: it is Imprisonment Year minus Age, worked out when the workbook
is built.
"""
import argparse
import sys
from pathlib import Path

from card_workbook import CARD_HEADINGS, write_card_workbook
from claude_cli import call_claude_vision
from common import SCRIPTS_DIR, configure_stdout, field_cache_path, list_images, load_config
from field_export import run_field_export
from field_tracker import CARD, CARD_FIELDS, MalformedReading, TrackerError, load_tracker, save_tracker
from prompts import build_card_prompt, build_card_schema

DEFAULT_OUT = SCRIPTS_DIR.parent / "card_records.xlsx"


def card_cache_path(config: dict) -> Path:
    """The card cache. It must be its own file: card records never share the
    ledger's field_cache.json."""
    path = Path(config.get("field_cache_file") or SCRIPTS_DIR.parent / "card_cache.json")
    if path.resolve() == field_cache_path({}).resolve():
        sys.exit("config_cards.json points field_cache_file at the ledger's field_cache.json; "
                 "give the cards their own file (e.g. card_cache.json).")
    return path


def not_a_card_front(result):
    """skip_page hook: the reason when Claude says the scan isn't a card
    front (e.g. a card's blank back), else None."""
    page = (result.get("structured") or {}).get("page")
    if not isinstance(page, dict) or not isinstance(page.get("is_card_front"), bool):
        raise MalformedReading(f"the reading has no valid page verdict: {page!r}")
    if page["is_card_front"]:
        return None
    reason = str(page.get("reason") or "").strip()
    return f"not a card front ({reason})" if reason else "not a card front"


def main():
    configure_stdout()
    ap = argparse.ArgumentParser(description="Read single-page convict cards and build card_records.xlsx.")
    ap.add_argument("--out", default=str(DEFAULT_OUT))
    ap.add_argument("--read-missing", action="store_true",
                    help="read card fields that aren't saved yet before building (uses Claude)")
    ap.add_argument("--only", default=None, help="with --read-missing: read only this card (e.g. 21399.jpg)")
    ap.add_argument("--limit", type=int, default=None, help="with --read-missing: at most N cards")
    ap.add_argument("--images", default=None,
                    help="with --read-missing: only these cards (comma-separated file names)")
    ap.add_argument("--config", default=str(SCRIPTS_DIR / "config_cards.json"))
    args = ap.parse_args()

    config = load_config(args.config)
    folder = Path(config["images_folder"])
    if not folder.is_dir():
        sys.exit(f"Card scans folder not found: {folder}\n"
                 f"Create it and put the card scans in it, or change images_folder in {args.config}.")
    tracker_path = card_cache_path(config)
    out_path = Path(args.out)
    if (args.only or args.limit or args.images) and not args.read_missing:
        sys.exit("--only, --limit and --images choose what to READ; use them with --read-missing.")
    names = None
    if args.images:
        names = {n.strip() for n in args.images.split(",") if n.strip()}
        missing = sorted(n for n in names if not (folder / n).is_file())
        if missing:
            sys.exit(f"not in {folder}: {', '.join(missing)}")

    def rebuild(tracker):
        return write_card_workbook(tracker, list_images(folder, CARD), out_path)["included"]

    def extract(img_path, wanted, on_row):
        return call_claude_vision(img_path, folder, build_card_schema(wanted), build_card_prompt(wanted),
                                  on_row=on_row)

    try:
        if args.read_missing:
            print(f"--- cards in {folder}")
            run_field_export(fields=list(CARD_FIELDS), headings=[CARD_HEADINGS[f] for f in CARD_FIELDS],
                             half=CARD, images_folder=folder, tracker_path=tracker_path, out_path=out_path,
                             only=args.only, limit=args.limit, extract=extract, write_output=rebuild,
                             names=names, exact_rows=1, skip_page=not_a_card_front)
        tracker = load_tracker(tracker_path)
        result = write_card_workbook(tracker, list_images(folder, CARD), out_path)
        save_tracker(tracker_path, tracker)  # records any new or changed scans seen while building
    except TrackerError as exc:
        sys.exit(f"STOPPED: {exc}")

    skipped = [c for c in result["cards"] if c[1].startswith("skipped")]
    waiting = [c for c in result["cards"] if not c[1].startswith(("included", "skipped"))]
    print(f"\nBuilt {out_path}: {result['included']} card(s) included, {len(waiting)} not yet, "
          f"{len(skipped)} skipped as not a card front (see its \"Cards\" sheet). "
          f"The ledger workbooks were not touched.")


if __name__ == "__main__":
    main()
