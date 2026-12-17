#!/usr/bin/env python3
"""
Exports Occupation, Time of Conviction, and When Received from the right
halves (images/) into a standalone conviction_export.xlsx. Never writes to the main convict workbook.

Fields already done in the field cache are reused, so only missing fields
are read, and an image whose fields are all done costs no Claude call. The
export is rebuilt from the cache on every run.

Usage:
    ./run_conviction_export.sh                  # read what's missing, rebuild the export
    ./run_conviction_export.sh --only 101.jpg
    ./run_conviction_export.sh --limit 5
    ./run_conviction_export.sh --out other.xlsx  # fills a new file from the cache
"""
import argparse
import sys
from pathlib import Path

from claude_cli import call_claude_vision
from common import SCRIPTS_DIR, add_selection_args, configure_stdout, field_cache_path, load_config
from field_export import run_field_export
from field_tracker import TrackerError
from prompts import build_field_prompt, build_field_schema

FIELDS = ["occupation", "time_of_conviction", "when_received"]
HEADINGS = ["Occupation", "Time of Conviction", "When Received"]
HALF = "right"


def main():
    configure_stdout()
    ap = argparse.ArgumentParser()
    add_selection_args(ap, "config.json", "101.jpg")
    ap.add_argument("--out", default=str(SCRIPTS_DIR.parent / "conviction_export.xlsx"))
    args = ap.parse_args()

    config = load_config(args.config)
    images_folder = Path(config["images_folder"])
    if not images_folder.is_dir():
        sys.exit(f"Images folder not found: {images_folder}")

    def extract(img_path, fields, on_row):
        return call_claude_vision(img_path, images_folder, build_field_schema(fields),
                                  build_field_prompt(fields, HALF), on_row=on_row)

    try:
        run_field_export(fields=FIELDS, headings=HEADINGS, half=HALF, images_folder=images_folder,
                         tracker_path=field_cache_path(config), out_path=Path(args.out),
                         only=args.only, limit=args.limit, extract=extract)
    except TrackerError as exc:
        sys.exit(f"STOPPED: {exc}")


if __name__ == "__main__":
    main()
