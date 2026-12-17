#!/usr/bin/env python3
"""
Builds a NEW workbook from the field cache: one row per person, left half
joined to right half by page number, columns Name, Age, Race, Occupation,
Time of Conviction, Offence, Parish, Residence, Birthplace, When Received
(+ Status, Notes, source images, row). The old convict workbook is never
opened or changed.

By default only saved readings are used (no Claude calls). --read-missing
first reads whichever of the ten fields aren't done yet -- each half's
missing fields in one call per image, with the same checks and error policy
as the other exports -- then builds.

Usage:
    ./run_new_workbook.sh                          # from saved readings only
    ./run_new_workbook.sh --out records_v2.xlsx
    ./run_new_workbook.sh --read-missing --limit 2 # read what's missing on 2 images per half, then build
    ./run_new_workbook.sh --read-missing --only 100.jpg
    ./run_new_workbook.sh --read-missing --fields age,race --images 90.jpg,92.jpg
                                                   # just these columns on just these scans

--fields picks which of the ten columns to read (default: all). Each column
is on one half: Name, Age, Race, Birthplace on the left (even-numbered)
scans, the rest on the right (odd-numbered) scans. --images picks the scans;
they're read in number order, left pages first, then right pages. Columns
already saved for a scan are never read again.
"""
import argparse
import sys
from pathlib import Path

from claude_cli import call_claude_vision
from common import SCRIPTS_DIR, configure_stdout, field_cache_path, list_images, load_config
from common import page_half
from field_export import WORKBOOK_FIELDS, WORKBOOK_HEADINGS, run_field_export, write_new_workbook
from field_tracker import HALF_FIELDS, TrackerError, load_tracker, save_tracker
from prompts import build_field_prompt, build_field_schema


def p_half(name: str):
    return page_half(Path(name))


def main():
    configure_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(SCRIPTS_DIR.parent / "convict_records_new.xlsx"))
    ap.add_argument("--read-missing", action="store_true",
                    help="read fields that aren't saved yet before building (uses Claude)")
    ap.add_argument("--only", default=None, help="with --read-missing: read only this image (e.g. 100.jpg)")
    ap.add_argument("--limit", type=int, default=None, help="with --read-missing: at most N images per half")
    ap.add_argument("--fields", default=None,
                    help=f"with --read-missing: only these columns (comma-separated): {', '.join(WORKBOOK_FIELDS)}")
    ap.add_argument("--images", default=None,
                    help="with --read-missing: only these scans (comma-separated file names, e.g. 90.jpg,91.jpg)")
    ap.add_argument("--config", default=str(SCRIPTS_DIR / "config.json"), help="right halves (images/)")
    ap.add_argument("--complexion-config", default=str(SCRIPTS_DIR / "config_complexion.json"),
                    help="left halves (images_complexion/)")
    args = ap.parse_args()

    right_cfg, left_cfg = load_config(args.config), load_config(args.complexion_config)
    tracker_path = field_cache_path(right_cfg)
    if field_cache_path(left_cfg) != tracker_path:
        sys.exit("The two configs point at different field_cache_file paths; make them the same first.")
    folders = {"left": Path(left_cfg["images_folder"]), "right": Path(right_cfg["images_folder"])}
    for folder in folders.values():
        if not folder.is_dir():
            sys.exit(f"Images folder not found: {folder}")
    out_path = Path(args.out)
    if (args.only or args.limit or args.fields or args.images) and not args.read_missing:
        sys.exit("--only, --limit, --fields and --images choose what to READ; use them with --read-missing.")
    wanted_fields = [f.strip() for f in (args.fields or "").split(",") if f.strip()] or list(WORKBOOK_FIELDS)
    bad = [f for f in wanted_fields if f not in WORKBOOK_FIELDS]
    if bad:
        sys.exit(f"unknown column(s) {', '.join(bad)}; columns are: {', '.join(WORKBOOK_FIELDS)}")
    names = None
    if args.images:
        names = {n.strip() for n in args.images.split(",") if n.strip()}
        missing = sorted(n for n in names if not any((f / n).is_file() for f in folders.values()))
        if missing:
            sys.exit(f"not in the scan folder(s): {', '.join(missing)}")

    def rebuild(tracker):
        result = write_new_workbook(tracker, list_images(folders["left"], "left"), list_images(folders["right"], "right"), out_path)
        return result["included"]

    try:
        if args.read_missing:
            for half in ("left", "right"):
                folder = folders[half]
                if args.only and not (folder / args.only).is_file():
                    continue
                fields = [f for f in WORKBOOK_FIELDS if f in HALF_FIELDS[half] and f in wanted_fields]
                headings = [h for f, h in zip(WORKBOOK_FIELDS, WORKBOOK_HEADINGS) if f in fields]
                half_names = None if names is None else {
                    n for n in names if p_half(n) == half and (folder / n).is_file()}
                if not fields or half_names == set():
                    continue
                pages_word = "left (even-numbered)" if half == "left" else "right (odd-numbered)"
                print(f"--- {pages_word} pages: {', '.join(headings)}"
                      + (f" on {len(half_names)} scan(s)" if half_names is not None else ""))

                def extract(img_path, wanted, on_row, _half=half, _folder=folder):
                    return call_claude_vision(img_path, _folder, build_field_schema(wanted),
                                              build_field_prompt(wanted, _half), on_row=on_row)
                try:
                    summary = run_field_export(fields=fields, headings=headings, half=half, images_folder=folder,
                                               tracker_path=tracker_path, out_path=out_path, only=args.only,
                                               limit=args.limit, extract=extract, write_output=rebuild,
                                               names=half_names)
                except SystemExit as exc:  # e.g. --only on an image whose fields are all done
                    print(exc)
                    continue
                if summary["stopped"]:
                    print("Stopped before the other half; the workbook was rebuilt from what's saved.")
                    break
            if args.only and not any((folders[h] / args.only).is_file() for h in folders):
                sys.exit(f"'{args.only}' isn't in {folders['left']} or {folders['right']}")

        tracker = load_tracker(tracker_path)
        result = write_new_workbook(tracker, list_images(folders["left"], "left"), list_images(folders["right"], "right"), out_path)
        save_tracker(tracker_path, tracker)  # records any new or changed images seen while building
    except TrackerError as exc:
        sys.exit(f"STOPPED: {exc}")

    waiting = [p for p in result["pages"] if not p[3].startswith("included")]
    print(f"\nBuilt {out_path}: {result['included']} page(s) included, {len(waiting)} not yet "
          f"(see its \"Pages\" sheet). The old workbook was not touched.")


if __name__ == "__main__":
    main()
