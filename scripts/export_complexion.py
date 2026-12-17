#!/usr/bin/env python3
"""
Reads every image in the complexion folder and writes a standalone
spreadsheet with two columns -- Image, Complexion -- one row per person,
top to bottom. Meant for copy/pasting into another sheet by hand.

Does NOT open Excel, touch the main workbook, or use either progress file.
Readings are saved to the shared field cache (as the "race" field) before
the export is written, and the export is rebuilt from the cache each run:
an image whose race is done costs no Claude call, and a new --out is filled
from the cache. Rows already in an existing export for images the cache
doesn't know yet (from before the cache existed) are kept as they are and
those images aren't re-read. Uncertain/illegible cells are highlighted
yellow.

Usage:
    ./run_complexion_export.sh                 # all images not yet read
    ./run_complexion_export.sh --only 98.jpg   # just one image
    ./run_complexion_export.sh --limit 2
"""
import argparse
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from claude_cli import call_claude_vision
from common import (
    SCRIPTS_DIR,
    add_selection_args,
    configure_stdout,
    field_cache_path,
    list_images,
    load_config,
    natural_key,
    now_iso,
    select_images,
)
from field_export import REVIEW_FILL, save_workbook_atomic
from field_tracker import (
    AlignmentMismatch,
    ERROR,
    IN_PROGRESS,
    MalformedReading,
    PENDING,
    TrackerError,
    field_rows,
    from_complexion_rows,
    get_record,
    is_done,
    load_tracker,
    mark,
    save_tracker,
    store_fields,
)
from prompts import COMPLEXION_PROMPT_TEMPLATE, COMPLEXION_SCHEMA


def read_legacy_rows(path: Path) -> dict:
    """{image: [(complexion, highlighted), ...]} from an existing export."""
    rows = {}
    if not path.is_file():
        return rows
    ws = load_workbook(path).active
    for r in range(2, ws.max_row + 1):
        image = ws.cell(r, 1).value
        if not image:
            continue
        cell = ws.cell(r, 2)
        highlighted = cell.fill is not None and cell.fill.fgColor.rgb not in (None, "00000000")
        rows.setdefault(str(image), []).append((cell.value if cell.value is not None else "", highlighted))
    return rows


def write_output(out_path: Path, tracker: dict, images: list, legacy: dict) -> int:
    """Rebuilds the export: cached race readings for this folder, plus legacy
    rows for images the cache doesn't have; ordered by image, then row."""
    blocks = {}
    for p in images:
        rec = tracker["images"].get(str(p.resolve()))
        if rec and rec["half"] == "left" and is_done(rec, "race"):
            blocks[p.name] = [(c["value"], c["status"] != "ok") for c in field_rows(rec, "race")]
    for name, rows in legacy.items():
        blocks.setdefault(name, rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "Complexion"
    ws.append(["Image", "Complexion"])
    ws["A1"].font = ws["B1"].font = Font(bold=True)
    for name in sorted(blocks, key=lambda n: natural_key(Path(n))):
        for value, highlighted in blocks[name]:
            ws.append([name, value])
            if highlighted:
                ws.cell(ws.max_row, 2).fill = REVIEW_FILL
    save_workbook_atomic(wb, out_path)
    return len(blocks)


def main():
    configure_stdout()
    ap = argparse.ArgumentParser()
    add_selection_args(ap, "config_complexion.json", "98.jpg")
    ap.add_argument("--out", default=str(SCRIPTS_DIR.parent / "complexion_export.xlsx"))
    args = ap.parse_args()

    config = load_config(args.config)
    images_folder = Path(config["images_folder"])
    out_path = Path(args.out)
    tracker_path = field_cache_path(config)

    if not images_folder.is_dir():
        sys.exit(f"Images folder not found: {images_folder}")

    try:
        tracker = load_tracker(tracker_path)
        images = list_images(images_folder, "left")   # complexion is on the left (even) pages
        records = {}
        for p in images:
            rec, note = get_record(tracker, p, "left")
            if note:
                print(f"NOTE: {note}")
            records[p.name] = rec
    except TrackerError as exc:
        sys.exit(f"STOPPED: {exc}")
    save_tracker(tracker_path, tracker)

    legacy = read_legacy_rows(out_path)

    def is_finished(p):
        return is_done(records[p.name], "race") or p.name in legacy

    todo = select_images(images, is_finished, args.only, args.limit, images_folder,
                         f"'{{name}}' is already read (field cache) or already in {out_path}. "
                         f"Delete its rows there / set its race status to \"pending\" in "
                         f"{tracker_path} to redo it.")

    if not todo:
        count = write_output(out_path, tracker, images, legacy)
        print(f"Nothing to read -- {out_path} rebuilt from saved readings ({count} image(s)).")
        return

    print(f"Exporting {len(todo)} image(s) to {out_path}")
    flagged_total = 0
    consecutive_errors = 0

    for n, img_path in enumerate(todo, 1):
        rec = records[img_path.name]
        print(f"[{n}/{len(todo)}] {img_path.name} ...")
        mark(rec, ["race"], IN_PROGRESS)
        save_tracker(tracker_path, tracker)

        def on_row(i, _img=img_path.name):
            print(f"    reading row {i} of {_img} ...")

        result = call_claude_vision(img_path, images_folder, COMPLEXION_SCHEMA, COMPLEXION_PROMPT_TEMPLATE, on_row=on_row)

        if result["kind"] == "rate_limit":
            mark(rec, ["race"], PENDING)
            save_tracker(tracker_path, tracker)
            print("SUBSCRIPTION LIMIT REACHED.")
            print(f"  {result['message'].strip()}")
            print("Re-run the same command after the reset -- finished images are skipped.")
            break
        try:
            if result["kind"] == "error":
                raise MalformedReading(result["message"])
            store_fields(rec, from_complexion_rows(result["rows"]), source=f"complexion export {now_iso()}")
        except AlignmentMismatch as exc:
            mark(rec, ["race"], ERROR, str(exc), rejected=result.get("rows"))
            save_tracker(tracker_path, tracker)
            print(f"STOPPED: {exc}")
            break
        except MalformedReading as exc:
            mark(rec, ["race"], ERROR, str(exc)[:2000])
            save_tracker(tracker_path, tracker)
            # Keeps going past one bad image, but two in a row usually means
            # something global (e.g. logged out), not the images.
            print(f"ERROR on {img_path.name}: {str(exc)[:500]}")
            consecutive_errors += 1
            if consecutive_errors >= 2:
                print("Two images in a row failed -- this is probably not the images themselves "
                      "(e.g. not logged in). Stopping; fix it and re-run the same command.")
                break
            print("Skipping it and moving on.")
            continue
        consecutive_errors = 0
        save_tracker(tracker_path, tracker)  # the reading is durable before the export is written

        rows = field_rows(rec, "race")
        flagged = sum(c["status"] != "ok" for c in rows)
        write_output(out_path, tracker, images, legacy)  # rewrite after every image so nothing is lost
        flagged_total += flagged
        print(f"OK ({len(rows)} rows, {flagged} uncertain)")

    count = write_output(out_path, tracker, images, legacy)
    print(f"\nDone. Saved: {out_path}  ({count} image(s); {flagged_total} new uncertain cell(s) highlighted yellow)")


if __name__ == "__main__":
    main()
