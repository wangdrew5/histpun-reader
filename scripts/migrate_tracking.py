#!/usr/bin/env python3
"""
One-time migration of the old per-image progress files into the per-field
cache (field_cache.json). Previews by default; writes only with --apply.

What can be carried over, and from where:
- offence / parish / residence (right halves): from the main workbook, for a
  page that progress.json marks done AND whose File Name rows form exactly
  one block with exactly the recorded row count. Those cells are what the
  crime pipeline wrote (plus any hand corrections).
- race (left halves): from complexion_export.xlsx, where each image's rows
  are one contiguous block (highlighted cells become "review"), and from
  readings an older complexion run left in progress_complexion.json
  ("extracted").

Nothing else is assumed: a legacy "done" with only a row range carries no
values. The workbook's Race column is NOT used -- its rows can't be tied to
images reliably. Every page that can't be carried over is listed with the
missing evidence. Fields already done in the cache are never overwritten.

Reads the old files only; never changes progress.json,
progress_complexion.json, the workbook, or any export. --apply backs up an
existing field_cache.json first.

Usage:
    ./run_tracking_migration.sh            # preview
    ./run_tracking_migration.sh --apply
"""
import argparse
import copy
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from common import (
    SCRIPTS_DIR,
    configure_stdout,
    field_cache_path,
    load_config,
    load_progress,
    natural_key,
)
from field_tracker import (
    AlignmentMismatch,
    TrackerError,
    get_record,
    is_done,
    load_tracker,
    save_tracker,
    store_fields,
)

CRIME_COLUMNS = {"offence": "Crime", "parish": "Parish", "residence": "Home Address"}
HIGHLIGHT_NOTE = "uncertain (highlighted in complexion_export.xlsx; the original note wasn't kept)"


def _text(v) -> str:
    return "" if v is None else str(v)


def parse_status_note(cell) -> tuple:
    """Status Notes cell -> (status, note) for the crime fields. Segments the
    complexion pipeline appended ("complexion: ...") are about Race, not
    these fields, and are dropped."""
    text = _text(cell).strip()
    if not text or text.upper() == "OK":
        return "ok", ""
    if text.upper().startswith("REVIEW"):
        parts = [p.strip() for p in text[len("REVIEW"):].lstrip(" :").split(";") if p.strip()]
        own = [p for p in parts if not p.lower().startswith("complexion")]
        if parts and not own:
            return "ok", ""  # only the complexion pipeline's note
        return "review", "; ".join(own)
    return "review", f"Status Notes: {text}"


def workbook_blocks(workbook_path: Path) -> dict:
    """{file name: [(first_row, [row values by header]), ...contiguous blocks]}"""
    ws = load_workbook(workbook_path, read_only=True, data_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = {str(h).strip(): i for i, h in enumerate(next(rows)) if h}
    missing = [h for h in ["File Name", "Status Notes", *CRIME_COLUMNS.values()] if h not in header]
    if missing:
        raise SystemExit(f"Workbook is missing column(s) {missing}")
    blocks = {}
    prev = None
    for n, row in enumerate(rows, start=2):
        name = _text(row[header["File Name"]]).strip() if header["File Name"] < len(row) else ""
        record = {h: (row[i] if i < len(row) else None) for h, i in header.items()}
        if name and name == prev:
            blocks[name][-1][1].append(record)
        elif name:
            blocks.setdefault(name, []).append((n, [record]))
        prev = name or None
    return blocks


def export_blocks(export_path: Path) -> dict:
    """{image: [contiguous blocks of [(value, highlighted)]]} from the old 2-column export."""
    blocks = {}
    if not export_path.is_file():
        return blocks
    ws = load_workbook(export_path).active
    prev = None
    for r in range(2, ws.max_row + 1):
        name = _text(ws.cell(r, 1).value).strip()
        if not name:
            prev = None
            continue
        cell = ws.cell(r, 2)
        item = (_text(cell.value), cell.fill is not None and cell.fill.fgColor.rgb not in (None, "00000000"))
        if name == prev:
            blocks[name][-1].append(item)
        else:
            blocks.setdefault(name, []).append([item])
        prev = name
    return blocks


def plan_migration(crime_progress, complexion_progress, crime_images: Path, complexion_images: Path,
                   workbook_path: Path, export_path: Path) -> dict:
    """Pure planning step: what to cache, what needs a human, and notes."""
    plan = {"cache": [], "reconcile": [], "info": []}

    def reconcile(image, fields, reason):
        plan["reconcile"].append({"image": image, "fields": fields, "reason": reason})

    # --- crime pipeline: offence / parish / residence -----------------------------
    blocks = workbook_blocks(workbook_path) if workbook_path.is_file() else {}
    if not workbook_path.is_file():
        plan["info"].append(f"workbook not found at {workbook_path}; no crime fields can be carried over")
    drifted = 0
    for name in sorted(crime_progress, key=lambda n: natural_key(Path(n))):
        entry = crime_progress[name]
        fields = "offence/parish/residence"
        status = entry.get("status")
        if status == "in_progress":
            reconcile(name, fields, "interrupted workbook write (in_progress): check the last rows of the "
                                    "sheet by hand before re-running the crime pipeline; no reading was saved")
            continue
        if status != "done":
            plan["info"].append(f"{name}: {status} in progress.json -- nothing to carry over; the crime "
                                f"pipeline will read it")
            continue
        image = crime_images / name
        if not image.is_file():
            reconcile(name, fields, f"marked done, but the image isn't in {crime_images}, so values can't "
                                    f"be tied to a scan")
            continue
        found = blocks.get(name, [])
        if not found:
            reconcile(name, fields, "marked done, but no workbook row has this File Name (e.g. rows "
                                    "entered by hand); fill in File Name or leave these fields to be re-read")
            continue
        if len(found) > 1:
            where = ", ".join(f"row {first}" for first, _ in found)
            reconcile(name, fields, f"its File Name rows are split into {len(found)} blocks ({where}); "
                                    f"put them back together first")
            continue
        first, rows = found[0]
        expected = entry.get("rows_written")
        if len(rows) != expected:
            reconcile(name, fields, f"the workbook has {len(rows)} rows for it (from row {first}) but "
                                    f"progress.json recorded {expected}; check against the image")
            continue
        if entry.get("excel_rows") and entry["excel_rows"][0] != first:
            drifted += 1
        values = {f: [] for f in CRIME_COLUMNS}
        for record in rows:
            status_, note = parse_status_note(record["Status Notes"])
            for f, column in CRIME_COLUMNS.items():
                values[f].append({"value": _text(record[column]), "status": status_, "note": note})
        plan["cache"].append({"image": str(image), "name": name, "half": "right", "values": values,
                              "source": f"migrated from workbook rows {first}-{first + len(rows) - 1}"})
    if drifted:
        plan["info"].append(f"{drifted} crime page(s) sit at different rows than progress.json records. "
                            f"Their values were taken from their File Name rows, but the complexion pipeline "
                            f"will stop on them until progress.json is corrected.")

    # --- race: old export, then readings saved by older complexion runs ----------
    exported = export_blocks(export_path)
    if not export_path.is_file():
        plan["info"].append(f"no complexion export at {export_path}")
    race_from = {}
    for name, found in exported.items():
        image = complexion_images / name
        if not image.is_file():
            reconcile(name, "race", f"in {export_path.name}, but the image isn't in {complexion_images}")
        elif len(found) > 1:
            reconcile(name, "race", f"its rows in {export_path.name} are split into {len(found)} blocks")
        else:
            race_from[name] = ([{"value": v, "status": "review" if hi else "ok",
                                 "note": HIGHLIGHT_NOTE if hi else ""} for v, hi in found[0]],
                               f"migrated from {export_path.name}")
    for name, entry in complexion_progress.items():
        if not isinstance(entry, dict):
            continue
        status = entry.get("status")
        rows = entry.get("extracted")
        if isinstance(rows, list) and rows:
            values = [{"value": _text(r.get("complexion")),
                       "status": r.get("status") if r.get("status") in ("ok", "review") else "review",
                       "note": (r.get("notes") or "").strip()} for r in rows]
            if name in race_from:
                if [v["value"] for v in values] != [v["value"] for v in race_from[name][0]]:
                    del race_from[name]
                    reconcile(name, "race", f"{export_path.name} and the reading saved in "
                                            f"progress_complexion.json disagree; decide which is right")
            elif (complexion_images / name).is_file():
                race_from[name] = (values, "migrated from progress_complexion.json (saved reading)")
            else:
                reconcile(name, "race", f"has a saved reading but the image isn't in {complexion_images}")
        elif status == "done" and name not in race_from:
            plan["info"].append(f"{name}: written to the workbook earlier, but no reading was saved and it's "
                                f"not in {export_path.name} -- race stays pending (the workbook's Race column "
                                f"can't be tied to rows reliably)")
        elif status not in ("done", None) and name not in race_from:
            plan["info"].append(f"{name}: {status} in progress_complexion.json -- nothing to carry over")
    for name in sorted(race_from, key=lambda n: natural_key(Path(n))):
        values, source = race_from[name]
        plan["cache"].append({"image": str(complexion_images / name), "name": name, "half": "left",
                              "values": {"race": values}, "source": source})
    return plan


def apply_plan(tracker: dict, plan: dict) -> list:
    """Adds planned fields to the tracker (in place); returns what was skipped."""
    skipped = []
    for item in plan["cache"]:
        try:
            rec, _note = get_record(tracker, Path(item["image"]), item["half"])
        except TrackerError as exc:
            skipped.append(f"{item['name']}: {exc}")
            continue
        new = {f: v for f, v in item["values"].items() if not is_done(rec, f)}
        if len(new) < len(item["values"]):
            skipped.append(f"{item['name']}: {', '.join(sorted(set(item['values']) - set(new)))} already "
                           f"done in the cache -- kept as is")
        if not new:
            continue
        try:
            store_fields(rec, new, source=item["source"])
        except AlignmentMismatch as exc:
            skipped.append(str(exc))
    return skipped


def print_plan(plan: dict, skipped: list):
    by_field = {}
    for item in plan["cache"]:
        for f in item["values"]:
            by_field[f] = by_field.get(f, 0) + 1
    print("WILL CARRY OVER (from existing, already-written results):")
    for f, n in sorted(by_field.items()):
        print(f"  {f}: {n} image(s)")
    if not by_field:
        print("  nothing")
    print(f"\nNEEDS RECONCILIATION ({len(plan['reconcile'])}) -- not carried over; nothing is re-read "
          f"automatically for workbook pages already marked done:")
    for r in plan["reconcile"]:
        print(f"  - {r['image']} [{r['fields']}]: {r['reason']}")
    if plan["info"]:
        print(f"\nNOTES ({len(plan['info'])}):")
        for line in plan["info"]:
            print(f"  - {line}")
    if skipped:
        print(f"\nSKIPPED WHEN MERGING INTO THE EXISTING CACHE ({len(skipped)}):")
        for line in skipped:
            print(f"  - {line}")


def main():
    configure_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true", help="write field_cache.json (default: preview only)")
    ap.add_argument("--config", default=str(SCRIPTS_DIR / "config.json"))
    ap.add_argument("--complexion-config", default=str(SCRIPTS_DIR / "config_complexion.json"))
    ap.add_argument("--complexion-export", default=str(SCRIPTS_DIR.parent / "complexion_export.xlsx"))
    ap.add_argument("--json", action="store_true", help="print the preview as JSON (never writes)")
    args = ap.parse_args()
    if args.json and args.apply:
        sys.exit("--json is a preview; it can't be combined with --apply")

    crime_cfg = load_config(args.config)
    comp_cfg = load_config(args.complexion_config)
    tracker_path = field_cache_path(crime_cfg)
    if field_cache_path(comp_cfg) != tracker_path:
        sys.exit("The two configs point at different field_cache_file paths; make them the same first.")

    if not args.json:
        print(f"Reading (never changing): {crime_cfg['progress_file']}, {comp_cfg['progress_file']}, "
              f"{crime_cfg['workbook_path']}, {args.complexion_export}")
        print("Note: the workbook is read from disk. Save it in Excel first, or unsaved edits won't be seen.\n")
    plan = plan_migration(load_progress(Path(crime_cfg["progress_file"])),
                          load_progress(Path(comp_cfg["progress_file"])),
                          Path(crime_cfg["images_folder"]), Path(comp_cfg["images_folder"]),
                          Path(crime_cfg["workbook_path"]), Path(args.complexion_export))
    try:
        tracker = load_tracker(tracker_path)
    except TrackerError as exc:
        sys.exit(f"STOPPED: {exc}")
    preview = copy.deepcopy(tracker)
    skipped = apply_plan(preview, plan)
    if args.json:
        by_field = {}
        for item in plan["cache"]:
            for f in item["values"]:
                by_field[f] = by_field.get(f, 0) + 1
        print(json.dumps({"carry_over": by_field, "reconcile": plan["reconcile"],
                          "info": plan["info"], "skipped": skipped}))
        return
    print_plan(plan, skipped)

    if not args.apply:
        print(f"\nPreview only -- nothing written. Re-run with --apply to write {tracker_path}.")
        return
    if tracker_path.is_file():
        backup_dir = Path(crime_cfg["backup_dir"])
        backup_dir.mkdir(parents=True, exist_ok=True)
        dest = backup_dir / f"field_cache_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        shutil.copy2(tracker_path, dest)
        print(f"\nBacked up the existing cache to {dest}")
    save_tracker(tracker_path, preview)
    print(f"\nWrote {tracker_path}. The old progress files and exports were not changed.")


if __name__ == "__main__":
    main()
