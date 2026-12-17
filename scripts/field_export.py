"""Engine for the standalone per-field exports (age/birthplace, conviction).

Extraction and output are separate steps:
1. For each selected image, read only the requested fields that aren't done
   yet, validate the reading, and save it to the field cache first.
2. Rebuild the whole export workbook from the cache -- every image in the
   folder whose requested fields are all done -- ordered by image then row,
   and swap it in atomically.

So a new --out, or a retry after a failed save, is filled entirely from the
cache with no Claude calls, and re-runs can't duplicate or reorder rows.
No Excel automation (xlwings) here: these exports never touch the main
workbook.
"""
import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from common import extract_number, list_images, natural_key, now_iso, select_images
from field_tracker import (
    HALF_FIELDS,
    AlignmentMismatch,
    ERROR,
    IN_PROGRESS,
    MalformedReading,
    PENDING,
    SKIPPED,
    field_rows,
    get_record,
    is_done,
    load_tracker,
    mark,
    needed_fields,
    parse_field_reading,
    save_tracker,
    store_fields,
)

REVIEW_FILL = PatternFill("solid", fgColor="FFFF00")
NOT_READ_FILL = PatternFill("solid", fgColor="D9D9D9")

# The new workbook's columns, left to right.
WORKBOOK_FIELDS = ["name", "age", "race", "occupation", "time_of_conviction",
                   "offence", "parish", "residence", "birthplace", "when_received"]
WORKBOOK_HEADINGS = ["Name", "Age", "Race", "Occupation", "Time of Conviction",
                     "Offence", "Parish", "Residence", "Birthplace", "When Received"]


def save_workbook_atomic(wb, path: Path):
    """Save beside the target, then swap it in: a failed or interrupted save
    leaves the previous export intact."""
    tmp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    try:
        wb.save(tmp)
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()


def build_export(records: list, fields: list, headings: list) -> Workbook:
    """records: [(image_name, record)] already in output order."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Export"
    ws.append(["Image", "Row Number", *headings, "Status", "Notes"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for name, rec in records:
        columns = [field_rows(rec, f) for f in fields]
        for i in range(rec["row_count"]):
            cells = [col[i] for col in columns]
            notes = [f"{h}: {c['note'] or 'uncertain'}" for h, c in zip(headings, cells) if c["status"] == "review"]
            ws.append([name, i + 1, *(c["value"] for c in cells),
                       "review" if notes else "ok", "; ".join(notes)])
            for j, c in enumerate(cells):
                if c["status"] == "review":
                    ws.cell(ws.max_row, 3 + j).fill = REVIEW_FILL
    return wb


def write_export(tracker: dict, images: list, half: str, fields: list, headings: list, out_path: Path) -> int:
    """Rebuilds the export from the cache; returns how many images it holds."""
    ready = []
    for p in images:
        rec = tracker["images"].get(str(p.resolve()))
        if rec and rec["half"] == half and all(is_done(rec, f) for f in fields):
            ready.append((p.name, rec))
    ready.sort(key=lambda item: natural_key(Path(item[0])))
    save_workbook_atomic(build_export(ready, fields, headings), out_path)
    return len(ready)


def run_field_export(*, fields, headings, half, images_folder: Path, tracker_path: Path,
                     out_path: Path, only=None, limit=None, extract, write_output=None, names=None,
                     exact_rows=None, skip_page=None) -> dict:
    """extract(img_path, fields_to_read, on_row) returns a
    call_claude_vision()-style result for exactly fields_to_read.
    write_output(tracker) rebuilds the output and returns how many images it
    holds; the default writes this export's own workbook to out_path.
    names: read only these images (by file name), still in number order.
    exact_rows: if set, a reading with any other number of rows is malformed
    (a single-page card has exactly one person).
    skip_page(result): if set, called on each successful reading; a returned
    reason means the scan isn't a page this command reads (e.g. the back of a
    card). Its fields are marked skipped, so it is never sent again, and the
    run moves on. It may raise MalformedReading.

    Error policy (same as the complexion export): an image whose reading
    fails is skipped, but two failures in a row stop the run. A row-count
    disagreement with fields already done for that image stops at once.
    Returns {"extracted", "reused", "stopped", "exported"}."""
    tracker = load_tracker(tracker_path)
    images = list_images(images_folder, half)

    records = {}
    for p in images:
        rec, note = get_record(tracker, p, half)
        if note:
            print(f"NOTE: {note}")
        records[p.name] = rec
    save_tracker(tracker_path, tracker)  # records new images / invalidations

    picked = images if names is None else [p for p in images if p.name in names]
    todo = select_images(
        picked, lambda p: not needed_fields(records[p.name], fields), only, limit, images_folder,
        "'{name}' already has every requested field done in the field cache"
        + (" (or it was skipped: not a page this command reads)" if skip_page else "") + ". "
        "To re-read a field, set its status to \"pending\" in " + str(tracker_path) + ".")

    if names is not None and not todo:
        print("Nothing to read here: these columns are already saved for every picked scan.")
    summary = {"extracted": 0, "reused": 0, "skipped": 0, "stopped": False, "exported": 0}
    consecutive_errors = 0

    def export():
        if write_output is None:
            summary["exported"] = write_export(tracker, images, half, fields, headings, out_path)
        else:
            summary["exported"] = write_output(tracker)

    for n, img_path in enumerate(todo, 1):
        rec = records[img_path.name]
        wanted = needed_fields(rec, fields)
        reused = [f for f in fields if f not in wanted]
        print(f"[{n}/{len(todo)}] {img_path.name}: reading {', '.join(wanted)}"
              + (f" (reusing saved {', '.join(reused)})" if reused else "") + " ...")
        mark(rec, wanted, IN_PROGRESS)
        save_tracker(tracker_path, tracker)

        def on_row(i, _img=img_path.name):
            print(f"    reading row {i} of {_img} ...")

        result = extract(img_path, wanted, on_row)

        if result["kind"] == "rate_limit":
            mark(rec, wanted, PENDING)
            save_tracker(tracker_path, tracker)
            print("SUBSCRIPTION LIMIT REACHED.")
            print(f"  {result['message'].strip()}")
            print("Re-run the same command after the reset -- finished fields are kept.")
            summary["stopped"] = True
            break

        try:
            if result["kind"] == "error":
                raise MalformedReading(result["message"])
            reason = skip_page(result) if skip_page else None
            if reason:
                mark(rec, wanted, SKIPPED, reason)
                save_tracker(tracker_path, tracker)
                consecutive_errors = 0
                summary["skipped"] += 1
                print(f"SKIPPED {img_path.name}: {reason} -- it won't be read again")
                continue
            values = parse_field_reading(result["rows"], wanted)
            if exact_rows is not None and len(result["rows"]) != exact_rows:
                raise MalformedReading(f"expected exactly {exact_rows} row(s) on this page, got {len(result['rows'])}")
            store_fields(rec, values, source=f"extraction {now_iso()}")
        except AlignmentMismatch as exc:
            mark(rec, wanted, ERROR, str(exc), rejected=result.get("rows"))
            save_tracker(tracker_path, tracker)
            print(f"STOPPED: {exc}")
            summary["stopped"] = True
            break
        except MalformedReading as exc:
            mark(rec, wanted, ERROR, str(exc)[:2000])
            save_tracker(tracker_path, tracker)
            print(f"ERROR on {img_path.name}: {str(exc)[:500]}")
            consecutive_errors += 1
            if consecutive_errors >= 2:
                print("Two images in a row failed -- this is probably not the images themselves "
                      "(e.g. not logged in). Stopping; fix it and re-run the same command.")
                summary["stopped"] = True
                break
            print("Skipping it and moving on.")
            continue

        consecutive_errors = 0
        save_tracker(tracker_path, tracker)  # the reading is durable before any output
        summary["extracted"] += 1
        summary["reused"] += bool(reused)
        flagged = sum(c["status"] == "review" for f in wanted for c in field_rows(rec, f))
        print(f"OK ({rec['row_count']} rows, {flagged} uncertain cell(s))")
        export()

    export()  # also fills a fresh --out from the cache when nothing needed reading
    pending = [p.name for p in images if needed_fields(records[p.name], fields)]
    print(f"\nSaved {out_path} ({summary['exported']} included). "
          f"{len(pending)} image(s) still need reading.")
    return summary


def pair_pages(left_images: list, right_images: list) -> list:
    """[(left_path|None, right_path|None, problem|None)] -- each left half N
    with the right half N+1. Two images sharing a page number are never
    guessed between."""
    def by_number(images):
        found = {}
        for p in images:
            n = extract_number(p.stem)
            if n is not None:
                found.setdefault(n, []).append(p)
        return found
    lefts, rights = by_number(left_images), by_number(right_images)
    pages, used_right = [], set()
    for n in sorted(lefts):
        partners = rights.get(n + 1, [])
        used_right.add(n + 1)
        if len(lefts[n]) > 1:
            pages.append((lefts[n][0], None, f"{len(lefts[n])} left-half images share number {n}: "
                                             f"{', '.join(p.name for p in lefts[n])}"))
        elif len(partners) > 1:
            pages.append((lefts[n][0], None, f"{len(partners)} right-half images share number {n + 1}: "
                                             f"{', '.join(p.name for p in partners)}"))
        elif not partners:
            pages.append((lefts[n][0], None, f"no right half numbered {n + 1}"))
        else:
            pages.append((lefts[n][0], partners[0], None))
    for n in sorted(set(rights) - used_right):
        for p in rights[n]:
            pages.append((None, p, f"no left half numbered {n - 1}"))
    return pages


def write_new_workbook(tracker: dict, left_images: list, right_images: list, out_path: Path) -> dict:
    """Builds a fresh workbook (never the old one) from the field cache only:
    one row per person, left half joined to right half by page number.

    A page is included when at least one half has been read. When both halves
    are read their row counts must agree, or the page is left out (it needs
    a look). When only one half is read -- or the page has only one scan --
    its rows come from that half alone: the other half's columns are blank
    and grey, the row is "incomplete", and Notes says the rows haven't been
    checked against the other half yet. Fields not read yet are blank, grey,
    and named in Notes. Two scans sharing a page number are never guessed
    between. A second sheet lists every page and why it was or wasn't
    included. Returns {"included", "pages": [(left, right, rows, state)]}."""
    def rec_for(p, half):
        if p is None:
            return None
        rec, _note = get_record(tracker, p, half)  # also catches a changed scan
        return rec

    wb = Workbook()
    ws = wb.active
    ws.title = "Records"
    ws.append([*WORKBOOK_HEADINGS, "Status", "Notes", "Left Image", "Right Image", "Row"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    pages_report = []
    included = 0

    for left, right, problem in pair_pages(left_images, right_images):
        lname, rname = (left.name if left else ""), (right.name if right else "")
        partner_missing = problem is not None and problem.startswith("no ")
        if problem and not partner_missing:          # e.g. two scans share a number: never guessed
            pages_report.append((lname, rname, None, problem))
            continue
        lrec, rrec = rec_for(left, "left"), rec_for(right, "right")
        counts = {"left": lrec and lrec["row_count"], "right": rrec and rrec["row_count"]}
        read = [h for h, c in counts.items() if c is not None]
        if not read:
            pages_report.append((lname, rname, None, problem or "not read yet (neither half)"))
            continue
        if len(read) == 2 and counts["left"] != counts["right"]:
            pages_report.append((lname, rname, None, f"row counts disagree: left {counts['left']}, "
                                                     f"right {counts['right']} -- check the page"))
            continue
        other = None if len(read) == 2 else ("right" if read == ["left"] else "left")
        if other is None:
            half_note = None
        elif partner_missing:
            half_note = f"no {other} scan for this page"
        else:
            half_note = f"{other} half not read yet (rows not checked against it)"
        n_rows = counts[read[0]]
        recs = {f: ({"left": lrec, "right": rrec}[h] if h != other else None)
                for f in WORKBOOK_FIELDS for h in ["left" if f in HALF_FIELDS["left"] else "right"]}
        for i in range(n_rows):
            values, notes, not_read, fills = [], [], [], []
            for f, heading in zip(WORKBOOK_FIELDS, WORKBOOK_HEADINGS):
                if recs[f] is not None and is_done(recs[f], f):
                    c = field_rows(recs[f], f)[i]
                    values.append(c["value"])
                    if c["status"] == "review":
                        notes.append(f"{heading}: {c['note'] or 'uncertain'}")
                        fills.append(REVIEW_FILL)
                    else:
                        fills.append(None)
                else:
                    values.append("")
                    if recs[f] is not None:
                        not_read.append(heading)
                    fills.append(NOT_READ_FILL)
            if half_note:
                notes.append(half_note)
            if not_read:
                notes.append(f"not read yet: {', '.join(not_read)}")
            status = "incomplete" if (not_read or half_note) else ("review" if len(notes) else "ok")
            ws.append([*values, status, "; ".join(notes), lname, rname, i + 1])
            for j, fill in enumerate(fills):
                if fill is not None:
                    ws.cell(ws.max_row, 1 + j).fill = fill
        complete = half_note is None and all(is_done(recs[f], f) for f in WORKBOOK_FIELDS)
        state = "included" if complete else (f"included ({half_note})" if half_note
                                             else "included (some fields not read yet)")
        pages_report.append((lname, rname, n_rows, state))
        included += 1

    summary = wb.create_sheet("Pages")
    summary.append(["Left Image", "Right Image", "Rows", "State"])
    for cell in summary[1]:
        cell.font = Font(bold=True)
    for row in pages_report:
        summary.append(list(row))
    save_workbook_atomic(wb, out_path)
    return {"included": included, "pages": pages_report}
