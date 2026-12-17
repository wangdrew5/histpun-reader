"""Per-image, per-field extraction tracking (field_cache.json).

One record per source image, keyed by its resolved absolute path (two
folders can both hold a "100.jpg") and pinned to a SHA-256 of its contents.
Each of the ten ledger fields has its own status:

    pending       not extracted yet
    in_progress   an extraction for it started and didn't finish
    done          extracted, validated, and saved here (NOT human-verified)
    error         the last attempt failed; "message" says why
    not_on_page   the column isn't on this half of the ledger at all
    skipped       (cards only) the scan isn't the front of a card, e.g. a
                  card's blank back; never read again unless reset to pending

A done field keeps one entry per person-row, in page order:
{"row": n, "value": "...", "status": "ok"|"review", "note": "..."}. A value
may be "" (blank in the register, or illegible with status "review"); the
row is still accounted for.

This module knows nothing about Excel or Claude.
"""
import hashlib
import json
from pathlib import Path

from common import atomic_write_text, now_iso

FIELDS = ("name", "age", "race", "occupation", "time_of_conviction",
          "offence", "parish", "residence", "birthplace", "when_received")

# Which half of an opened ledger each column is printed on. Left halves are
# the even-numbered images in images_complexion/, right halves the odd ones
# in images/ (see HOW_IT_WORKS.md, "Source layout").
HALF_FIELDS = {
    "left": {"name", "age", "race", "birthplace"},
    "right": {"occupation", "time_of_conviction", "offence", "parish", "residence", "when_received"},
}

# Single-page convict cards (one person per scan, all fields on one side) are
# a third layout, kept in their own cache file (card_cache.json). Their field
# names are separate from the ledger's ten; see prompts.CARD_FIELD_SPECS.
CARD = "card"
CARD_FIELDS = ("name", "age", "birthplace", "race", "received_day", "received_month", "received_year",
               "conviction_day", "conviction_month", "conviction_year", "parish", "home_address", "crime",
               "sentence", "discharge_year", "occupation")
LAYOUTS = ("left", "right", CARD)

PENDING, IN_PROGRESS, DONE, ERROR, NOT_ON_PAGE = "pending", "in_progress", "done", "error", "not_on_page"
SKIPPED = "skipped"
VERSION = 1


class TrackerError(Exception):
    """The image can't be identified, or the request doesn't fit its record."""


class AlignmentMismatch(Exception):
    """A new field's rows don't line up with fields already done for the image."""


class MalformedReading(Exception):
    """An extraction result that must not be accepted."""


# --- the file -----------------------------------------------------------------

def load_tracker(path: Path) -> dict:
    if path.is_file():
        data = json.loads(path.read_text())
        if data.get("version") != VERSION:
            raise TrackerError(f"{path} has version {data.get('version')!r}; this code reads version {VERSION}")
        return data
    return {"version": VERSION, "images": {}}


def save_tracker(path: Path, tracker: dict):
    atomic_write_text(path, json.dumps(tracker, indent=2, ensure_ascii=False))


_hash_cache = {}


def file_sha256(path: Path) -> str:
    st = path.stat()
    key = (str(path.resolve()), st.st_size, st.st_mtime_ns)
    if key not in _hash_cache:
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
        _hash_cache[key] = h.hexdigest()
    return _hash_cache[key]


def _fresh_fields(half: str) -> dict:
    if half == CARD:
        return {f: {"status": PENDING} for f in CARD_FIELDS}
    return {f: {"status": PENDING if f in HALF_FIELDS[half] else NOT_ON_PAGE} for f in FIELDS}


def _sync_card_fields(rec: dict) -> None:
    """Card fields were added or dropped since this record was made: a new
    field starts pending (or skipped, on a scan already skipped as not a card
    front), and a dropped one is kept aside under "retired_fields"."""
    reason = skip_reason(rec)
    for f in CARD_FIELDS:
        if f not in rec["fields"]:
            rec["fields"][f] = ({"status": SKIPPED, "updated": now_iso(), "message": reason} if reason
                                else {"status": PENDING})
    for f in [f for f in rec["fields"] if f not in CARD_FIELDS]:
        rec.setdefault("retired_fields", {})[f] = rec["fields"].pop(f)


def moved_record(tracker: dict, path: Path, half: str):
    """The record of a scan that was moved to `path` from another folder: same
    name and half, and its recorded file no longer exists. None if there is
    no such record, or more than one. (Contents are not compared here; see
    relocate_record.)"""
    found = [(k, r) for k, r in tracker["images"].items()
             if r.get("name") == Path(path).name and r.get("half") == half and k != str(Path(path).resolve())
             and not Path(k).exists()]
    return found[0] if len(found) == 1 else None


def relocate_record(tracker: dict, path: Path, half: str, sha: str):
    """Move a record to the scan's new path when the file was moved (e.g. from
    images_complexion/ into images/) unchanged, so finished fields are kept.
    Only when the contents are identical; returns the record or None."""
    moved = moved_record(tracker, path, half)
    if moved is None or moved[1].get("sha256") != sha:
        return None
    old_key, rec = moved
    new_key = str(Path(path).resolve())
    del tracker["images"][old_key]
    rec["folder"] = str(Path(path).resolve().parent)
    rec.setdefault("moved_from", []).append({"path": old_key, "moved": now_iso()})
    tracker["images"][new_key] = rec
    return rec


def get_record(tracker: dict, path: Path, half: str):
    """The image's record, created if new. If the file's contents changed
    since its fields were extracted, the old fields move to "superseded" and
    every field goes back to pending. Returns (record, message-or-None)."""
    if half not in LAYOUTS:
        raise ValueError(half)
    try:
        sha = file_sha256(path)
    except OSError as exc:
        raise TrackerError(f"can't read image {path}: {exc}") from exc
    key = str(path.resolve())
    rec = tracker["images"].get(key) or relocate_record(tracker, path, half, sha)
    if rec is None:
        rec = {"name": path.name, "folder": str(path.resolve().parent), "half": half,
               "sha256": sha, "row_count": None, "fields": _fresh_fields(half)}
        tracker["images"][key] = rec
        return rec, None
    if rec["half"] != half:
        raise TrackerError(f"{path} is recorded as a {rec['half']} page, but this command reads "
                           f"{half} pages -- check images_folder and field_cache_file in the config")
    if rec["sha256"] != sha:
        kept = {f: v for f, v in rec["fields"].items() if v["status"] != NOT_ON_PAGE and v["status"] != PENDING}
        rec.setdefault("superseded", []).append({
            "sha256": rec["sha256"], "row_count": rec["row_count"], "fields": kept, "invalidated": now_iso()})
        rec["sha256"] = sha
        rec["row_count"] = None
        rec["fields"] = _fresh_fields(half)
        return rec, (f"{path.name}: the image file changed since it was read -- its saved readings "
                     f"({', '.join(sorted(kept)) or 'none'}) were set aside and will be re-read")
    if half == CARD and set(rec["fields"]) != set(CARD_FIELDS):
        _sync_card_fields(rec)
    return rec, None


# --- field state ----------------------------------------------------------------

def check_fields(rec: dict, fields) -> None:
    unknown = [f for f in fields if f not in rec["fields"]]
    if unknown:
        raise TrackerError(f"{rec['name']} is a {rec['half']} page; it has no field {', '.join(unknown)}")
    missing = [f for f in fields if rec["fields"][f]["status"] == NOT_ON_PAGE]
    if missing:
        raise TrackerError(f"{rec['name']} is a {rec['half']} half; {', '.join(missing)} "
                           f"isn't printed on that half of the ledger")


def is_done(rec: dict, field: str) -> bool:
    return rec["fields"][field]["status"] == DONE


def needed_fields(rec: dict, fields) -> list:
    """Fields still to read: not done, and not skipped (a page that isn't a
    card front is looked at once, then left alone)."""
    check_fields(rec, fields)
    return [f for f in fields if not is_done(rec, f) and rec["fields"][f]["status"] != SKIPPED]


def skip_reason(rec: dict):
    """Why a scan was skipped (not a card front), or None."""
    for entry in rec["fields"].values():
        if entry["status"] == SKIPPED:
            return entry.get("message") or "not the front of a card"
    return None


def mark(rec: dict, fields, status: str, message: str = None, rejected=None):
    """Sets fields that are NOT done to status (never downgrades a done field)."""
    for f in fields:
        if is_done(rec, f):
            continue
        entry = {"status": status, "updated": now_iso()}
        if message:
            entry["message"] = message
        if rejected is not None:
            entry["rejected_reading"] = rejected  # evidence only; never reused
        rec["fields"][f] = entry


def store_fields(rec: dict, values: dict, source: str):
    """Saves completed fields. values = {field: [{"value", "status", "note"}, ...]}.
    Refuses (AlignmentMismatch) if the row count disagrees with fields already
    done for this image; nothing is changed in that case."""
    counts = {f: len(rows) for f, rows in values.items()}
    if len(set(counts.values())) != 1:
        raise MalformedReading(f"fields came back with different row counts: {counts}")
    n = next(iter(counts.values()))
    others = [f for f in rec["fields"] if f not in values and is_done(rec, f)]
    if others and rec["row_count"] != n:
        raise AlignmentMismatch(
            f"{rec['name']}: this reading has {n} rows, but {', '.join(others)} "
            f"(already done) has {rec['row_count']}. Nothing was saved for "
            f"{', '.join(values)}. Look at the page and decide which count is right; to re-read "
            f"a done field, set its status to \"pending\" in the field cache.")
    for f, rows in values.items():
        rec["fields"][f] = {
            "status": DONE, "source": source, "updated": now_iso(),
            "rows": [{"row": i + 1, "value": r["value"], "status": r["status"], "note": r["note"]}
                     for i, r in enumerate(rows)],
        }
    rec["row_count"] = n


def field_rows(rec: dict, field: str) -> list:
    return rec["fields"][field]["rows"]


# --- validating and converting readings -------------------------------------------

def validate_rows(rows, keys) -> list:
    """Non-empty list of dicts numbered 1..N in order, each with every key."""
    if not isinstance(rows, list) or not rows:
        raise MalformedReading("the reading has no rows")
    for i, r in enumerate(rows):
        if not isinstance(r, dict):
            raise MalformedReading(f"row {i + 1} isn't an object")
        n = r.get("row_number")
        if isinstance(n, bool) or n != i + 1:
            got = [x.get("row_number") if isinstance(x, dict) else None for x in rows]
            raise MalformedReading(f"row numbers must run 1..{len(rows)} in order; got {got}")
        missing = [k for k in keys if k not in r]
        if missing:
            raise MalformedReading(f"row {i + 1} is missing {', '.join(missing)}")
    return rows


def parse_field_reading(rows, fields) -> dict:
    """Strict check of a reading from prompts.build_field_prompt()."""
    validate_rows(rows, fields)
    out = {f: [] for f in fields}
    for r in rows:
        for f in fields:
            cell = r[f]
            if not isinstance(cell, dict) or not isinstance(cell.get("value"), str) \
                    or cell.get("status") not in ("ok", "review") or not isinstance(cell.get("note", ""), str):
                raise MalformedReading(f"row {r['row_number']} {f} is malformed: {cell!r}")
            out[f].append({"value": cell["value"], "status": cell["status"], "note": cell.get("note", "").strip()})
    return out


def _legacy_status(r: dict) -> str:
    return r.get("status") if r.get("status") in ("ok", "review") else "review"


def _legacy_cell(r: dict, key: str) -> dict:
    value = r[key]
    if not isinstance(value, str):
        raise MalformedReading(f"row {r['row_number']} {key} isn't text: {value!r}")
    return {"value": value, "status": _legacy_status(r), "note": (r.get("notes") or "").strip()}


def from_crime_rows(rows) -> dict:
    """Crime prompt rows -> offence/parish/residence. Its one row-level
    status/note is kept on all three fields."""
    validate_rows(rows, ["crime", "parish", "home_address"])
    return {"offence": [_legacy_cell(r, "crime") for r in rows],
            "parish": [_legacy_cell(r, "parish") for r in rows],
            "residence": [_legacy_cell(r, "home_address") for r in rows]}


def to_crime_rows(rec: dict) -> list:
    out = []
    for i, (o, p, h) in enumerate(zip(*(field_rows(rec, f) for f in ("offence", "parish", "residence")))):
        notes = list(dict.fromkeys(c["note"] for c in (o, p, h) if c["note"]))
        review = any(c["status"] == "review" for c in (o, p, h))
        out.append({"row_number": i + 1, "crime": o["value"], "parish": p["value"], "home_address": h["value"],
                    "status": "review" if review else "ok", "notes": "; ".join(notes)})
    return out


def from_complexion_rows(rows) -> dict:
    validate_rows(rows, ["complexion"])
    return {"race": [_legacy_cell(r, "complexion") for r in rows]}


def to_complexion_rows(rec: dict) -> list:
    return [{"row_number": c["row"], "complexion": c["value"], "status": c["status"], "notes": c["note"]}
            for c in field_rows(rec, "race")]
