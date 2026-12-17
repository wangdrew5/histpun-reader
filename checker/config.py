"""Checker configuration and the spreadsheet column mapping.

A field maps to the first candidate whose header(s) all exist in the sheet.
A candidate is a header name, or {"date_parts": [day, month, year]} for a
date split over three columns (the old workbook's "Imprisonment Day/Month/
Year"). Fields with no matching column are simply not checked.
"""
import json
import re
from pathlib import Path

from checker import READER_DIR
from field_tracker import FIELDS, HALF_FIELDS  # the ten ledger fields and which half prints each

FIELD_KIND = {
    "name": "name", "age": "age", "race": "text", "occupation": "text",
    "time_of_conviction": "date", "offence": "offence", "parish": "text",
    "residence": "text", "birthplace": "text", "when_received": "date",
}
FIELD_LABEL = {
    "name": "Name", "age": "Age", "race": "Race/Complexion", "occupation": "Occupation",
    "time_of_conviction": "Time of Conviction", "offence": "Offence", "parish": "Parish",
    "residence": "Residence", "birthplace": "Birthplace", "when_received": "When Received",
}

DEFAULT_CONFIG = {
    # Both halves are in one folder: even file numbers are left pages, odd
    # numbers right pages (90.jpg + 91.jpg). Set halves_by_number to false to
    # take every file in each folder as that folder's half instead.
    "left_images_folder": "/Users/build/Documents/Histpun/images",
    "right_images_folder": "/Users/build/Documents/Histpun/images",
    "halves_by_number": True,
    "spreadsheet": str(READER_DIR / "Convict records vol 17 no 6801-9900 1911-1916.xlsx"),
    "sheet": 0,
    "header_row": 1,
    "cache_dir": str(READER_DIR / "checker_cache"),
    "output_dir": str(READER_DIR / "checker_output"),
    # Spreadsheets added on the web page (None: checker_uploads next to output_dir).
    "upload_dir": None,
    "backup_dir": str(READER_DIR / "backups"),
    # Model choice: see CHECKER.md, "Model recommendation".
    "model": "claude-opus-5-5",
    "effort": "medium",
    "adjudication_model": None,      # None = same as model; e.g. "claude-fable-5-1" to escalate hard cells only
    "adjudication_effort": None,
    "cli_timeout_seconds": 900,
    "read_long_edge": 2576,          # high-resolution vision limit of current models
    "strip_rows": 7,                 # person-rows per full-resolution strip
    "strip_max_width": 0.42,         # widest column group per strip, as a fraction of the image width
    "adjudicate_batch": 10,          # targets per adjudication call
    "max_consecutive_errors": 2,
    "palette": {"blue": "9BC2E6", "yellow": "FFE699", "red": "FF8B8B", "orange": "F8A350"},
    "conventions": {
        # The spreadsheet resolves ditto marks to the repeated value.
        "resolve_ditto": True,
        # Repeat-offence counters such as "(2nd)", counts ("2 counts") and sentence
        # lengths ("6 years each") are left out of Offence when comparing.
        "strip_offence_counters": True,
        # A ditto mark the full-resolution reading clearly sees, where the whole-page
        # reading saw a blank cell, is taken as a mark the page reading missed.
        "trust_fullres_ditto_marks": True,
        # A ditto mark typed into the sheet is judged as the value of the sheet row above.
        "resolve_sheet_dittos": True,
        # "&" and "and" are the same word.
        "ampersand_equals_and": True,
        # "Shoemaker, George" and "George Shoemaker" are the same name.
        "name_order_free": True,
        # Is writing out an abbreviation ("La." -> "Louisiana") an intended
        # convention? false: such cells are YELLOW with the register's form.
        "accept_abbreviation_expansion": False,
    },
    # Cells skipped entirely (not read, judged, adjudicated or recolored):
    # cells that already have a blue fill (e.g. BLUE from an earlier run, or
    # marked blue by a person) and blank cells.
    "skip_blue_cells": True,
    "skip_blank_cells": True,
    "blue_hue_range": [190, 250],
    # Without full-resolution confirmation a cell is never BLUE.
    "require_fullres_for_blue": True,
    # A probable error is RED only after the crop adjudication agrees.
    "red_requires_adjudication": True,
    "columns": {
        # Header text is matched exactly first, then ignoring case, spaces and
        # punctuation ("RACE / COMPLEXION" matches "Race/Complexion").
        "name": ["Name", "Names", "Convict Name", "Name of Convict"],
        "age": ["Age"],
        "race": ["Race", "Complexion", "Race/Complexion", "Color", "Colour"],
        "occupation": ["Occupation", "Trade"],
        # Checked against scan 53.jpg (page 24): the old workbook's
        # Imprisonment Day/Month/Year hold the register's TIME OF CONVICTION
        # (e.g. Ben Joseph, June 10/1912), not When Received.
        "time_of_conviction": ["Time of Conviction", "Date of Conviction", "Convicted",
                               {"date_parts": ["Imprisonment Day", "Imprisonment Month", "Imprisonment Year"]}],
        "offence": ["Offence", "Offense", "Crime"],
        "parish": ["Parish"],
        "residence": ["Residence", "Home Address", "Address", "Residence or Home Address"],
        "birthplace": ["Birthplace", "Place of Birth", "Nativity", "Where Born"],
        "when_received": ["When Received", "Date Received", "Received"],
    },
}


def load_config(path=None, overrides=None) -> dict:
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if path:
        data = json.loads(Path(path).read_text())
        for k, v in data.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict) and k != "columns":
                cfg[k].update(v)
            else:
                cfg[k] = v
    for k, v in (overrides or {}).items():
        if v is not None:
            cfg[k] = v
    return cfg


def header_key(text) -> str:
    """Header text without case, spacing or punctuation: "RACE / Complexion." -> "race complexion"."""
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def resolve_columns(headers: dict, columns_spec: dict) -> dict:
    """headers: {header text: column number}. Returns {field: mapping}:
    {"kind": "single", "col": c, "header": h} or
    {"kind": "date_parts", "cols": [day, month, year], "headers": [...]}.
    Candidates are tried in order; each matches exactly, or else ignoring
    case, spaces and punctuation."""
    loose = {}
    for h, c in headers.items():
        loose.setdefault(header_key(h), h)

    def find(cand):
        if cand in headers:
            return cand
        return loose.get(header_key(cand))

    out = {}
    for field in FIELDS:
        for cand in columns_spec.get(field, []):
            if isinstance(cand, str):
                h = find(cand)
                if h is not None:
                    out[field] = {"kind": "single", "col": headers[h], "header": h}
                    break
            elif isinstance(cand, dict) and "date_parts" in cand:
                parts = cand["date_parts"]
                found = [find(p) for p in parts]
                if len(parts) == 3 and all(f is not None for f in found):
                    out[field] = {"kind": "date_parts", "cols": [headers[f] for f in found], "headers": found}
                    break
    return out


def half_of(field: str) -> str:
    return "left" if field in HALF_FIELDS["left"] else "right"
