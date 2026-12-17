"""The card records workbook: one row per single-page convict card, built
from the card cache only (no Claude, no Excel automation).

Columns, left to right: Name, Age, Birth Year (Estimated), Birthplace, Race,
Imprisonment Day, Imprisonment Month, Imprisonment Year, Sex, Parish, Home
Address, Crime, Sentence, Discharge Year, Occupation, then Status, Notes,
Image. Every column but Birth Year is a field read from the card (see
prompts.CARD_FIELD_SPECS). Birth Year is worked out here, never read:
Imprisonment Year minus Age, only when both are plain whole numbers.

Same conventions as the ledger's new workbook: uncertain cells yellow, fields
not read yet blank and grey and named in Notes, saved atomically. A second
sheet, "Cards", lists every scan and why it is or isn't included.
"""
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

from field_export import NOT_READ_FILL, REVIEW_FILL, save_workbook_atomic
from field_tracker import CARD, CARD_FIELDS, ERROR, field_rows, get_record, is_done, skip_reason
from prompts import CARD_FIELD_SPECS

BIRTH_YEAR = "birth_year"  # computed column, not a card field
CARD_COLUMNS = ["name", "age", BIRTH_YEAR, "birthplace", "race", "received_day", "received_month",
                "received_year", "sex", "parish", "home_address", "crime", "sentence", "discharge_year",
                "occupation"]
CARD_HEADINGS = {f: CARD_FIELD_SPECS[f]["heading"] for f in CARD_FIELDS}
CARD_HEADINGS[BIRTH_YEAR] = "Birth Year (Estimated)"
assert set(CARD_COLUMNS) - {BIRTH_YEAR} == set(CARD_FIELDS)

_AGE_RE = re.compile(r"^\d{1,3}$")
_YEAR_RE = re.compile(r"^\d{4}$")


def estimate_birth_year(age: str, year: str):
    """(estimate or None, reason-if-None). Only plain numbers are used: an age
    like "19 1/2" or a two-digit year is not turned into a guess."""
    age, year = (age or "").strip(), (year or "").strip()
    if not age or not year:
        return None, "Age or Imprisonment Year is blank"
    if not _AGE_RE.match(age):
        return None, f"Age \"{age}\" isn't a plain number"
    if not _YEAR_RE.match(year):
        return None, f"Imprisonment Year \"{year}\" isn't four digits"
    return str(int(year) - int(age)), None


def card_cell(rec, field):
    return field_rows(rec, field)[0] if is_done(rec, field) else None


def write_card_workbook(tracker: dict, images: list, out_path: Path) -> dict:
    """Rebuilds the workbook from the card cache. A card is included as soon
    as one of its fields is saved. Returns {"included", "cards": [(name, state)]}."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Records"
    headings = [CARD_HEADINGS[c] for c in CARD_COLUMNS]
    ws.append([*headings, "Status", "Notes", "Image"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    report, included = [], 0

    for p in images:
        rec, _note = get_record(tracker, p, CARD)  # also catches a replaced scan
        if not any(is_done(rec, f) for f in CARD_FIELDS):
            skipped = skip_reason(rec)
            if skipped:
                report.append((p.name, f"skipped: {skipped}"))
                continue
            errors = [f for f in CARD_FIELDS if rec["fields"][f]["status"] == ERROR]
            message = rec["fields"][errors[0]].get("message", "").split(" | {")[0][:300] if errors else ""
            report.append((p.name, f"error: {message}" if errors else "not read yet"))
            continue
        values, fills, notes, not_read = [], [], [], []
        for col in CARD_COLUMNS:
            heading = CARD_HEADINGS[col]
            if col == BIRTH_YEAR:
                age, year = card_cell(rec, "age"), card_cell(rec, "received_year")
                if age is None or year is None:
                    values.append("")
                    fills.append(NOT_READ_FILL)
                    continue
                estimate, why = estimate_birth_year(age["value"], year["value"])
                values.append(estimate or "")
                uncertain = "review" in (age["status"], year["status"])
                if estimate is None:
                    notes.append(f"{heading}: not estimated ({why})")
                    fills.append(REVIEW_FILL)
                elif uncertain:
                    notes.append(f"{heading}: from an uncertain Age or Imprisonment Year")
                    fills.append(REVIEW_FILL)
                else:
                    fills.append(None)
                continue
            c = card_cell(rec, col)
            if c is None:
                values.append("")
                fills.append(NOT_READ_FILL)
                not_read.append(heading)
                continue
            values.append(c["value"])
            if c["status"] == "review":
                notes.append(f"{heading}: {c['note'] or 'uncertain'}")
                fills.append(REVIEW_FILL)
            else:
                fills.append(None)
        if not_read:
            notes.append(f"not read yet: {', '.join(not_read)}")
        status = "incomplete" if not_read else ("review" if notes else "ok")
        ws.append([*values, status, "; ".join(notes), p.name])
        for j, fill in enumerate(fills):
            if fill is not None:
                ws.cell(ws.max_row, 1 + j).fill = fill
        report.append((p.name, "included" if not not_read else "included (some fields not read yet)"))
        included += 1

    sheet = wb.create_sheet("Cards")
    sheet.append(["Image", "State"])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in report:
        sheet.append(list(row))
    save_workbook_atomic(wb, out_path)
    return {"included": included, "cards": report}
