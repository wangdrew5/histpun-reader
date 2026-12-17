"""The card records workbook: one row per single-page convict card, built
from the card cache only (no Claude, no Excel automation).

Columns, left to right: Name, Age, Birth Year (Estimated), Birthplace, Race,
Imprisonment Day, Imprisonment Month, Imprisonment Year, Conviction Day,
Conviction Month, Conviction Year, Parish, Home Address, Crime, Sentence,
Discharge Year, Occupation, Picture (the scan's file name), Notes. Every column but Birth Year is a field read from the card (see
prompts.CARD_FIELD_SPECS). Birth Year is worked out here, never read:
Imprisonment Year minus Age, only when both are plain whole numbers.

Values are written as read, with two tidy-ups made here (the cache keeps the
typed text exactly): words typed in capitals get normal capitals ("WEST
CARROLL" -> "West Carroll"), and a minimum/maximum sentence becomes a range
("12 MONTHS MINIMUM 18 MONTHS MAXIMUM" -> "12-18 months"). See card_value().

Only a cell Claude was unsure of is yellow, with a short note saying why;
fields not read yet are blank and grey (the "Cards" sheet says which).
Saved atomically. A second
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
                "received_year", "conviction_day", "conviction_month", "conviction_year", "parish",
                "home_address", "crime", "sentence", "discharge_year", "occupation"]
NOTE_CHARS = 80  # notes are cut at a word boundary past this
CARD_HEADINGS = {f: CARD_FIELD_SPECS[f]["heading"] for f in CARD_FIELDS}
CARD_HEADINGS[BIRTH_YEAR] = "Birth Year (Estimated)"
assert set(CARD_COLUMNS) - {BIRTH_YEAR} == set(CARD_FIELDS)

_AGE_RE = re.compile(r"^\d{1,3}$")
_YEAR_RE = re.compile(r"^\d{4}$")


def estimate_birth_year(age: str, year: str):
    """(estimate or None, reason-if-None). Only plain numbers are used: an age
    like "19 1/2" or a two-digit year is not turned into a guess. The reason
    is "" when there is nothing to estimate from (a blank age or year)."""
    age, year = (age or "").strip(), (year or "").strip()
    if not age or not year:
        return None, ""
    if not _AGE_RE.match(age):
        return None, f"age \"{age}\""
    if not _YEAR_RE.match(year):
        return None, f"year \"{year}\""
    return str(int(year) - int(age)), None


def short_note(text: str) -> str:
    """A note cut to its first clause and at most NOTE_CHARS characters."""
    text = re.split(r";|\s--\s|,\s(?:but|and|so)\s", (text or "").strip(), maxsplit=1)[0].strip().rstrip(".")
    if len(text) <= NOTE_CHARS:
        return text
    return text[:NOTE_CHARS].rsplit(" ", 1)[0].rstrip(",;:") + "..."


# Small words stay lower case inside a recased phrase ("Assault with Intent to Rape").
_SMALL_WORDS = {"a", "an", "and", "as", "at", "by", "for", "from", "in", "into", "of", "on", "or", "the",
                "to", "with"}
_ROMAN_RE = re.compile(r"^(II|III|IV|VI|VII|VIII|IX|XI|XII)$")
_CAPS_WORD_RE = re.compile(r"[A-Za-z][A-Za-z']*")
_NUM = r"\d+(?:\s?½|\s+\d/\d)?"
_UNIT = r"(?:YEARS?|MONTHS?|DAYS?|WEEKS?)"
_RANGE_RE = re.compile(rf"(?P<a>{_NUM})\s+(?P<u1>{_UNIT})\s+MIN(?:IMUM|\.)?,?\s+(?:and\s+|to\s+)?"
                       rf"(?P<b>{_NUM})\s+(?P<u2>{_UNIT})\s+MAX(?:IMUM|\.)?", re.IGNORECASE)
_UNIT_WORD_RE = re.compile(rf"\b{_UNIT}\b", re.IGNORECASE)


def _unit(number: str, unit: str) -> str:
    """"1" + "YEARS" -> "year"; "2" + "YEAR" -> "years"."""
    base = unit.lower().rstrip("s")
    return base if number.strip() == "1" else base + "s"


def tidy_caps(text: str) -> str:
    """Words typed entirely in capitals get normal capitals: "HEY" -> "Hey",
    "WEST CARROLL" -> "West Carroll", "ST. LANDRY" -> "St. Landry". Small
    words after the first are lower case. Words already in mixed or lower
    case, initials like "U.S." and Roman numerals are left alone."""
    first = True

    def fix(m):
        nonlocal first
        word, was_first = m.group(0), first
        first = False
        if not word.replace("'", "").isupper() or _ROMAN_RE.match(word):
            return word
        if len(word) == 1 and text[m.end():m.end() + 1] == ".":
            return word  # an initial: "J. B." or "U.S."
        lower = word.lower()
        if not was_first and lower in _SMALL_WORDS:
            return lower
        if word[1:2] == "'":
            return word[:3] + lower[3:]  # O'NEAL -> O'Neal
        return word[0] + lower[1:]

    return _CAPS_WORD_RE.sub(fix, text)


def tidy_sentence(text: str) -> str:
    """A minimum/maximum term becomes a range, "12 MONTHS MINIMUM 18 MONTHS
    MAXIMUM" -> "12-18 months" ("15 MONTHS MINIMUM 3 YEARS MAXIMUM" ->
    "15 months-3 years"); time units are lower case ("5 YEARS" -> "5 years")."""
    def as_range(m):
        a, b = m.group("a").strip(), m.group("b").strip()
        u1, u2 = _unit("2", m.group("u1")), _unit("2", m.group("u2"))
        if u1 == u2:
            return f"{a}-{b} {_unit(b, m.group('u2'))}"
        return f"{a} {_unit(a, m.group('u1'))}-{b} {_unit(b, m.group('u2'))}"

    text = _RANGE_RE.sub(as_range, text)
    return _UNIT_WORD_RE.sub(lambda m: m.group(0).lower(), text)


def card_value(field: str, value: str) -> str:
    """The value as written into the workbook (see the module note)."""
    if field == "sentence":
        value = tidy_sentence(value)
    return tidy_caps(value)


def card_cell(rec, field):
    return field_rows(rec, field)[0] if is_done(rec, field) else None


def write_card_workbook(tracker: dict, images: list, out_path: Path) -> dict:
    """Rebuilds the workbook from the card cache. A card is included as soon
    as one of its fields is saved. Returns {"included", "cards": [(name, state)]}."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Records"
    headings = [CARD_HEADINGS[c] for c in CARD_COLUMNS]
    ws.append([*headings, "Picture", "Notes"])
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
                if why:  # an age or year that isn't a plain number
                    notes.append(f"{heading}: not worked out, {why}")
                    fills.append(REVIEW_FILL)
                elif estimate and "review" in (age["status"], year["status"]):
                    fills.append(REVIEW_FILL)  # the uncertain Age/Year carries the note
                else:
                    fills.append(None)
                continue
            c = card_cell(rec, col)
            if c is None:
                values.append("")
                fills.append(NOT_READ_FILL)
                not_read.append(heading)
                continue
            values.append(card_value(col, c["value"]))
            if c["status"] == "review":
                notes.append(f"{heading}: {short_note(c['note']) or 'unsure'}")
                fills.append(REVIEW_FILL)
            else:
                fills.append(None)
        ws.append([*values, p.name, "; ".join(notes)])
        for j, fill in enumerate(fills):
            if fill is not None:
                ws.cell(ws.max_row, 1 + j).fill = fill
        report.append((p.name, f"included (not read yet: {', '.join(not_read)})" if not_read else "included"))
        included += 1

    sheet = wb.create_sheet("Cards")
    sheet.append(["Picture", "State"])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in report:
        sheet.append(list(row))
    save_workbook_atomic(wb, out_path)
    return {"included": included, "cards": report}
