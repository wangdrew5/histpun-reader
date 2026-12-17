"""Schemas and prompts sent to Claude for each kind of ledger page.

The wording here is the result of real transcription mistakes (see
HOW_IT_WORKS.md); change it deliberately, not as cleanup.
"""

# Right-hand pages: Offence / Parish / Residence (process_reports.py)
EXTRACTION_SCHEMA = {
    "type": "object",
    "properties": {
        "rows": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "row_number": {"type": "integer"},
                    "crime": {"type": "string"},
                    "parish": {"type": "string"},
                    "home_address": {"type": "string"},
                    "status": {"type": "string", "enum": ["ok", "review"]},
                    "notes": {"type": "string"},
                },
                "required": [
                    "row_number", "crime", "parish",
                    "home_address", "status", "notes",
                ],
            },
        }
    },
    "required": ["rows"],
}

PROMPT_TEMPLATE = """Read the image at this exact path: {image_path}

This is a scanned page from a historical convict/prison register. It contains a table with multiple prisoner records, one per row. Most pages in this register are ruled for 21 entries, but a genuine page can legitimately have fewer (or, rarely, more) -- 21 is a common count, not a required one. Never force your count to hit 21.

Each physical entry in the table is delimited by the horizontal ruled lines. Count rows by those ruled lines, top to bottom. Do not invent an extra row out of a remarks/continuation annotation, and do not merge two distinct ruled rows into one. If your count comes out different from 21, treat that as a normal possibility, not a problem -- but as a one-time sanity check, briefly re-scan the page for a row you may have accidentally split into two or merged into one. If the page genuinely only shows fewer (or more) real entries, report that true count and do not force it to 21.

IMPORTANT -- wrapped text is not a new row: when a field's text (crime/offence, residence, remarks, etc.) is too long to fit on one written line, the writer often continued it on a second handwritten line squeezed into the SAME ruled row, or slightly overflowing into the row below's blank space, before the next ruled line starts. That overflow/continuation text belongs to the row it visually overflowed from -- concatenate it into that same row's field instead of treating it as a separate row for a different person. Only start a new row when a genuinely new ruled line with its own new set of column entries (a new parish/residence/term/etc.) begins.

To get the row count right, use the "When Received" column (or whichever date column is always filled in) as your ground truth: it has exactly ONE date per real physical entry and is never wrapped across two lines. First count the dates in that column top to bottom -- that is the true number of rows on the page. Then match each crime/parish/home_address to one of those dated rows. If a long crime or address description looks like it might span two lines, but there is only one date for it, it is ONE row, not two -- merge the text back together rather than splitting it.

For EVERY row on the page, in top-to-bottom order, transcribe these fields EXACTLY as written. Do not correct spelling, do not modernize wording, do not expand abbreviations, do not paraphrase:
- crime: just the offense/crime name itself (may be labeled "Offence"). Leave out repeat-offense counters/numbers such as "(2nd)", "(3)", "2", etc. that are appended to the offense -- e.g. write "Burglary and Larceny", not "Burglary(2) and Larceny(1)".
- parish: the parish column
- home_address: the residence/home address column

Also include for each row:
- row_number: position on the page, starting at 1, top to bottom, matching the physical ruled-line order exactly
- status: "ok" unless you are genuinely unsure of the transcription; otherwise "review"
- notes: only if status is "review" -- briefly state which field is uncertain and why. Leave empty if status is "ok".

Critical rules:
- Ditto marks (", -"-, "do.", "same") and standard period ledger abbreviations are NORMAL and LEGIBLE -- resolve them from the value directly above/context and mark status "ok". Do not flag a row as "review" just because a value was written as a ditto mark or abbreviation you could confidently resolve.
- Only use status "review" when a field is genuinely illegible, ambiguous, smudged, torn, or you cannot confidently resolve it -- not for routine, confidently-resolved shorthand. Most rows should come back "ok".
- Never guess or fabricate a value you cannot actually read at all. If a field is truly illegible, leave that field as an empty string and set status to "review" with a short reason.
- Keep each field's text attached to the correct physical row -- do not shift values between rows.
- Include every row on the page, even ones partially cut off at the top or bottom edge.
"""


# Left-hand pages: Name / Age / Complexion (process_complexion.py, export_complexion.py)
COMPLEXION_SCHEMA = {
    "type": "object",
    "properties": {
        "rows": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "row_number": {"type": "integer"},
                    "complexion": {"type": "string"},
                    "status": {"type": "string", "enum": ["ok", "review"]},
                    "notes": {"type": "string"},
                },
                "required": ["row_number", "complexion", "status", "notes"],
            },
        }
    },
    "required": ["rows"],
}

COMPLEXION_PROMPT_TEMPLATE = """Read the image at this exact path: {image_path}

This is the OTHER half of a scanned historical convict/prison register page -- the half with columns like Name, Age, Height, and Complexion (sometimes labeled "Color"). It contains one row per prisoner, same physical rows as the matching offence/parish/residence half of this same page. Most pages in this register are ruled for 21 entries, but a genuine page can legitimately have fewer (or, rarely, more) -- 21 is a common count, not a required one. Never force your count to hit 21.

Each physical entry in the table is delimited by the horizontal ruled lines. Count rows by those ruled lines, top to bottom -- use whichever column is always filled in and never wrapped (e.g. Age, or a register/entry number) as your check for the true row count. If your count comes out different from 21, treat that as a normal possibility, not a problem -- but as a one-time sanity check, briefly re-scan the page for a row you may have accidentally split into two or merged into one. If the page genuinely only shows fewer (or more) real entries, report that true count and do not force it to 21.

IMPORTANT -- wrapped text is not a new row: if any field's text is too long to fit on one written line and continues on a second handwritten line squeezed into the SAME ruled row (or slightly overflowing into the row below's blank space) before the next ruled line starts, that overflow belongs to the row it visually overflowed from -- concatenate it into that row's field instead of treating it as a new row for a different person. Only start a new row when a genuinely new ruled line with its own new set of column entries begins.

For EVERY row on the page, in top-to-bottom order, transcribe:
- complexion: just the complexion/color entry, exactly as written (e.g. "White", "Black", "Mulatto", "Dark", etc.) -- do not paraphrase or standardize the wording.

Also include for each row:
- row_number: position on the page, starting at 1, top to bottom, matching the physical ruled-line order exactly
- status: "ok" unless you are genuinely unsure of the transcription; otherwise "review"
- notes: only if status is "review" -- briefly state why. Leave empty if status is "ok".

Critical rules:
- Ditto marks and standard ledger abbreviations are NORMAL and LEGIBLE -- resolve them from context and mark status "ok".
- Only use status "review" when genuinely illegible or ambiguous -- most rows should come back "ok".
- Never guess a value you cannot actually read. If illegible, leave complexion as an empty string and set status "review".
- Include every row on the page, even ones partially cut off at the top or bottom edge.
"""


# Per-field extraction for the standalone exports (export_age_birthplace.py,
# export_conviction.py). Headings are the exact printed column headings,
# checked against the scans: Age and Birthplace are on the LEFT half (with
# Name and Complexion); Occupation, Time of Conviction and When Received are
# on the RIGHT half (with Offence, Parish and Residence).
FIELD_SPECS = {
    "name": {
        "heading": "Name",
        "guide": "the prisoner's name in the \"Name\" column, exactly as written (usually surname first, e.g. "
                 "\"Jackson, Charlie\"). If an alias (\"alias ...\") is written in the same ruled row, keep it "
                 "in the value after the name.",
    },
    "race": {
        "heading": "Complexion",
        "guide": "the \"Complexion\" column (sometimes labeled \"Color\"), exactly as written (e.g. \"Griff\", "
                 "\"Blk\", \"Yellow\", \"Fair\"; a small qualifier written above it such as \"Dk.\" or \"Lt.\" "
                 "belongs in the value, e.g. \"Dk. Griff\"). Do not paraphrase or standardize the wording.",
    },
    "offence": {
        "heading": "Offence",
        "guide": "just the offence itself, from the \"Offence\" column. Leave out repeat-offence counters such "
                 "as \"(2nd)\", \"(3)\" or a trailing \"2\" -- write \"Burglary and Larceny\", not "
                 "\"Burglary(2) and Larceny(1)\". Keep everything else as written, e.g. \"Larceny of property "
                 "Value $25.00\".",
    },
    "parish": {
        "heading": "Parish",
        "guide": "the \"Parish\" column, exactly as written (e.g. \"E. B. Rouge\", \"Orleans\").",
    },
    "residence": {
        "heading": "Residence",
        "guide": "the \"Residence\" column, exactly as written (e.g. \"Hamburg, La.\").",
    },
    "age": {
        "heading": "Age",
        "guide": "the prisoner's age, in the narrow \"Age\" column just right of Name. Copy it exactly as "
                 "written (e.g. \"29\", \"5 1/2\"). Do not calculate or estimate anything.",
    },
    "birthplace": {
        "heading": "Birthplace",
        "guide": "the prisoner's OWN birthplace, in the column headed \"Birthplace\" -- not \"Birthplace of "
                 "Father\" (the column to its right) and not \"Birthplace of Mother\". Copy the wording and "
                 "abbreviations exactly (e.g. \"La.\", \"Miss.\", \"Germany\").",
    },
    "occupation": {
        "heading": "Occupation",
        "guide": "the \"Occupation\" column, exactly as written (e.g. \"Laborer\", \"Farmer\").",
    },
    "time_of_conviction": {
        "heading": "Time of Conviction",
        "guide": "the column whose printed heading is \"TIME OF CONVICTION\". In this register it holds a "
                 "date as written by the clerk (e.g. \"June 18/1913\"). Copy it exactly. Do NOT use \"Term of "
                 "Imprisonment\" (the sentence length), \"When Received\", or \"Expiration of Sentence\", and "
                 "never work a date out from other columns.",
    },
    "when_received": {
        "heading": "When Received",
        "guide": "the \"When Received\" column (the date the prisoner was received), exactly as written. "
                 "Do not confuse it with \"Expiration of Sentence\" just to its right.",
    },
}

FIELD_HALF_HINTS = {
    "left": "This is the LEFT half of an opened register (columns Registered No., Name, Age, Height, Weight, "
            "Complexion, ..., Birthplace, Birthplace of Father). The edge of the facing page may be visible; "
            "ignore it. To count people, use the Registered No. / Name / Age columns, which have one entry "
            "per person and never wrap.",
    "right": "This is the RIGHT half of an opened register (columns Birthplace of Mother, Occupation, Time of "
             "Conviction, Offence, Term of Imprisonment, Parish, Residence, Terms Served, When Received, "
             "Expiration of Sentence, Remarks). The edge of the facing page may be visible; ignore it. To "
             "count people, use the ruled lines together with Term of Imprisonment / Expiration of Sentence, "
             "which are filled for every person; When Received is sometimes left blank or dittoed.",
}


def build_field_schema(fields) -> dict:
    cell = {
        "type": "object",
        "properties": {
            "value": {"type": "string"},
            "status": {"type": "string", "enum": ["ok", "review"]},
            "note": {"type": "string"},
        },
        "required": ["value", "status", "note"],
    }
    props = {"row_number": {"type": "integer"}}
    props.update({f: cell for f in fields})
    return {
        "type": "object",
        "properties": {"rows": {"type": "array", "items": {
            "type": "object", "properties": props, "required": ["row_number", *fields]}}},
        "required": ["rows"],
    }


def build_field_prompt(fields, half: str) -> str:
    """Prompt template (with {image_path}) asking for exactly these fields."""
    listing = "\n".join(f"- {f}: {FIELD_SPECS[f]['guide']}" for f in fields)
    return f"""Read the image at this exact path: {{image_path}}

This is a scanned page from a historical convict/prison register. {FIELD_HALF_HINTS[half]}

It contains one row per prisoner. Most pages in this register are ruled for 21 entries, but a genuine page can legitimately have fewer (or, rarely, more) -- 21 is a common count, not a required one. Never force your count to hit 21. Each physical entry is delimited by the horizontal ruled lines; count rows by those lines, top to bottom. If your count differs from 21, re-scan once for a row you may have split or merged, then report the true count.

IMPORTANT -- wrapped text is not a new row: when an entry's text continues on a second handwritten line squeezed into the same ruled row (or slightly overflowing into the row below's blank space), it belongs to the row it overflowed from -- join it into that row's value. Only start a new row when a new ruled line with its own new set of entries begins.

For EVERY row on the page, in top-to-bottom order, give row_number (1, 2, 3, ... matching the physical order exactly) and these fields:
{listing}

Each field is an object with:
- value: the entry exactly as written. Do not correct spelling, modernize wording, expand abbreviations, or paraphrase. Keep dates and ages as the written text.
- status: "ok" unless you genuinely cannot read the entry; then "review".
- note: only when status is "review" -- briefly say why. Otherwise "".

Critical rules:
- Ditto marks (", -"-, "do.", "same") are NORMAL and LEGIBLE -- resolve them to the value they repeat and mark "ok".
- If a cell is genuinely blank in the register, value is "" with status "ok". If it is illegible, value is "" with status "review" and a note. Never guess or invent a value.
- Keep each value on its own person's row -- do not shift values between rows.
- Include every row, even ones partly cut off at the top or bottom edge.
"""


# Single-page convict cards ("LOUISIANA STATE PENITENTIARY" printed form, one
# prisoner per scan; read_cards.py). Checked against a real card (Register
# Number 21399). Each guide names the printed box and the boxes it is most
# easily confused with. Sex is not printed on the card; it is judged from the
# card and flagged when unclear. Birth year is never asked for: it is worked
# out later from Age and the received year (card_workbook.py).
CARD_FIELD_SPECS = {
    "name": {
        "heading": "Name",
        "guide": "the prisoner's name on the \"Name\" line at the top right, under Register Number, exactly as "
                 "written (e.g. \"James Lee Davis\"). Leave out the race abbreviation typed at the far right of "
                 "that line (e.g. \"Col'd\") and the register number. If the \"Aliases\" box holds a name, add "
                 "it after the name as \"alias ...\".",
    },
    "age": {
        "heading": "Age",
        "guide": "the \"Age\" box (top row, marked \"Yrs.\"), exactly as written (e.g. \"19\"). Do not "
                 "calculate or estimate anything.",
    },
    "birthplace": {
        "heading": "Birthplace",
        "guide": "the prisoner's OWN birthplace: the box headed \"Nativity\" (second row, far left). Not "
                 "\"Birthplace of Father\" or \"Birthplace of Mother\" beside it. Copy it exactly (e.g. "
                 "\"Texas\", \"La.\").",
    },
    "race": {
        "heading": "Race",
        "guide": "the \"Race\" box (top row, far left), exactly as written (e.g. \"Negro\", \"White\"). Not "
                 "\"Complexion\". If the Race box is blank, value is \"\" with status \"ok\" -- do not take it "
                 "from the abbreviation after the name.",
    },
    "received_day": {
        "heading": "Imprisonment Day",
        "guide": "the DAY of the month from the \"Date Received\" box only (e.g. \"October 18th 1931\" -> "
                 "\"18\"), as digits without \"th\"/\"st\". Never from \"Date of Conviction\" or any "
                 "\"Expiration\" box.",
    },
    "received_month": {
        "heading": "Imprisonment Month",
        "guide": "the MONTH from the same \"Date Received\" box, as the full English month name (\"Oct.\" "
                 "-> \"October\").",
    },
    "received_year": {
        "heading": "Imprisonment Year",
        "guide": "the YEAR from the same \"Date Received\" box, as four digits (e.g. \"1931\"). If only two "
                 "digits are written, copy them as written and use status \"review\".",
    },
    "conviction_day": {
        "heading": "Conviction Day",
        "guide": "the DAY of the month from the \"Date of Conviction\" box only (e.g. \"October 3rd 1931\" -> "
                 "\"3\"), as digits without \"th\"/\"rd\". Never from \"Date Received\" or any \"Expiration\" box.",
    },
    "conviction_month": {
        "heading": "Conviction Month",
        "guide": "the MONTH from the same \"Date of Conviction\" box, as the full English month name (\"Oct.\" "
                 "-> \"October\").",
    },
    "conviction_year": {
        "heading": "Conviction Year",
        "guide": "the YEAR from the same \"Date of Conviction\" box, as four digits (e.g. \"1931\"). If only "
                 "two digits are written, copy them as written and use status \"review\".",
    },
    "parish": {
        "heading": "Parish",
        "guide": "the \"Parish\" box (beside \"Judge and Court\"), exactly as written (e.g. \"Sabine\").",
    },
    "home_address": {
        "heading": "Home Address",
        "guide": "the \"Home Address\" box, exactly as written (e.g. \"St. Augustine, Tex.\"). Not "
                 "\"Address of Relative or Friend\" beside it.",
    },
    "crime": {
        "heading": "Crime",
        "guide": "the \"CRIME\" box, exactly as written (e.g. \"Burglary of Dwelling\"). Leave out "
                 "repeat-offence counters such as \"(2nd)\" or \"(3)\".",
    },
    "sentence": {
        "heading": "Sentence",
        "guide": "the \"TERM\" box (the sentence length), exactly as written (e.g. \"2 YEARS\"). Not any "
                 "\"Expiration\" date.",
    },
    "discharge_year": {
        "heading": "Discharge Year",
        "guide": "the four-digit year of the note recording the prisoner leaving the penitentiary, usually "
                 "handwritten at the bottom right (e.g. \"Discharged October 18 1933 - C. H. Jones\" -> "
                 "\"1933\"). Never take it from \"Expiration Full Time\", \"Expiration Single Commuted Time\" "
                 "or \"Expiration of Term With All Commutation\" -- those are scheduled dates, not a "
                 "discharge. If there is no such note, value is \"\" with status \"ok\". A parole, pardon, "
                 "reprieve or release on commutation counts: give its year with status \"ok\" (when several "
                 "are noted, the first time he left). Use \"review\" only if the year is hard to read, or the "
                 "card says he died, escaped or was transferred rather than released.",
    },
    "occupation": {
        "heading": "Occupation",
        "guide": "the prisoner's occupation. On this form it is often typed WITHOUT a label at the bottom of "
                 "the \"Description and Marks on Person\" box (e.g. \"Farmer\"), below the list of marks. "
                 "Copy it exactly. Never use part of the marks description.",
    },
}


def build_card_schema(fields) -> dict:
    """build_field_schema(fields) plus a "page" verdict: is this scan the
    front of a card at all? (Some scans are a card's blank back.)"""
    schema = build_field_schema(fields)
    schema["properties"]["page"] = {
        "type": "object",
        "properties": {"is_card_front": {"type": "boolean"}, "reason": {"type": "string"}},
        "required": ["is_card_front", "reason"],
    }
    schema["required"] = ["page", "rows"]
    return schema


def build_card_prompt(fields) -> str:
    """Prompt template (with {image_path}) for one card, asking for exactly
    these fields. The reply uses build_card_schema(fields): a page verdict,
    and one row when the scan is a card front."""
    listing = "\n".join(f"- {f}: {CARD_FIELD_SPECS[f]['guide']}" for f in fields)
    return f"""Read the image at this exact path: {{image_path}}

These scans are single-page record cards from the Louisiana State Penitentiary. The FRONT of a card has the printed heading "LOUISIANA STATE PENITENTIARY", a Register Number and Name at the top right, and typed entries in printed boxes (Race, Age, Crime, Date Received, ...). The whole card is about ONE prisoner.

FIRST decide whether this scan is the FRONT of a card, and fill in "page":
- is_card_front: true only if the printed form is facing you, readable left to right, with typed entries in its boxes.
- It is NOT a card front if it is the BACK of a card: a mostly blank sheet, perhaps with a few handwritten dates or words such as "Reported", where the front's printing shows through faintly, mirrored and unreadable. Anything else that isn't a card front (a blank sheet, a different form, a ruler or colour chart) is also not one.
- reason: a few words saying what you see (e.g. "back of card: blank with handwritten 'Reported' dates", or "card front, Register Number 21399").
If it is NOT a card front, return "rows" as an empty list [] and stop: transcribe nothing.

If it IS a card front, return exactly ONE row, with row_number 1, holding these fields:
{listing}

Each field is an object with:
- value: the entry as written. Do not correct spelling, modernize wording, expand abbreviations, or paraphrase -- except where a field above says how to write it (the received and conviction day, month and year; discharge year).
- status: "ok" unless you are genuinely unsure of the entry (hard to read, or two readings are possible), or a field above says to use "review"; then "review". Crossed-out or corrected entries you can read are "ok": give the entry that stands.
- note: only when status is "review" -- at most 8 words saying why (e.g. "last digit smudged", "23 or 28"). Otherwise "".

Critical rules:
- Take each value from the box named for it. Boxes with similar headings (Date of Conviction / Date Received / Expiration..., Nativity / Birthplace of Father / Birthplace of Mother, Home Address / Address of Relative or Friend) are different fields.
- If a box is genuinely blank, value is "" with status "ok". If it is illegible, value is "" with status "review" and a note. Never guess or invent a value.
- Ignore the handwritten punishment and good-time lists, and pencilled filing numbers in the margins, except as a field above says.
"""
