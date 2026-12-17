"""The Checker's three vision passes, all through the Reader's streaming
`claude -p` call (subscription login; no API key, no direct API calls).

  pass 1  page    the whole half, blind: row structure, row/column positions,
                  printed page number, and every requested field.
  pass 2  strips  full-resolution crops of a few rows x a few columns, still
                  blind: the same fields read again at native resolution.
  pass 3  adjudicate  only for cells where the sheet seems wrong or the
                  reading is unsure: a crop with the target row marked, the
                  model's own transcription FIRST, then a verdict on each
                  candidate (sheet value and readings, unlabelled, in
                  shuffled order).

Passes 1 and 2 never see the spreadsheet. The prompts are the Checker's
own; they state the same facts about the register's columns as the Reader
(what a column is), but none of its transcription habits beyond the
spreadsheet's declared conventions.
"""
import hashlib
import re

from claude_cli import call_claude_structured

PROMPT_VERSION = "checker-v1"
LEGIBILITY = ["clear", "uncertain", "illegible", "blank"]

HALF_LAYOUT = {
    "left": "the LEFT half of an opened register. Its printed columns are: Registered No., Name, Age, Height, "
            "Weight, Complexion, Eyes, Hair, Marks on Person, Marital Relations, Use of Tobacco, Education, "
            "Able to Read/Write, Years at School, Birthplace, Birthplace of Father.",
    "right": "the RIGHT half of an opened register. Its printed columns are: Birthplace of Mother, Occupation, "
             "Time of Conviction, Offence, Term of Imprisonment, Parish, Residence, Terms Served, When Received, "
             "Expiration of Sentence, Remarks.",
}
ANCHOR = {"left": "the Registered No. written at the left of the row",
          "right": "the Term of Imprisonment entry of the row"}
COLUMN_DEFS = {
    "name": 'the "Name" column. An alias written in the same ruled row is part of the entry.',
    "age": 'the narrow "Age" column just right of Name.',
    "race": 'the "Complexion" column (sometimes headed "Color"). A small qualifier written with it, such as '
            '"Dk." or "Lt.", is part of the entry.',
    "birthplace": 'the prisoner\'s own "Birthplace" column -- NOT "Birthplace of Father" (to its right) and '
                  'not "Birthplace of Mother".',
    "occupation": 'the "Occupation" column.',
    "time_of_conviction": 'the column headed "Time of Conviction", which holds a date written by the clerk. NOT '
                          '"Term of Imprisonment" (a length of time), not "When Received", not "Expiration of '
                          'Sentence". Never work a date out from other columns.',
    "offence": 'the "Offence" column.',
    "parish": 'the "Parish" column.',
    "residence": 'the "Residence" column.',
    "when_received": 'the "When Received" column (a date). NOT "Expiration of Sentence" just to its right.',
}

CONVENTIONS = """Transcription conventions (apply them to "value"; keep "raw" exactly as written):
- Write what is there: no spelling correction, no modernizing, no expanding or inventing abbreviations. Dates and ages stay as written text.
- Ditto marks (", ,,, do., -"-, "same", "same as above"): raw = the mark, ditto = true, value = the entry it repeats (the nearest row above with a real entry in that column). A ditto mark is normal and is not by itself a reason for "uncertain".
- Offence: leave repeat-offence counters such as "(2nd)", "(3)" or a trailing "2", and counts and sentence lengths such as "2 counts", "6 years each", "1 yr. 6 mos.", "consecutive" or "life", out of value (keep them in raw). "Burglary 2 counts 6 years each" has value "Burglary". Ages ("between 12 and 18 years of age") and acts ("Act 9 of 1912") are part of the offence and stay.
- A cell that is empty in the register: value "", raw "", legibility "blank"."""

LEGIBILITY_RULES = """Legibility, judged for each cell separately:
- "clear": every character is readable and you see no other plausible reading.
- "uncertain": you have a best reading but another is plausible -- put each plausible alternative in "alternatives".
- "illegible": you cannot read it; value "".
- "blank": nothing is written.
Never guess or fill in a value from what would be typical. Say "uncertain" whenever a letter could be read two ways."""

ROW_RULES = """Rows: one per person, delimited by the ruled lines, top to bottom. Most pages hold 21 people, but count what is really there. A long entry continued on a second handwritten line inside the same ruled row (or slightly overflowing below) belongs to that row -- join it; it is not a new person. Use {anchor} to count people: there is one per person."""

_CELL_PROPS = {
    "raw": {"type": "string"},
    "value": {"type": "string"},
    "ditto": {"type": "boolean"},
    "legibility": {"type": "string", "enum": LEGIBILITY},
    "alternatives": {"type": "array", "items": {"type": "string"}},
    "note": {"type": "string"},
}
CELL_SCHEMA = {"type": "object", "properties": _CELL_PROPS, "required": list(_CELL_PROPS)}


class BadReply(Exception):
    """A reply that must not be saved or used."""


# --- pass 1 -------------------------------------------------------------------

def page_schema(fields: list) -> dict:
    row_props = {"row_number": {"type": "integer"}, "y_top": {"type": "number"}, "y_bottom": {"type": "number"},
                 "anchor": {"type": "string"}}
    row_props.update({f: CELL_SCHEMA for f in fields})
    return {
        "type": "object",
        "properties": {
            "page_number": {"type": "object", "properties": {
                "value": {"type": "string"}, "legibility": {"type": "string", "enum": LEGIBILITY}},
                "required": ["value", "legibility"]},
            "columns": {"type": "array", "items": {"type": "object", "properties": {
                "field": {"type": "string", "enum": fields}, "x_left": {"type": "number"},
                "x_right": {"type": "number"}}, "required": ["field", "x_left", "x_right"]}},
            "rows": {"type": "array", "items": {"type": "object", "properties": row_props,
                                                "required": list(row_props)}},
        },
        "required": ["page_number", "columns", "rows"],
    }


def page_prompt(side: str, fields: list, image_path) -> str:
    listing = "\n".join(f"- {f}: {COLUMN_DEFS[f]}" for f in fields)
    return f"""CHECKER PASS page. Read the image at this exact path: {image_path}

It is a photograph of {HALF_LAYOUT[side]} The register is the Louisiana State Penitentiary convict register, 1911-1916, handwritten in cursive. The edge of the facing page may be visible; ignore it.

You are making an independent transcription for an accuracy audit. You have not been shown any other transcription, and must not assume what entries "should" say.

{ROW_RULES.format(anchor=ANCHOR[side])}

Return:
- page_number: the page number printed or written at the top of this half, and its legibility.
- columns: for each field below, the left and right edges of its column as fractions (0 to 1) of the image width.
- rows: for every person, top to bottom: row_number (1, 2, 3, ...), y_top and y_bottom (the ruled lines above and below the row, as fractions 0 to 1 of the image height), anchor ({ANCHOR[side]}, as written), and each field below as a cell.

Fields:
{listing}

Each cell: raw, value, ditto, legibility, alternatives, note.

{CONVENTIONS}

{LEGIBILITY_RULES}
"""


def _check_cell(cell, where):
    if not isinstance(cell, dict):
        raise BadReply(f"{where}: not an object")
    for k in ("raw", "value", "note"):
        if not isinstance(cell.get(k, ""), str):
            raise BadReply(f"{where}: {k} is not text")
    if cell.get("legibility") not in LEGIBILITY:
        raise BadReply(f"{where}: bad legibility {cell.get('legibility')!r}")
    alts = cell.get("alternatives", [])
    if not isinstance(alts, list) or not all(isinstance(a, str) for a in alts):
        raise BadReply(f"{where}: alternatives must be a list of text")
    return {"raw": cell.get("raw", ""), "value": cell.get("value", ""), "ditto": bool(cell.get("ditto")),
            "legibility": cell["legibility"], "alternatives": [a for a in alts if a.strip()],
            "note": cell.get("note", "")}


def _frac(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and 0.0 <= v <= 1.0 else None


def parse_page(structured: dict, fields: list) -> dict:
    if not isinstance(structured, dict):
        raise BadReply("reply is not an object")
    rows = structured.get("rows")
    if not isinstance(rows, list) or not rows:
        raise BadReply("the reading has no rows")
    out_rows = []
    for i, r in enumerate(rows):
        if not isinstance(r, dict) or r.get("row_number") != i + 1:
            raise BadReply(f"row numbers must run 1..{len(rows)} in order")
        cells = {}
        for f in fields:
            if f not in r:
                raise BadReply(f"row {i + 1} is missing {f}")
            cells[f] = _check_cell(r[f], f"row {i + 1} {f}")
        out_rows.append({"row": i + 1, "y_top": _frac(r.get("y_top")), "y_bottom": _frac(r.get("y_bottom")),
                         "anchor": str(r.get("anchor", "")), "cells": cells})
    pn = structured.get("page_number") or {}
    columns = {}
    for c in structured.get("columns") or []:
        if isinstance(c, dict) and c.get("field") in fields:
            l, rr = _frac(c.get("x_left")), _frac(c.get("x_right"))
            if l is not None and rr is not None and l < rr:
                columns[c["field"]] = (l, rr)
    return {"page_number": {"value": str(pn.get("value", "")),
                            "legibility": pn.get("legibility") if pn.get("legibility") in LEGIBILITY else "illegible"},
            "columns": columns, "rows": out_rows}


# --- pass 2 -------------------------------------------------------------------

def strips_schema(strip_ids: list, fields: list) -> dict:
    cell = {"type": "object", "properties": {"field": {"type": "string", "enum": fields}, **_CELL_PROPS},
            "required": ["field", *_CELL_PROPS]}
    return {"type": "object", "properties": {"rows": {"type": "array", "items": {
        "type": "object", "properties": {
            "strip_id": {"type": "string", "enum": strip_ids}, "position": {"type": "integer"},
            "cells": {"type": "array", "items": cell}},
        "required": ["strip_id", "position", "cells"]}}}, "required": ["rows"]}


def strips_prompt(side: str, strips: list) -> str:
    """strips: [{"id", "path", "fields"}]."""
    listing = "\n".join(f'- strip "{s["id"]}": {s["path"]}\n  fields: {", ".join(s["fields"])}' for s in strips)
    used = list(dict.fromkeys(f for s in strips for f in s["fields"]))
    defs = "\n".join(f"- {f}: {COLUMN_DEFS[f]}" for f in used)
    return f"""CHECKER PASS strips. Read each image file listed below. Each is a full-resolution crop ("strip") of a photograph of {HALF_LAYOUT[side]} (Louisiana State Penitentiary convict register, 1911-1916, handwritten cursive.) A strip shows a few consecutive person-rows and only some of the columns.

You are making an independent transcription for an accuracy audit. You have not been shown any other transcription.

Strips:
{listing}

Fields:
{defs}

For each strip, list the person-rows that are fully or mostly inside the crop, top to bottom, as position 1, 2, 3, ... Skip a row that is mostly cut off at the top or bottom edge. Rows are delimited by the ruled lines; text continued on a second line inside the same ruled row belongs to that row. For each row give one cell per field listed for that strip (field, raw, value, ditto, legibility, alternatives, note).

If a ditto mark's source row is not in the strip, keep raw = the mark, ditto = true, and value = "".

{CONVENTIONS}

{LEGIBILITY_RULES}
"""


def parse_strips(structured: dict, strips: list) -> dict:
    """{strip_id: [ {field: cell} in position order ]}."""
    if not isinstance(structured, dict) or not isinstance(structured.get("rows"), list):
        raise BadReply("reply has no rows list")
    wanted = {s["id"]: set(s["fields"]) for s in strips}
    out = {sid: {} for sid in wanted}
    for r in structured["rows"]:
        if not isinstance(r, dict) or r.get("strip_id") not in wanted:
            raise BadReply(f"row for an unknown strip: {r!r:.120}")
        pos = r.get("position")
        if not isinstance(pos, int) or isinstance(pos, bool) or pos < 1:
            raise BadReply("bad position")
        cells = {}
        for c in r.get("cells") or []:
            if isinstance(c, dict) and c.get("field") in wanted[r["strip_id"]]:
                cells[c["field"]] = _check_cell(c, f"strip {r['strip_id']} row {pos} {c['field']}")
        if pos in out[r["strip_id"]]:
            raise BadReply(f"strip {r['strip_id']} lists position {pos} twice")
        out[r["strip_id"]][pos] = cells
    result = {}
    for sid, by_pos in out.items():
        positions = sorted(by_pos)
        if positions != list(range(1, len(positions) + 1)):
            raise BadReply(f"strip {sid} positions must run 1..N")
        result[sid] = [by_pos[p] for p in positions]
    return result


# --- pass 3 -------------------------------------------------------------------

ADJ_VERDICTS = ["consistent", "inconsistent", "cannot_tell"]


def adjudicate_schema(target_ids: list, labels: list = None) -> dict:
    return {"type": "object", "properties": {"rows": {"type": "array", "items": {
        "type": "object", "properties": {
            "target_id": {"type": "string", "enum": target_ids},
            "transcription": {"type": "string"},
            "legibility": {"type": "string", "enum": LEGIBILITY},
            "candidates": {"type": "array", "items": {"type": "object", "properties": {
                "label": {"type": "string", **({"enum": labels} if labels else {})}, "verdict": {"type": "string", "enum": ADJ_VERDICTS},
                "evidence": {"type": "string"}}, "required": ["label", "verdict", "evidence"]}},
            "note": {"type": "string"}},
        "required": ["target_id", "transcription", "legibility", "candidates", "note"]}}}, "required": ["rows"]}


def shuffled_candidates(target_key: str, texts: list) -> list:
    """Deterministic shuffle, labels A, B, C... (no source is named)."""
    uniq = list(dict.fromkeys(texts))
    order = sorted(uniq, key=lambda t: hashlib.sha1((target_key + "|" + t).encode()).hexdigest())
    return [{"label": chr(65 + i), "text": t} for i, t in enumerate(order)]


def adjudicate_prompt(side: str, targets: list) -> str:
    """targets: [{"id", "path", "field", "candidates": [{"label","text"}], "context"}]."""
    blocks = []
    for t in targets:
        cands = "\n".join(f'    {c["label"]}: "{c["text"]}"' if c["text"] else f'    {c["label"]}: (empty cell)'
                          for c in t["candidates"])
        blocks.append(f'- target "{t["id"]}": {t["path"]}\n  column: {COLUMN_DEFS[t["field"]]}\n'
                      f'  the target row is the one marked by the red bar in the left margin. {t["context"]}\n'
                      f'  candidate readings:\n{cands}')
    listing = "\n".join(blocks)
    return f"""CHECKER PASS adjudicate. Each target below has its own image: a full-resolution crop of a photograph of {HALF_LAYOUT[side]} (Louisiana State Penitentiary convict register, 1911-1916, handwritten cursive.)

For each target:
1. FIRST read the target cell yourself and write your transcription and its legibility, before looking at the candidates.
2. THEN judge each candidate reading (give each verdict's "label" as the bare letter, e.g. "A") against the handwriting: "consistent" (the strokes support it), "inconsistent" (some letter, number or word visibly contradicts it -- say which), or "cannot_tell". Give short visual evidence for every verdict.

The candidates come from different transcriptions. Any of them, or all of them, may be wrong; their order means nothing; do not assume one is correct, and do not prefer a candidate because it looks typical.

{listing}

{CONVENTIONS}
A candidate that differs from the handwriting only by these conventions (a ditto mark written out as the value it repeats, a repeat-offence counter, count or sentence length left out) is "consistent". An empty candidate is consistent only if the cell is blank.

{LEGIBILITY_RULES}
"""


def _norm_label(x) -> str:
    """'A', ' a ', 'A:', '"A"', 'Candidate A' -> 'A'."""
    t = str(x or "").strip().strip('"\'').strip()
    if t.lower().startswith("candidate"):
        t = t[len("candidate"):].strip()
    m = re.match(r"^\(?([A-Za-z])\s*(?:[:.)\-]|$)", t)   # 'A', 'A:', 'A) ...', 'A: "the text"'
    return m.group(1).upper() if m else t.upper()


def parse_adjudication(structured: dict, targets: list) -> tuple:
    """-> ({target_id: result}, [problem, ...]). A target whose verdicts are
    incomplete is left out (and named in the problems) instead of throwing
    away every other target of the batch. Raises BadReply only when nothing
    in the reply is usable."""
    if not isinstance(structured, dict) or not isinstance(structured.get("rows"), list):
        raise BadReply("reply has no rows list")
    by_id = {t["id"]: t for t in targets}
    out, problems = {}, {}
    for r in structured["rows"]:
        if not isinstance(r, dict) or r.get("target_id") not in by_id or r["target_id"] in out:
            continue
        tid = r["target_id"]
        labels = {c["label"] for c in by_id[tid]["candidates"]}
        # replies sometimes give the candidate's text ("Ark.") instead of its letter ("B")
        by_text = {str(c["text"]).strip(): c["label"] for c in by_id[tid]["candidates"]}
        verdicts = {}
        for c in r.get("candidates") or []:
            if not isinstance(c, dict):
                continue
            raw = str(c.get("label") if c.get("label") is not None else "").strip()
            lbl = raw if raw in labels else (by_text.get(raw) or by_text.get(raw.strip('"\'')) or _norm_label(raw))
            verdict = str(c.get("verdict") or "").strip().lower()
            if lbl in labels and verdict in ADJ_VERDICTS and lbl not in verdicts:
                verdicts[lbl] = {"verdict": verdict, "evidence": str(c.get("evidence", ""))}
        legibility = str(r.get("legibility") or "").strip().lower()
        if set(verdicts) != labels or legibility not in LEGIBILITY:
            why = []
            if set(verdicts) != labels:
                why.append(f"no usable verdict for candidate(s) {', '.join(sorted(labels - set(verdicts)))}")
            if legibility not in LEGIBILITY:
                why.append(f"legibility {r.get('legibility')!r}")
            problems[tid] = f"target {tid}: " + "; ".join(why)
            continue
        problems.pop(tid, None)
        out[tid] = {"transcription": str(r.get("transcription", "")), "legibility": legibility,
                    "verdicts": verdicts, "note": str(r.get("note", ""))}
    for tid in by_id:
        if tid not in out and tid not in problems:
            problems[tid] = f"target {tid}: no verdict"
    if not out:
        raise BadReply("; ".join(problems.values()) or "no usable target")
    return out, list(problems.values())


# --- the call -------------------------------------------------------------------

def call(prompt: str, schema: dict, image_dir, extra_dirs, model: str, effort: str, timeout: float) -> dict:
    return call_claude_structured(prompt, schema, image_dir, extra_dirs=extra_dirs, model=model,
                                  effort=effort, timeout=timeout)
