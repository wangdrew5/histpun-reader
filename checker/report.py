"""The audit report: every explanation, source reference and suggested
correction lives here, never in the spreadsheet.

  <name>.audit.csv   one row per checked cell (all colors), with the
                     original fill so any color can be undone
  <name>.audit.md    summary: totals, page pairing, alignment findings,
                     every RED cell, YELLOW reasons, what was not checked
"""
import csv
from collections import Counter

from common import atomic_write_text

CSV_COLUMNS = ["sheet_row", "cell", "header", "field", "part", "color", "reason", "sheet_value", "register_reading",
               "suggested_correction", "explanation", "legibility", "pass1_page_reading", "pass2_fullres_reading",
               "adjudication", "image", "printed_page", "page_row", "crop", "original_fill",
               "conditional_formatting", "notes"]

REASON_TEXT = {
    "match": "matches two independent readings",
    "match_blank": "blank in the sheet and in the register",
    "match_abbreviation": "abbreviation difference accepted as a convention",
    "rows_swapped": "right value, but on a row swapped with another",
    "alignment_uncertain": "row alignment uncertain",
    "no_reading": "no reading for this cell",
    "ditto_unresolved": "ditto mark could not be resolved",
    "illegible": "register entry illegible",
    "not_verified_fullres": "not confirmed at full resolution",
    "abbreviation_difference": "abbreviation differs from the register",
    "readings_disagree": "independent readings disagree",
    "uncertain_handwriting": "handwriting ambiguous",
    "mismatch_unadjudicated": "probable error, not adjudicated",
    "mismatch_disputed": "difference disputed by adjudication",
    "mismatch_undecided": "difference undecided",
    "mismatch_confirmed": "value contradicts the register",
    "missing_confirmed": "value missing from the sheet",
    "unexpected_value_confirmed": "sheet has a value where the register is blank",
    "halves_shifted": "left and right halves of the row belong to different people",
}


def _md_escape(s) -> str:
    return str(s if s is not None else "").replace("|", "\\|").replace("\n", " ")


def write_csv(path, cells: list):
    import io
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=CSV_COLUMNS, extrasaction="ignore")
    w.writeheader()
    for c in sorted(cells, key=lambda c: (c["sheet_row"], c["col"])):
        w.writerow(c)
    atomic_write_text(path, buf.getvalue())


def write_markdown(path, summary: dict, cells: list):
    L = []
    add = L.append
    add(f"# Histpun Checker audit: {summary['source_name']}\n")
    add(f"- Spreadsheet: `{summary['source']}` (sheet **{summary['sheet']}**, fingerprint `{summary['fingerprint'][:16]}`)")
    add(f"- Run: {summary['time']} · model `{summary['model']}` (effort {summary['effort']})"
        + (f", adjudication `{summary['adj_model']}`" if summary['adj_model'] != summary['model'] else ""))
    add(f"- Output: {summary['output'] or 'none (dry run: nothing was written)'}")
    add(f"- Fields checked: {', '.join(summary['fields']) or 'none'}")
    if summary.get("unmapped"):
        add(f"- Fields with no matching column (not checked): {', '.join(summary['unmapped'])}")
    add("")
    add("## Colors\n")
    pal = summary["palette"]
    add(f"- **BLUE** `{pal['blue']}`: strong source evidence the value is correct.")
    add(f"- **YELLOW** `{pal['yellow']}`: uncertain handwriting, ambiguous reading, missing evidence or uncertain row alignment.")
    add(f"- **RED** `{pal['red']}`: clear source evidence the value is wrong or missing.")
    add(f"- **ORANGE** `{pal.get('orange', '')}`: rows swapped. The value is confirmed like BLUE, but for a person "
        f"who belongs on another row; exchanging the two rows (or the swapped columns) makes them right.")
    add("- Unchecked cells keep their original formatting. Only background fills were changed; "
        "no value, formula, wording or row order was edited.\n")

    counts = Counter(c["color"] for c in cells)
    add("## Totals\n")
    add(f"{len(cells)} cells checked: **{counts.get('blue', 0)} blue**, **{counts.get('yellow', 0)} yellow**, "
        f"**{counts.get('red', 0)} red**, **{counts.get('orange', 0)} orange** (rows swapped).\n")
    by_field = {}
    for c in cells:
        by_field.setdefault(c["header"], Counter())[c["color"]] += 1
    if by_field:
        add("| Column | Blue | Yellow | Red | Orange |\n|---|---:|---:|---:|---:|")
        for h, cnt in by_field.items():
            add(f"| {_md_escape(h)} | {cnt.get('blue', 0)} | {cnt.get('yellow', 0)} | {cnt.get('red', 0)} | "
                f"{cnt.get('orange', 0)} |")
        add("")

    add("## Pages and pairing\n")
    add("Pairing by filename number is only a hypothesis; it is confirmed by the printed page numbers "
        "and by both halves' rows landing on the same sheet rows.\n")
    add("| Left | Right | Printed page (L / R) | Pairing | Rows (L / R) | Sheet rows | Findings |\n"
        "|---|---|---|---|---|---|---|")
    for p in summary["pages"]:
        add(f"| {p['left'] or '-'} | {p['right'] or '-'} | {p['page_numbers']} | {p['pairing']} | "
            f"{p['rows']} | {p['block']} | {p['n_findings']} |")
    add("")

    findings = summary["findings"]
    add("## Alignment findings\n")
    if not findings:
        add("None: every located page matched a contiguous run of sheet rows in order.\n")
    for f in findings:
        add(f"- **{f['image']}** ({f['type'].replace('_', ' ')}): {_md_escape(f['detail'])}")
    add("")

    reds = [c for c in cells if c["color"] == "red"]
    add(f"## RED cells ({len(reds)})\n")
    if reds:
        add("| Cell | Column | Sheet value | Suggested | Why | Source |\n|---|---|---|---|---|---|")
        for c in sorted(reds, key=lambda c: (c["sheet_row"], c["col"])):
            add(f"| {c['cell']} | {_md_escape(c['header'])} | {_md_escape(c['sheet_value'])} | "
                f"{_md_escape(c['suggested_correction'])} | {_md_escape(c['explanation'])} | "
                f"{c['image']} row {c['page_row']} |")
        add("")

    swaps = {}                                   # the same pair is usually found on both halves
    for f in findings:
        if f["type"] == "swapped_rows":
            swaps.setdefault(tuple(f.get("rows") or ()), []).append(f)
    oranges = [c for c in cells if c["color"] == "orange"]
    add(f"## ORANGE: swapped rows ({len(swaps)} pair(s), {len(oranges)} cells)\n")
    if swaps:
        add("Each pair holds two people in each other's places. Orange cells are right once the rows are "
            "exchanged; a red or yellow cell in such a row is judged against the person it actually holds.\n")
        for rows, fs in swaps.items():
            n_or = sum(1 for c in oranges if c["sheet_row"] in rows)
            add(f"- Sheet rows {' and '.join(map(str, rows))}: {n_or} orange cell(s). "
                + "; ".join(f"**{f['image']}**: {_md_escape(f['detail'])}" for f in fs))
        add("")

    yel = Counter(c["reason"] for c in cells if c["color"] == "yellow")
    add(f"## YELLOW cells ({sum(yel.values())}) by reason\n")
    for reason, n in yel.most_common():
        add(f"- {REASON_TEXT.get(reason, reason)}: {n}")
    add("\nEvery yellow cell, with its readings and explanation, is in the CSV.\n")

    sk = summary.get("skipped") or {}
    add("## Skipped\n")
    add(f"- {sk.get('blue', 0)} cells already had a blue fill (confirmed earlier, by the Checker or a person) "
        f"and {sk.get('blank', 0)} cells were blank. They were not checked and keep their formatting.\n")
    add("## Not checked\n")
    for line in summary["not_checked"] or ["Nothing outside the selection was skipped."]:
        add(f"- {line}")
    add("")

    add("## Existing formatting\n")
    pre = sum(1 for c in cells if c["original_fill"] not in ("none", ""))
    add(f"- {pre} colored cells already had a fill; the original fill of every colored cell is in the CSV "
        f"(`original_fill`) so it can be restored.")
    cf = sum(1 for c in cells if c["conditional_formatting"])
    if cf:
        add(f"- {cf} colored cells are covered by conditional formatting with a fill, which Excel/Sheets draws "
            f"OVER the Checker's color. See `conditional_formatting` in the CSV.")
    for line in summary.get("palette_warnings", []):
        add(f"- {line}")
    add("")
    add("## Conventions applied\n")
    for line in summary["conventions"]:
        add(f"- {line}")
    add("")
    add("## Caveats\n")
    add("- Every reading is a model reading. Agreement between the page reading, the full-resolution reading "
        "and the sheet is strong evidence, not proof; the sheet itself was partly produced with the same "
        "model family, so shared misreadings are possible. Check a human-verified sample (CHECKER.md) before "
        "relying on BLUE at scale.")
    add("- A row whose alignment is uncertain is never BLUE or RED.")
    atomic_write_text(path, "\n".join(L) + "\n")
