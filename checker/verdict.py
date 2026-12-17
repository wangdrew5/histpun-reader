"""From readings to a color, cell by cell.

Evidence rules (CHECKER.md, "How a color is decided"):

  BLUE    the sheet value matches the register under the declared conventions,
          AND two independent blind readings (whole page, and a full-
          resolution strip) agree with each other and are clear, AND the
          person-row alignment is strong. The model calling something
          "clear" is necessary, never sufficient: one reading alone, or a
          reading that lists a plausible alternative, never gives BLUE.
  RED     the sheet value contradicts the register: the blind readings
          disagree with the sheet, AND a separate adjudication of a marked
          full-resolution crop finds the sheet value inconsistent with the
          handwriting (its own transcription is written before it sees the
          candidates, which are unlabelled and shuffled). Missing values
          (sheet blank, register filled) and values with nothing behind them
          (register blank) are judged the same way.
  YELLOW  anything else: uncertain or illegible handwriting, readings that
          disagree, uncertain row alignment, a disputed or unadjudicated
          difference, an abbreviation difference not declared a convention.
"""
from checker.normalize import MATCHING, compare, compare_date_part, is_ditto

LEG_RANK = {"clear": 0, "uncertain": 1, "illegible": 2}


def _worst(*legs):
    legs = [l for l in legs if l]
    return max(legs, key=lambda l: LEG_RANK.get(l, 3)) if legs else "illegible"


def resolve_dittos(cells: list, fallback=None) -> list:
    """cells: one pass's cells for one column in page order (None where the
    pass has no reading). Ditto marks are resolved HERE, deterministically,
    from the row above -- the model's own resolution is only cross-checked.
    fallback(k) gives another pass's resolved cell for rows this pass lacks."""
    out = []
    for k, c in enumerate(cells):
        if c is None:
            out.append(None)
            continue
        c = dict(c)
        if c["legibility"] == "blank":
            c["value"], c["legibility"] = "", "clear"
        if c.get("ditto") or is_ditto(c.get("raw")):
            c["ditto"] = True
            src = out[k - 1] if k > 0 else None
            if src is None and k > 0 and fallback:
                src = fallback(k - 1)
            if k == 0:
                c["ditto_issue"] = "ditto mark on the first row (it repeats the previous page)"
                c["legibility"] = _worst(c["legibility"], "uncertain")
            elif src is None:
                c["ditto_issue"] = "ditto mark whose source row was not read"
                c["legibility"] = _worst(c["legibility"], "uncertain")
            else:
                model_value = c.get("value", "")
                c["value"] = src["value"]
                c["legibility"] = _worst(c["legibility"], src["legibility"])
                if model_value and compare("text", model_value, src["value"]) not in MATCHING:
                    c["note"] = (c.get("note", "") + f" (model resolved the ditto as {model_value!r})").strip()
        out.append(c)
    return out


def adopt_missed_dittos(p1_cells: list, p2_cells: list) -> list:
    """The whole-page reading often misses a small ditto mark and calls the
    cell blank, while the full-resolution reading of the same cell clearly
    sees the mark. Return pass 1's (unresolved) cells with such a cell turned
    into a ditto, so pass 1 resolves it from ITS OWN reading of the row above
    and the two passes stay independent on the value: if they then agree,
    that is the usual two-reading agreement; if not, it is a conflict as
    before. A ditto that only pass 1 sees is left alone."""
    out = list(p1_cells)
    for k, (c1, c2) in enumerate(zip(p1_cells, p2_cells)):
        if k == 0 or c1 is None or c2 is None:
            continue
        p2_ditto = c2.get("ditto") or is_ditto(c2.get("raw"))
        p1_blank = not c1.get("ditto") and not is_ditto(c1.get("raw")) and \
            not str(c1.get("value") or "").strip() and not str(c1.get("raw") or "").strip() and \
            c1.get("legibility") in ("blank", "clear") and not c1.get("alternatives")
        if p2_ditto and p1_blank and c2.get("legibility") == "clear":
            out[k] = {**c1, "raw": c2.get("raw") or '"', "ditto": True, "value": "", "legibility": "clear",
                      "note": (str(c1.get("note") or "") + " (page reading showed no mark; the full-resolution "
                               "reading sees a ditto mark)").strip()}
    return out


def merge_cells(kind: str, p1: dict, p2: dict, conv: dict) -> dict:
    """One cell's combined page reading from pass 1 (whole page) and pass 2
    (full-resolution strip)."""
    if p1 is None and p2 is None:
        return None
    base = p2 or p1
    m = {"value": base["value"], "raw": base.get("raw", ""), "ditto": base.get("ditto", False),
         "p1": p1, "p2": p2, "fullres": p2 is not None,
         "ditto_issue": (p2 or {}).get("ditto_issue") or (p1 or {}).get("ditto_issue")}
    alts = []
    for c in (p1, p2):
        if c:
            alts += [a for a in c.get("alternatives", []) if compare(kind, a, base["value"], conv) not in MATCHING]
    if p1 is not None and p2 is not None:
        agree = compare(kind, p1["value"], p2["value"], conv) in MATCHING
        if not agree:
            m["legibility"] = "conflict"
            alts.insert(0, p1["value"])
        else:
            m["legibility"] = _worst(p1["legibility"], p2["legibility"])
        if bool(p1.get("ditto")) != bool(p2.get("ditto")) and not agree:
            m["ditto_issue"] = m["ditto_issue"] or "the two readings disagree about a ditto mark"
    else:
        m["legibility"] = base["legibility"]
    m["alternatives"] = list(dict.fromkeys(a for a in alts if a.strip() or a == ""))
    if m["legibility"] == "clear" and m["alternatives"]:
        m["legibility"] = "uncertain"
    return m


def _level(kind, sheet_value, page_value, part, conv):
    if part is not None:
        return compare_date_part(sheet_value, page_value, part)
    return compare(kind, sheet_value, page_value, conv)


def draft(kind: str, sheet_value, part, reading: dict, strong: bool, cfg: dict) -> dict:
    """First decision, before any adjudication. Returns
    {"color", "reason", "explain", "suggest", "needs_adj"}; color None
    while an adjudication is pending."""
    conv = cfg["conventions"]
    if not strong:
        return {"color": "yellow", "reason": "alignment_uncertain",
                "explain": "the person-row for this cell could not be confirmed on the scan", "suggest": ""}
    if reading is None:
        return {"color": "yellow", "reason": "no_reading", "explain": "no reading of this cell", "suggest": ""}
    leg = reading["legibility"]
    page_value = reading["value"]
    level = _level(kind, sheet_value, page_value, part, conv)
    if reading.get("ditto_issue"):
        return {"color": "yellow", "reason": "ditto_unresolved", "explain": reading["ditto_issue"], "suggest": ""}
    if leg == "illegible":
        return {"color": "yellow", "reason": "illegible", "explain": "the register entry is illegible",
                "suggest": ""}
    if leg == "clear":
        if level in MATCHING:
            if not reading["fullres"] and cfg.get("require_fullres_for_blue", True):
                return {"color": "yellow", "reason": "not_verified_fullres",
                        "explain": "matches the page reading, but no full-resolution reading confirmed it",
                        "suggest": ""}
            return {"color": "blue", "reason": "match_blank" if level == "both_blank" else "match",
                    "explain": "matches two independent readings of the register" +
                               (" (blank in both)" if level == "both_blank" else ""), "suggest": ""}
        if level == "abbreviation":
            if conv.get("accept_abbreviation_expansion") and (reading["fullres"] or not cfg.get("require_fullres_for_blue", True)):
                return {"color": "blue", "reason": "match_abbreviation",
                        "explain": f"register writes {page_value!r}; abbreviation accepted as a convention",
                        "suggest": ""}
            return {"color": "yellow", "reason": "abbreviation_difference",
                    "explain": f"register writes {page_value!r}; the sheet abbreviates or expands it",
                    "suggest": page_value}
        return {"color": None, "reason": level, "needs_adj": True, "explain": "", "suggest": page_value}
    # uncertain or conflicting readings
    readings = [page_value] + reading.get("alternatives", []) + \
               [c["value"] for c in (reading.get("p1"), reading.get("p2")) if c]
    if any(_level(kind, sheet_value, r, part, conv) in MATCHING + ("abbreviation",) for r in readings):
        why = "the two readings disagree" if leg == "conflict" else "the handwriting can be read more than one way"
        return {"color": "yellow", "reason": "readings_disagree" if leg == "conflict" else "uncertain_handwriting",
                "explain": f"{why}; the sheet value is one of the possible readings", "suggest": ""}
    return {"color": None, "reason": "uncertain_mismatch", "needs_adj": True, "explain": "", "suggest": page_value}


def finalize(d: dict, kind: str, sheet_value, part, reading: dict, adj: dict, sheet_label: str, cfg: dict) -> dict:
    """Decision after the adjudication (adj None if it didn't run)."""
    if d["color"] is not None:
        return d
    conv = cfg["conventions"]
    level = d["reason"]
    if adj is None:
        if reading["legibility"] == "clear" and not cfg.get("red_requires_adjudication", True):
            return {**d, "color": "red", "reason": "mismatch_unadjudicated",
                    "explain": f"two clear readings give {reading['value']!r} (not adjudicated)"}
        return {**d, "color": "yellow", "reason": "mismatch_unadjudicated",
                "explain": f"the readings give {reading['value']!r}, but the difference was not adjudicated"}
    verdicts = adj["verdicts"]
    sheet_v = verdicts.get(sheet_label, {}).get("verdict", "cannot_tell")
    evidence = verdicts.get(sheet_label, {}).get("evidence", "")
    adj_text = adj.get("transcription", "")
    adj_matches_sheet = adj["legibility"] in ("clear", "uncertain") and \
        _level(kind, sheet_value, adj_text, part, conv) in MATCHING
    if sheet_v == "inconsistent" and not adj_matches_sheet:
        suggestion = ""
        for label, v in verdicts.items():
            if label != sheet_label and v["verdict"] == "consistent":
                suggestion = adj.get("_texts", {}).get(label, "")
                break
        if not suggestion and adj["legibility"] == "clear":
            suggestion = adj_text
        if level == "sheet_blank":
            reason, what = "missing_confirmed", "the sheet cell is blank but the register has an entry"
        elif level == "page_blank":
            reason, what = "unexpected_value_confirmed", "the register cell is blank"
        else:
            reason, what = "mismatch_confirmed", "the sheet value contradicts the register"
        if reading["legibility"] != "clear" and not suggestion:
            what += " (the correct reading is itself uncertain)"
        return {**d, "color": "red", "reason": reason, "suggest": suggestion,
                "explain": f"{what}; adjudication: {evidence}".strip()}
    if sheet_v == "consistent" or adj_matches_sheet:
        return {**d, "color": "yellow", "reason": "mismatch_disputed",
                "explain": f"blind readings gave {reading['value']!r}, but the adjudication found the sheet value "
                           f"consistent with the handwriting ({evidence})"}
    return {**d, "color": "yellow", "reason": "mismatch_undecided",
            "explain": f"readings give {reading['value']!r}; the adjudication could not tell ({evidence})"}

