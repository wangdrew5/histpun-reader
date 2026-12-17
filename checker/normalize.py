"""Comparing a spreadsheet value with a register reading.

The spreadsheet follows intentional transcription conventions (ditto marks
resolved, repeat-offence counters left out, ...). Those differences are not
errors; this module decides which differences are conventions and which are
real. It knows nothing about Claude or Excel.

compare() returns one of:
  exact          identical text
  equivalent     same content under a convention (case, spacing, punctuation,
                 "&"/"and", name order, counters, same number/date)
  abbreviation   one side abbreviates the other ("La." / "Louisiana")
  mismatch       different content
  both_blank / sheet_blank / page_blank
"""
import colorsys
import datetime as dt
import difflib
import re
import unicodedata
from fractions import Fraction

MATCHING = ("exact", "equivalent", "both_blank")

DITTO_RE = re.compile(r"""^\s*(?:["“”〃″'′,]+|-+\s*["“”]?\s*-+|do\.?|ditto|same|same as above)\s*$""",
                      re.IGNORECASE)
PAREN_COUNTER_RE = re.compile(r"\(\s*\d+\s*(?:st|nd|rd|th|d)?\s*\)", re.IGNORECASE)
TRAILING_COUNTER_RE = re.compile(r"\s+\(?\d+\s*(?:st|nd|rd|th|d)?\)?\s*$", re.IGNORECASE)

MONTHS = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3, "apr": 4, "april": 4,
    "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9,
    "september": 9, "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}
MONTH_ABBR = ["", "Jan", "Feb", "Mar", "Apr", "May", "June", "July", "Aug", "Sept", "Oct", "Nov", "Dec"]


def is_blue(rgb, hue_range=(190, 250)) -> bool:
    """A blue-ish fill (any shade a person would call blue, including the
    Checker's own 9BC2E6); grey, white, cyan-green and purple are not."""
    if not rgb or len(rgb) != 6:
        return False
    try:
        r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return False
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    return hue_range[0] <= h * 360 <= hue_range[1] and s >= 0.25 and 0.15 <= l <= 0.96


def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def is_ditto(raw) -> bool:
    return isinstance(raw, str) and bool(DITTO_RE.match(raw))


def as_text(v) -> str:
    """How a spreadsheet value reads as text (21.0 -> "21")."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, dt.datetime):
        return f"{MONTH_ABBR[v.month]} {v.day}/{v.year}"
    if isinstance(v, dt.date):
        return f"{MONTH_ABBR[v.month]} {v.day}/{v.year}"
    return str(v).strip()


def canon(s: str, ampersand=True) -> str:
    s = unicodedata.normalize("NFKC", s).lower()
    if ampersand:
        s = s.replace("&", " and ")
    s = re.sub(r"[^\w\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def compact(s: str) -> str:
    return re.sub(r"[\W_]+", "", s)


_WORDNUM = (r"(?:a|an|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|fifteen|eighteen|twenty|"
            r"twenty[- ]five|thirty|forty|fifty)")
_DIGNUM = r"(?:\(\s*\d+\s*\)|\d+(?:\s*[½¼¾]|\s+\d+\s*/\s*\d+)?(?:st|nd|rd|th|d)?)"
_NUM = rf"(?:{_DIGNUM}\s*|\b{_WORDNUM}\s+)"
_UNIT = r"(?:counts?|cts?|commitments?|charges?|years?|yrs?|months?|mos?|mths?|weeks?|wks?|days?)\b\.?"
_MOD = r"(?:each|ea\b\.?|concurrent(?:ly)?|consecutive(?:ly)?|at\s+hard\s+labou?r)"
# "2 counts", "6 years each", "3 to 5 yrs", "1 yr. 6 mos.", "(2 counts)", "(18) Months", "2nd count", "life"
SENTENCE_RE = re.compile(
    rf"(?:\(\s*|\b|(?=\())(?:(?:on|for)\s+)?(?<![\w$.]){_NUM}(?:(?:to|-|or)\s*{_NUM})?{_UNIT}"
    rf"(?:\s*(?:and|&|,)?\s*{_NUM}{_UNIT})*(?:\s*[.,]?\s*{_MOD})*\s*\)?"
    rf"|\(\s*{_MOD}\s*\)|\b{_MOD}\b|\b(?:for\s+)?life\b",
    re.IGNORECASE)
# an age, not a sentence: "between 12 and 18 years", "under 18 years of age"
_AGE_BEFORE_RE = re.compile(r"(?:between|bet\b\.?|under|over|age|aged)\s+(?:\d+\s*(?:and|&|to|-)\s*)?$", re.IGNORECASE)
_AGE_AFTER_RE = re.compile(r"\s*(?:of\s+age|old)\b", re.IGNORECASE)
_DANGLING_RE = re.compile(r"(?:[\s,;:&+\-–—.]+|\s+(?:and|on|for)\b)+$", re.IGNORECASE)
_LEADING_RE = re.compile(r"^(?:[\s,;:&+\-–—.]+|(?:and|on|for)\b\s*)+", re.IGNORECASE)
_SMALL_TRAILING_COUNTER_RE = re.compile(r"\s+\(?\d{1,2}\s*(?:st|nd|rd|th|d)?\)?\s*$", re.IGNORECASE)


def _strip_sentences(s: str) -> str:
    def repl(m):
        if _AGE_BEFORE_RE.search(s[:m.start()]) or _AGE_AFTER_RE.match(s, m.end()):
            return m.group(0)
        return " "
    return SENTENCE_RE.sub(repl, s)


def strip_counters(s: str) -> str:
    """Leave out what the Offence column does not record: repeat-offence
    counters ("(2nd)", a trailing "2") and counts and sentence lengths
    ("2 counts", "6 years each", "consecutive"). Ages ("between 12 and 18
    years"), acts and years ("Act 9 of 1912") are kept. Falls back to the
    text as written if nothing would be left."""
    orig = re.sub(r"\s+", " ", s).strip()
    t = _strip_sentences(orig)
    t = PAREN_COUNTER_RE.sub(" ", t)
    t = re.sub(r"\s+", " ", t).strip()
    if t != orig:                  # tidy only what removing created ("Burglary -", ", Larceny")
        t = _LEADING_RE.sub("", _DANGLING_RE.sub("", t))
        t = re.sub(r"\s*[-–—]\s*(?=[&+,;]|and\b)", " ", t)
        t = re.sub(r"\s*([-–—,;+&])(?:\s*[-–—,;])+\s*", r" \1 ", t)
        t = re.sub(r"\s+([,;.])", r"\1", t)
    t = _SMALL_TRAILING_COUNTER_RE.sub("", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t or orig


def _abbrev_token(short: str, long: str) -> bool:
    if not short or not long or len(short) >= len(long) or short[0] != long[0]:
        return False
    it = iter(long)
    return all(ch in it for ch in short)


def _tokens_abbrev(a: list, b: list) -> bool:
    """Every token of a equals or abbreviates the matching token of b (or the
    other way round, token by token), or a single token spells b's initials."""
    if len(a) == len(b) and a != b:
        return all(x == y or _abbrev_token(x, y) or _abbrev_token(y, x) for x, y in zip(a, b))
    for s, l in ((a, b), (b, a)):
        if len(s) == 1 and len(l) > 1 and s[0] == "".join(t[0] for t in l):
            return True
    return False


def _text_level(field_kind: str, sheet: str, page: str, conv: dict) -> str:
    if sheet.strip() == page.strip():
        return "exact"
    if field_kind == "offence" and conv.get("strip_offence_counters", True):
        sheet, page = strip_counters(sheet), strip_counters(page)
    amp = conv.get("ampersand_equals_and", True)
    cs, cp = canon(sheet, amp), canon(page, amp)
    if compact(cs) == compact(cp):
        return "equivalent"
    ts, tp = cs.split(), cp.split()
    if field_kind == "name" and conv.get("name_order_free", True) and sorted(ts) == sorted(tp):
        return "equivalent"
    if _tokens_abbrev(ts, tp):
        return "abbreviation"
    if field_kind == "name" and conv.get("name_order_free", True) and _tokens_abbrev(sorted(ts), sorted(tp)):
        return "abbreviation"
    return "mismatch"


def parse_age(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return Fraction(v).limit_denominator(8)
    s = unicodedata.normalize("NFKC", str(v)).replace("⁄", "/").strip()
    m = re.fullmatch(r"(\d+)(?:\s+(\d+)\s*/\s*(\d+))?|(\d+)\s*/\s*(\d+)", s)
    if not m:
        return None
    if m.group(4):
        return Fraction(int(m.group(4)), int(m.group(5)))
    out = Fraction(int(m.group(1)))
    if m.group(2):
        out += Fraction(int(m.group(2)), int(m.group(3)))
    return out


def parse_date(v):
    """(year, month, day), any part None when not determinable."""
    if isinstance(v, dt.datetime) or isinstance(v, dt.date):
        return (v.year, v.month, v.day)
    if is_blank(v):
        return (None, None, None)
    s = unicodedata.normalize("NFKC", str(v)).lower().replace(",", " ").replace(".", " ")
    month = day = year = None
    m = re.search(r"\b([a-z]{3,9})\b", s)
    if m and m.group(1) in MONTHS:
        month = MONTHS[m.group(1)]
        nums = [int(x) for x in re.findall(r"\d+", s)]
        if nums:
            if len(nums) >= 2:
                day, year = nums[0], nums[1]
            elif nums[0] > 31:
                year = nums[0]
            else:
                day = nums[0]
    else:
        m = re.fullmatch(r"\s*(\d{1,2})\s*[/-]\s*(\d{1,2})\s*[/-]\s*(\d{2,4})\s*", s)
        if m:
            month, day, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        else:
            m = re.fullmatch(r"\s*(\d{4})\s*-\s*(\d{1,2})\s*-\s*(\d{1,2})(?:\s.*)?", s)
            if m:
                year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if year is not None and year < 100:
        year += 1900
    if day is not None and not 1 <= day <= 31:
        day = None
    return (year, month, day)


def date_part_value(v, part: int):
    """A Day / Month / Year cell's value as a number (part 0=day,1=month,2=year)."""
    if is_blank(v):
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return (v.day, v.month, v.year)[part]
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        return n + 1900 if part == 2 and n < 100 else n
    s = str(v).strip().lower().rstrip(".")
    if part == 1 and s in MONTHS:
        return MONTHS[s]
    if s.isdigit():
        n = int(s)
        return n + 1900 if part == 2 and n < 100 else n
    return "unparsed:" + s


def compare(field_kind: str, sheet_value, page_value: str, conv: dict = None) -> str:
    conv = conv or {}
    sb, pb = is_blank(sheet_value), is_blank(page_value)
    if sb and pb:
        return "both_blank"
    if sb:
        return "sheet_blank"
    if pb:
        return "page_blank"
    sheet_text = as_text(sheet_value)
    if field_kind == "age":
        a, b = parse_age(sheet_value), parse_age(page_value)
        if a is not None and b is not None:
            return "exact" if sheet_text == page_value.strip() else ("equivalent" if a == b else "mismatch")
    if field_kind == "date":
        ps, pp = parse_date(sheet_value), parse_date(page_value)
        if None not in ps and None not in pp:
            return "equivalent" if ps == pp else "mismatch"
    return _text_level(field_kind, sheet_text, page_value, conv)


def compare_date_part(sheet_cell, page_value: str, part: int) -> str:
    """One of the three Day/Month/Year cells against the register's date."""
    want = parse_date(page_value)[(2, 1, 0)[part]]
    have = date_part_value(sheet_cell, part)
    if have is None and (is_blank(page_value)):
        return "both_blank"
    if have is None:
        return "sheet_blank"
    if is_blank(page_value):
        return "page_blank"
    if want is None:
        return "mismatch"  # the register's date can't be read for this part
    return "equivalent" if have == want else "mismatch"


_sim_cache = {}


def similarity(field_kind: str, a, b, conv: dict = None) -> float:
    """0..1, for row alignment. Blank on either side is handled by the caller."""
    key = (field_kind, as_text(a), as_text(b))
    hit = _sim_cache.get(key)
    if hit is not None:
        return hit
    level = compare(field_kind, a, as_text(b), conv)
    if level in ("exact", "equivalent"):
        out = 1.0
    elif level == "abbreviation":
        out = 0.85
    elif field_kind == "age":
        x, y = parse_age(a), parse_age(as_text(b))
        out = 0.4 if (x is not None and y is not None and abs(x - y) <= 1) else 0.0
    elif field_kind == "date":
        pa, pb = parse_date(a), parse_date(as_text(b))
        known = [(x, y) for x, y in zip(pa, pb) if x is not None and y is not None]
        out = (sum(x == y for x, y in known) / 3) if known else 0.0
    else:
        sa, sb = canon(as_text(a)), canon(as_text(b))
        if field_kind == "offence":
            sa, sb = strip_counters(sa), strip_counters(sb)
        m = difflib.SequenceMatcher(None, sa, sb)
        out = m.ratio() if m.quick_ratio() >= 0.4 else 0.0
        if field_kind == "name":
            m2 = difflib.SequenceMatcher(None, " ".join(sorted(sa.split())), " ".join(sorted(sb.split())))
            out = max(out, m2.ratio())
    if len(_sim_cache) > 500000:
        _sim_cache.clear()
    _sim_cache[key] = out
    return out
