"""One Checker run: read scans blind -> locate each page in the sheet ->
decide each cell -> adjudicate doubtful differences -> re-check the target
cells -> color a copy -> write the audit report.

The order matters for independence: every reading that can be made without
the spreadsheet (passes 1 and 2) is made and saved before any comparison.
"""
import datetime as dt
import fnmatch
import json
import os
import re
import shutil
from collections import Counter
from pathlib import Path

from openpyxl.utils import get_column_letter

from checker import scans, vision
from checker.align import align_half, align_strip
from checker.config import FIELD_KIND, FIELD_LABEL, FIELDS, half_of, resolve_columns
from checker.normalize import as_text, is_blank, is_blue, is_ditto, parse_date
from checker.report import write_csv, write_markdown
from checker.sheet_xlsx import (XlsxSheet, excel_lock_file, sha256_bytes, verify_copy,
                                write_colored_copy)
from checker.store import Store, key_for
from checker.verdict import adopt_missed_dittos, draft, finalize, merge_cells, resolve_dittos
from common import atomic_write_text, now_iso

WEIGHTS = {"name": 3.0, "age": 1.0, "race": 1.0, "birthplace": 1.5, "occupation": 1.0,
           "time_of_conviction": 1.5, "offence": 2.0, "parish": 1.5, "residence": 2.0, "when_received": 1.0}
PART_NAMES = ("day", "month", "year")
# Subscription limits the Reader's RATE_LIMIT_RE does not recognise.
LIMIT_RE = re.compile(r"session limit|weekly limit|usage limit|limit .{0,3}resets", re.IGNORECASE)
# The CLI isn't signed in (or its sign-in expired): no point trying more images.
AUTH_RE = re.compile(r"failed to authenticate|not logged in|authentication_error|oauth (session|token)|"
                     r"invalid api key|please run /login|login (has )?expired|credentials", re.IGNORECASE)


class StopReading(Exception):
    """Usage limit, or too many failures in a row: stop calling Claude."""


class HalfReading:
    def __init__(self, half, p1, strips, p2):
        self.half, self.p1, self.strips, self.p2 = half, p1, strips, p2
        self.side = half.side
        self.n = len(p1["rows"])
        self.cells = {}
        self.align = None
        self.strip_crop = {}


def parse_range(text):
    m = re.fullmatch(r"\s*(\d+)\s*(?:-\s*(\d+))?\s*", text or "")
    if not m:
        raise SystemExit(f"--range must look like 90-120, not {text!r}")
    lo = int(m.group(1))
    return lo, int(m.group(2) or lo)


class Checker:
    def __init__(self, cfg: dict, args, out=print, before_write=None):
        self.cfg, self.args, self.out = cfg, args, out
        self.before_write = before_write  # test hook: called just before the re-check
        self.store = Store(cfg["cache_dir"])
        self.model = cfg["model"]
        self.effort = cfg["effort"]
        self.adj_model = cfg.get("adjudication_model") or self.model
        self.adj_effort = cfg.get("adjudication_effort") or self.effort
        self.conv = cfg["conventions"]
        self.stopped = None
        self.auth_problem = None
        self.failed = {}
        self.calls = 0
        self.skipped = Counter()
        self._side_rows = None

    # --- the spreadsheet -----------------------------------------------------------

    def open_sheet(self, data=None):
        src = str(self.cfg["spreadsheet"])
        if src.startswith("https://docs.google.com/") or src.startswith("gsheet:"):
            from checker.sheet_gsheets import GoogleSheet
            return GoogleSheet(src, self.cfg["sheet"], self.cfg["header_row"], self.cfg)
        return XlsxSheet(src, self.cfg["sheet"], self.cfg["header_row"], data=data)

    def cell_targets(self, sheet, r, field):
        """[(col, part)] cells of this field on row r. A date in one cell is
        part None; Day/Month/Year columns give parts 0/1/2, unless the Day
        cell already holds a whole date (then only that cell is checked)."""
        m = self.colmap[field]
        if m["kind"] == "single":
            return [(m["col"], None)]
        day = sheet.value(r, m["cols"][0])
        if isinstance(day, (dt.date, dt.datetime)) or (isinstance(day, str) and None not in parse_date(day)):
            return [(m["cols"][0], None)]
        return [(c, i) for i, c in enumerate(m["cols"])]

    def align_value(self, sheet, r, field):
        m = self.colmap[field]
        if m["kind"] == "single":
            return sheet.value(r, m["col"])
        d, mo, y = (sheet.value(r, c) for c in m["cols"])
        if isinstance(d, (dt.date, dt.datetime)):
            return d
        if all(not is_blank(v) for v in (d, mo, y)):
            return f"{as_text(mo)} {as_text(d)}/{as_text(y)}"
        return None

    def sheet_cmp_value(self, sheet, r, col):
        """The sheet value a cell is judged by. A ditto mark typed into the
        sheet (\" or do.) stands for the value of the sheet row above, as it
        does in the register, so it is judged as that value."""
        v = sheet.value(r, col)
        if not self.conv.get("resolve_sheet_dittos", True) or not is_ditto(as_text(v)):
            return v
        for above in range(r - 1, max(sheet.header_row, r - 30), -1):
            u = sheet.value(above, col)
            if not is_blank(u) and not is_ditto(as_text(u)):
                return u
        return v

    def sheet_date_text(self, sheet, r, field):
        m = self.colmap[field]
        return as_text(self.align_value(sheet, r, field)) if m["kind"] == "date_parts" else ""

    # --- selection -------------------------------------------------------------------

    def side_fields(self, side):
        """Every mapped field printed on this half (all are read in pass 1, to
        locate rows with as much evidence as possible)."""
        return [f for f in FIELDS if half_of(f) == side and f in self.colmap]

    def checked_fields(self, side=None):
        return [f for f in self.fields if side is None or half_of(f) == side]

    def strip_fields(self, side):
        """Fields read at full resolution: the selected ones, names included
        even when --skip-names is on (same readings, same cache)."""
        return [f for f in self.read_fields if half_of(f) == side]

    def select_pairs(self, pairs):
        a = self.args
        sel = pairs
        if a.images:
            pats = [p.strip() for chunk in a.images for p in chunk.split(",") if p.strip()]
            sel = [p for p in sel if any(h and fnmatch.fnmatch(h.name, pat) for h in p for pat in pats)]
            if not sel:
                raise SystemExit(f"no scan matches {', '.join(pats)}")
        if a.range:
            lo, hi = parse_range(a.range)
            sel = [p for p in sel if any(h and h.number is not None and lo <= h.number <= hi for h in p)]
        if a.limit:
            sel = sel[:a.limit]
        return sel

    # --- pass 1 / pass 2 ------------------------------------------------------------------

    def _p1_key(self, half):
        return key_for("page", vision.PROMPT_VERSION, self.model, self.effort, half.sha,
                       self.side_fields(half.side), self.cfg["read_long_edge"])

    def _call(self, kind, half, prompt, schema, model, effort):
        if self.stopped:
            raise StopReading(self.stopped)
        self.calls += 1
        res = vision.call(prompt, schema, half.path.parent, [self.store.root], model, effort,
                          self.cfg["cli_timeout_seconds"])
        self.store.log_call({"pass": kind, "image": half.name, "model": model, "effort": effort,
                             "outcome": res["kind"], "cost_usd_equivalent": res.get("cost_usd"),
                             "message": res.get("message", "")[:300]})
        if res["kind"] == "error" and LIMIT_RE.search(res.get("message", "")):
            res = {**res, "kind": "rate_limit"}  # e.g. "You've hit your session limit · resets 8pm"
        if res["kind"] == "rate_limit":
            self.stopped = f"subscription usage limit reached: {res['message']}"
            raise StopReading(self.stopped)
        if res["kind"] == "signed_out" or (res["kind"] == "error" and AUTH_RE.search(res.get("message", ""))):
            self.auth_problem = res["message"].split(" | ")[0][:300]
            self.stopped = f"Claude CLI login problem: {self.auth_problem}"
            self.out(f"LOGIN PROBLEM: {self.auth_problem}")
            self.out("  Sign in again (web page: Login tab; terminal: claude auth login), then re-run.")
            raise StopReading(self.stopped)
        return res

    def _failed(self, half, what, message):
        self.failed[half.name] = f"{what}: {message}"
        self.out(f"  ! {half.name}: {what} failed: {message[:300]}")
        self.consecutive_errors += 1
        if self.consecutive_errors >= self.cfg["max_consecutive_errors"]:
            self.stopped = f"{self.consecutive_errors} failures in a row (last: {message[:200]})"
            raise StopReading(self.stopped)

    def _save_bad_reply(self, half, targets, res, problem):
        """Keep a rejected or partly rejected reply so its shape can be inspected."""
        d = self.store.root / "bad_replies"
        d.mkdir(parents=True, exist_ok=True)
        path = d / f"{now_iso().replace(':', '')}_{half.name}.json"
        atomic_write_text(path, json.dumps({
            "time": now_iso(), "image": half.name, "problem": problem,
            "targets": [{"id": t["id"], "field": t["field"], "candidates": t["candidates"]} for t in targets],
            "reply": res.get("structured")}, indent=2, ensure_ascii=False, default=str))
        return path

    def get_pass1(self, half, allow_cli):
        key = self._p1_key(half)
        hit = self.store.get("page", key)
        if hit is not None:
            return hit["reading"]
        if not allow_cli:
            return None
        fields = self.side_fields(half.side)
        img = scans.prepare_page(half, self.store.root, self.cfg["read_long_edge"])
        res = self._call("page", half, vision.page_prompt(half.side, fields, img), vision.page_schema(fields),
                         self.model, self.effort)
        if res["kind"] != "ok":
            self._failed(half, "page reading", res.get("message", ""))
            return None
        try:
            reading = vision.parse_page(res["structured"], fields)
        except vision.BadReply as exc:
            self._failed(half, "page reading", f"unusable reply: {exc}")
            return None
        self.store.put("page", key, {"image": half.name, "sha256": half.sha, "model": self.model,
                                     "effort": self.effort, "time": now_iso(), "reading": reading})
        self.consecutive_errors = 0
        return reading

    def plan_strips(self, half, p1):
        """Full-resolution strips: bands of strip_rows person-rows x groups of
        adjacent columns, positioned from pass 1's row/column geometry."""
        fields = self.strip_fields(half.side)
        rows = p1["rows"]
        n = len(rows)
        tops = [r["y_top"] for r in rows]
        bots = [r["y_bottom"] for r in rows]
        valid = [i for i in range(n) if tops[i] is not None and bots[i] is not None and tops[i] < bots[i]]
        monotonic = all(tops[valid[i]] <= tops[valid[i + 1]] + 0.01 for i in range(len(valid) - 1))
        if len(valid) >= max(2, n // 2) and monotonic:
            t0, t1 = tops[valid[0]], bots[valid[-1]]
            h = (t1 - t0) / max(1, (valid[-1] - valid[0] + 1))
            top = [tops[i] if i in valid else t0 + (i - valid[0]) * h for i in range(n)]
            bot = [bots[i] if i in valid else top[i] + h for i in range(n)]
        else:  # no usable geometry: spread the rows evenly over most of the page
            t0, t1 = 0.12, 0.97
            h = (t1 - t0) / n
            top = [t0 + i * h for i in range(n)]
            bot = [t + h for t in top]
        cols = p1.get("columns", {})
        located = sorted((f for f in fields if f in cols), key=lambda f: cols[f][0])
        groups, cur = [], []
        for f in located:
            if cur and cols[f][1] - cols[cur[0]][0] > self.cfg["strip_max_width"]:
                groups.append(cur)
                cur = []
            cur.append(f)
        if cur:
            groups.append(cur)
        unlocated = [f for f in fields if f not in cols]
        if unlocated:
            groups.append(unlocated)
        strips = []
        step = self.cfg["strip_rows"]
        for b, lo in enumerate(range(0, n, step)):
            hi = min(n, lo + step) - 1
            y0 = top[lo] - 0.35 * (bot[lo] - top[lo])
            y1 = bot[hi] + 0.35 * (bot[hi] - top[hi])
            for g, grp in enumerate(groups):
                if all(f in cols for f in grp):
                    x0 = min(cols[f][0] for f in grp) - 0.02
                    x1 = max(cols[f][1] for f in grp) + 0.02
                else:
                    x0, x1 = 0.0, 1.0
                strips.append({"id": f"b{b}g{g}", "lo": lo, "hi": hi, "fields": grp,
                               "box": [round(x0, 4), round(max(0.0, y0), 4), round(x1, 4), round(min(1.0, y1), 4)]})
        return strips, top, bot

    def get_pass2(self, half, p1, allow_cli):
        if not self.checked_fields(half.side) or not self.strip_fields(half.side):
            return [], {}
        strips, _top, _bot = self.plan_strips(half, p1)
        result = {}
        for i in range(0, len(strips), 10):
            chunk = strips[i:i + 10]
            key = key_for("strips", vision.PROMPT_VERSION, self.model, self.effort, half.sha,
                          [(s["id"], s["fields"], s["box"]) for s in chunk], self.cfg["read_long_edge"])
            hit = self.store.get("strips", key)
            if hit is not None:
                result.update(hit["strips"])
                continue
            if not allow_cli:
                continue
            for s in chunk:
                s["path"] = scans.crop(half, s["box"], self.store.root, self.cfg["read_long_edge"],
                                       f"strip_r{s['lo'] + 1}-{s['hi'] + 1}_{s['id']}")
            res = self._call("strips", half, vision.strips_prompt(half.side, chunk),
                             vision.strips_schema([s["id"] for s in chunk], half_fields_union(chunk)),
                             self.model, self.effort)
            if res["kind"] != "ok":
                self._failed(half, "full-resolution reading", res.get("message", ""))
                continue
            try:
                parsed = vision.parse_strips(res["structured"], chunk)
            except vision.BadReply as exc:
                self._failed(half, "full-resolution reading", f"unusable reply: {exc}")
                continue
            self.store.put("strips", key, {"image": half.name, "sha256": half.sha, "model": self.model,
                                           "time": now_iso(), "strips": parsed})
            self.consecutive_errors = 0
            result.update(parsed)
        return strips, result

    # --- building a half's reading ----------------------------------------------------

    def build_half(self, half, p1, strips, p2) -> HalfReading:
        hr = HalfReading(half, p1, strips, p2)
        n = hr.n
        for s in strips:
            path = scans.crop_path(half, s["box"], self.store.root, self.cfg["read_long_edge"],
                                   f"strip_r{s['lo'] + 1}-{s['hi'] + 1}_{s['id']}")
            if path.is_file():
                for k in range(s["lo"], s["hi"] + 1):
                    for f in s["fields"]:
                        hr.strip_crop[(k, f)] = str(path)
        p1res = {f: resolve_dittos([row["cells"].get(f) for row in p1["rows"]]) for f in self.side_fields(half.side)}
        p2cells = {f: [None] * n for f in p1res}
        for s in strips:
            rows = p2.get(s["id"])
            if rows is None:
                continue
            strip_vals = [{f: c["value"] for f, c in r.items() if not c.get("ditto") and c["value"]} for r in rows]
            page_vals = [{f: (p1res[f][k] or {}).get("value") for f in s["fields"]} for k in range(n)]
            mapping = align_strip(strip_vals, page_vals, s["lo"], s["hi"], s["fields"], FIELD_KIND, self.conv)
            for k, i in mapping.items():
                for f in s["fields"]:
                    if f in rows[i]:
                        p2cells[f][k] = rows[i][f]
        for f in p1res:
            if self.conv.get("trust_fullres_ditto_marks", True):
                raw1 = [row["cells"].get(f) for row in p1["rows"]]
                adopted = adopt_missed_dittos(raw1, p2cells[f])
                if adopted != raw1:
                    p1res[f] = resolve_dittos(adopted)
            p2res = resolve_dittos(p2cells[f], fallback=lambda k, f=f: p1res[f][k])
            hr.cells[f] = [merge_cells(FIELD_KIND[f], p1res[f][k], p2res[k], self.conv) for k in range(n)]
        return hr

    # --- the whole evaluation (no Claude calls unless allow_cli) ------------------------

    def side_rows(self, sheet):
        if self._side_rows is None or self._side_rows[0] is not sheet:
            rows = {}
            for side in ("left", "right"):
                fs = self.side_fields(side)
                rows[side] = [(r, {f: self.align_value(sheet, r, f) for f in fs}) for r in sheet.rows()]
            self._side_rows = (sheet, rows)
        return self._side_rows[1]

    def half_needs_check(self, sheet, half, p1) -> bool:
        """After pass 1: does this half still have any cell to check? If every
        cell on its rows is blue or blank, the full-resolution pass is skipped."""
        if not (self.cfg.get("skip_blue_cells", True) or self.cfg.get("skip_blank_cells", True)):
            return True
        hr = self.build_half(half, p1, [], {})
        fs = self.side_fields(half.side)
        page_rows = [{f: (hr.cells[f][k] or {}).get("value") for f in fs} for k in range(hr.n)]
        al = align_half(page_rows, self.side_rows(sheet)[half.side], fs, WEIGHTS, FIELD_KIND, self.conv)
        if not al["block"]:
            return True
        rows = {p["row"] for p in al["pairs"].values()} | set(al["extra_rows"])
        for r in rows:
            for f in self.checked_fields(half.side):
                for col, _part in self.cell_targets(sheet, r, f):
                    if not self.skip_reason(sheet, r, col):
                        return True
        return False

    def evaluate(self, sheet, readings: dict, allow_cli: bool):
        side_rows = self.side_rows(sheet)
        self.skipped = Counter()
        findings = []
        for hr in readings.values():
            fs = self.side_fields(hr.side)
            page_rows = [{f: (hr.cells[f][k] or {}).get("value") for f in fs} for k in range(hr.n)]
            hr.align = align_half(page_rows, side_rows[hr.side], fs, WEIGHTS, FIELD_KIND, self.conv)
            for a in hr.align["anomalies"]:
                findings.append({"image": hr.half.name, **a})

        # Pairing: hypothesis by filename, confirmed by page numbers or by rows.
        pages, pairing_of = [], {}
        for left, right in self.pairs:
            L = readings.get(hkey(left)) if left else None
            R = readings.get(hkey(right)) if right else None
            if not (L or R):
                continue
            status = self.pairing_status(L, R)
            if L and R:
                pairing_of[hkey(left)] = pairing_of[hkey(right)] = (status, L, R)
                if status.startswith("contradicted"):
                    findings.append({"image": f"{left.name} + {right.name}", "type": "pairing",
                                     "detail": status})
            pages.append({
                "left": left.name if left else "", "right": right.name if right else "",
                "page_numbers": " / ".join(
                    (x.p1["page_number"]["value"] or "?") if x else "-" for x in (L, R)),
                "pairing": status,
                "rows": " / ".join(str(x.n) if x else "-" for x in (L, R)),
                "block": "; ".join(f"{x.align['block'][0]}-{x.align['block'][1]}" for x in (L, R)
                                   if x and x.align and x.align["block"]) or "not located",
                "n_findings": sum(1 for f in findings if f["image"] in {left and left.name, right and right.name}),
            })

        # Which page row each sheet row holds, per half.
        assign, conflicts = {}, set()
        for hr in readings.values():
            for k, info in hr.align["pairs"].items():
                slot = assign.setdefault(info["row"], {})
                if hr.side in slot:
                    conflicts.add((info["row"], hr.side))
                    findings.append({"image": hr.half.name, "type": "claimed_twice", "row": info["row"],
                                     "detail": f"sheet row {info['row']} also matches {slot[hr.side][0].half.name}"})
                else:
                    slot[hr.side] = (hr, k, info)
        self.propagate_identity(assign, pairing_of)

        cells, targets = [], []
        for r in sorted(assign):
            slot = assign[r]
            for side, (hr, k, info) in slot.items():
                fields = self.checked_fields(side)
                if not fields:
                    continue
                strong = info["strong"] and (r, side) not in conflicts
                judge, notes = hr, list(info["notes"])
                judge_k = k
                swap_row = info.get("swapped_with")
                other = "right" if side == "left" else "left"
                pairing = pairing_of.get(hkey(hr.half), ("single half", None, None))[0]
                if other in slot:
                    ohr, ok_, oinfo = slot[other]
                    partners = pairing_of.get(hkey(hr.half), (None, None, None))
                    is_partner = partners[1] is not None and ohr in (partners[1], partners[2])
                    if not is_partner:
                        strong = False
                        notes.append(f"its other half matches {ohr.half.name}, not this page's partner")
                    elif info.get("swapped_with") or oinfo.get("swapped_with"):
                        # Only one half of two rows was exchanged: each half is
                        # judged against the person it holds, and the swapped
                        # half goes orange.
                        pass
                    elif not pairing.startswith("contradicted") and ok_ != k:
                        left_hr, left_k, left_info = (hr, k, info) if side == "left" else (ohr, ok_, oinfo)
                        notes.append(f"halves_shifted: the left half of this row is page row {left_k + 1}, "
                                     f"the right half page row {(ok_ if side == 'left' else k) + 1}")
                        findings.append({"image": hr.half.name, "type": "halves_shifted", "row": r,
                                         "detail": f"sheet row {r}: name side matches page row {left_k + 1}, "
                                                   f"offence side matches page row {(k if side == 'right' else ok_) + 1}"})
                        if side == "right":
                            judge_k = left_k  # identity of the row = the person named on it
                            strong = strong and left_info["strong"] and left_k < hr.n
                for f in fields:
                    for col, part in self.cell_targets(sheet, r, f):
                        cell = self.new_cell(sheet, r, col, f, part, judge, judge_k, notes, pairing)
                        if cell is None:
                            continue
                        cell["_swap"] = swap_row
                        reading = judge.cells[f][judge_k] if judge_k < judge.n else None
                        cmp_value = self.sheet_cmp_value(sheet, r, col)
                        if is_ditto(as_text(sheet.value(r, col))) and not is_ditto(as_text(cmp_value)):
                            cell["notes"] = "; ".join(x for x in (cell["notes"], f"the sheet's ditto mark repeats "
                                                      f"{as_text(cmp_value)!r} from the row above") if x)
                        cell["_cmp"] = cmp_value
                        d = draft(FIELD_KIND[f], cmp_value, part, reading, strong, self.cfg)
                        cell["_draft"], cell["_reading"] = d, reading
                        cells.append(cell)
                        if d.get("needs_adj"):
                            targets.append(cell)
        # Rows inside a page's block that match nobody on it.
        for hr in readings.values():
            for r in hr.align["extra_rows"]:
                if hr.side in assign.get(r, {}):
                    continue
                for f in self.checked_fields(hr.side):
                    for col, part in self.cell_targets(sheet, r, f):
                        cell = self.new_cell(sheet, r, col, f, part, hr, None, ["row matches no person on the page"], "")
                        if cell is None:
                            continue
                        cell["_draft"] = {"color": "yellow", "reason": "alignment_uncertain", "suggest": "",
                                          "explain": "this row sits among the page's rows but matches no person on it"}
                        cell["_reading"] = None
                        cell["_swap"] = None
                        cells.append(cell)

        adjudications = self.adjudicate(sheet, targets, allow_cli)
        for cell in cells:
            d = cell.pop("_draft")
            reading = cell.pop("_reading")
            adj = adjudications.get(id(cell))
            final = finalize(d, FIELD_KIND[cell["field"]], cell.get("_cmp", sheet.value(cell["sheet_row"], cell["col"])),
                             cell["_part"], reading, adj[0] if adj else None, adj[1] if adj else None, self.cfg) \
                if d["color"] is None else d
            if final["color"] == "blue" and cell["_pairing"].startswith(("contradicted", "unconfirmed")):
                final = {**final, "color": "yellow", "reason": "pairing_unconfirmed",
                         "explain": f"matches, but the page pairing is {cell['_pairing']}"}
            swap = cell.pop("_swap")
            if swap and final["color"] == "blue":
                # Right value, wrong row: it is confirmed for this person, who
                # belongs on the other row of the swapped pair.
                final = {**final, "color": "orange", "reason": "rows_swapped",
                         "explain": f"right for page row {cell['page_row']}, but that person belongs on sheet row "
                                    f"{swap}: rows {cell['sheet_row']} and {swap} are swapped"}
            cell.update({
                "color": final["color"], "reason": final["reason"], "explanation": final.get("explain", ""),
                "suggested_correction": final.get("suggest", "") if final["color"] != "blue" else "",
                "adjudication": adj[2] if adj else "",
            })
            if reading:
                cell.update({
                    "register_reading": reading["value"] + (f"  [written: {reading['raw']}]" if reading.get("ditto") else ""),
                    "legibility": reading["legibility"],
                    "pass1_page_reading": _fmt_cell(reading.get("p1")),
                    "pass2_fullres_reading": _fmt_cell(reading.get("p2")),
                })
        return cells, findings, pages

    def propagate_identity(self, assign, pairing_of):
        """A row located by only one half. With a confirmed partner half:
        - partner's same person not in the sheet elsewhere: check the other
          half's cells of this row against that person too (catches values
          missing from one side);
        - this is the LEFT (named) half and the partner's person sits on
          another row: the row is still that named person, so its right-hand
          cells are checked against them (shifted right-hand columns);
        - this is the RIGHT half and its person's name is on another row: the
          row's identity is uncertain."""
        loc = {}
        for r, slot in assign.items():
            for side, (hr, k, _i) in slot.items():
                loc[(hkey(hr.half), k)] = r
        for r, slot in assign.items():
            if len(slot) != 1:
                continue
            side, (hr, k, info) = next(iter(slot.items()))
            status, L, R = pairing_of.get(hkey(hr.half), ("", None, None))
            if L is None or status.startswith(("contradicted", "unconfirmed")):
                continue
            partner = R if hr is L else L
            if k >= partner.n:
                continue
            other_r = loc.get((hkey(partner.half), k))
            if other_r is None or side == "left":
                note = "located through its other half" if other_r is None else \
                    f"this person's right-hand columns are on sheet row {other_r}"
                slot[partner.side] = (partner, k, {**info, "notes": info["notes"] + [note]})
            elif other_r != r:
                slot[side] = (hr, k, {**info, "strong": False,
                                      "notes": info["notes"] + [f"this person's name is on sheet row {other_r}"]})

    def pairing_status(self, L, R):
        if not (L and R):
            return "single half" if (L or R) else "not read"
        a, b = L.p1["page_number"], R.p1["page_number"]
        da, db = re.sub(r"\D", "", a["value"]), re.sub(r"\D", "", b["value"])
        if a["legibility"] == "clear" and b["legibility"] == "clear" and da and db:
            if da == db:
                return f"confirmed (page {da} on both halves)"
            return f"contradicted (left reads page {da}, right reads page {db})"
        both = [k for k in L.align["pairs"] if k in R.align["pairs"]]
        agree = sum(1 for k in both if L.align["pairs"][k]["row"] == R.align["pairs"][k]["row"])
        if L.n == R.n and len(both) >= 3 and agree >= 0.8 * len(both):
            return f"confirmed (both halves land on the same {agree} sheet rows)"
        return f"unconfirmed (page numbers unreadable; {agree} of {len(both)} rows agree)"

    def skip_reason(self, sheet, r, col):
        """Why this cell is left alone, or None. Blue (already confirmed, by an
        earlier run or a person) and blank cells are skipped by default."""
        if self.cfg.get("skip_blank_cells", True) and is_blank(sheet.value(r, col)) \
                and not sheet.is_formula(r, col):
            return "blank"
        if self.cfg.get("skip_blue_cells", True) and \
                is_blue(sheet.fill_rgb(r, col), tuple(self.cfg.get("blue_hue_range", (190, 250)))):
            return "blue"
        return None

    def new_cell(self, sheet, r, col, field, part, hr, k, notes, pairing):
        why = self.skip_reason(sheet, r, col)
        if why:
            self.skipped[why] += 1
            return None
        if sheet.is_formula(r, col) and sheet.value(r, col) is None:
            self.not_checked.add(f"{get_column_letter(col)}{r}: formula without a saved result")
            return None
        header = sheet_header(sheet, col)
        cf = [s for s, has_fill in sheet.cf_for(r, col) if has_fill]
        return {
            "sheet_row": r, "col": col, "cell": f"{get_column_letter(col)}{r}", "header": header, "field": field,
            "part": PART_NAMES[part] if part is not None else "", "_part": part, "_pairing": pairing,
            "sheet_value": as_text(sheet.value(r, col)), "_raw_repr": repr(sheet.raw(r, col)),
            "image": hr.half.name, "printed_page": hr.p1["page_number"]["value"],
            "page_row": (k + 1) if k is not None else "", "_hr": hr, "_k": k,
            "original_fill": sheet.fill(r, col), "conditional_formatting": "; ".join(cf),
            "notes": "; ".join(notes), "register_reading": "", "legibility": "", "pass1_page_reading": "",
            "pass2_fullres_reading": "",
            "crop": hr.strip_crop.get((k, field), "") if k is not None else "",
        }

    # --- pass 3 ---------------------------------------------------------------------------

    def adjudicate(self, sheet, targets: list, allow_cli: bool) -> dict:
        """{id(cell): (adj_result, sheet_label, summary_text)} for targets
        that have (cached or new) adjudications."""
        out = {}
        if self.args.no_adjudicate:
            return out
        by_half = {}
        for cell in targets:
            by_half.setdefault(cell["_hr"].half.name, []).append(cell)
        for name, cells in by_half.items():
            hr = cells[0]["_hr"]
            _strips, top, bot = self.plan_strips(hr.half, hr.p1)
            pending = []
            for cell in cells:
                k, f, reading = cell["_k"], cell["field"], cell["_hr"].cells[cell["field"]][cell["_k"]]
                sheet_txt = self.sheet_date_text(sheet, cell["sheet_row"], f) if cell["_part"] is not None \
                    else as_text(cell.get("_cmp", cell["sheet_value"]))
                texts = [sheet_txt, reading["value"]] + reading.get("alternatives", []) + \
                        [c["value"] for c in (reading.get("p1"), reading.get("p2")) if c]
                first = k
                if reading.get("ditto"):  # show the row the ditto mark repeats
                    while first > 0 and k - first < 7 and (hr.cells[f][first] or {}).get("ditto"):
                        first -= 1
                lo, hi = max(0, min(first, k - 1)), min(hr.n - 1, k + 1)
                cols = hr.p1.get("columns", {})
                if f in cols:
                    cx0, cx1 = cols[f]
                    pad = max(0.03, (0.22 - (cx1 - cx0)) / 2)
                    x0, x1 = cx0 - pad, cx1 + pad
                else:
                    x0, x1 = 0.0, 1.0
                box = [round(x0, 4), round(top[lo] - 0.25 * (bot[lo] - top[lo]), 4), round(x1, 4),
                       round(bot[hi] + 0.25 * (bot[hi] - top[hi]), 4)]
                tkey = key_for("adj", vision.PROMPT_VERSION, self.adj_model, self.adj_effort, hr.half.sha, k, f,
                               box, sorted(set(texts)), sheet_txt)
                cands = vision.shuffled_candidates(tkey, texts)
                sheet_label = next(c["label"] for c in cands if c["text"] == sheet_txt)
                cell["_adj"] = {"key": tkey, "box": box, "mark": (top[k], bot[k]), "cands": cands,
                                "sheet_label": sheet_label, "k": k, "field": f}
                hit = self.store.get("adj", tkey)
                if hit is not None:
                    out[id(cell)] = self._adj_entry(hit["result"], cands, sheet_label)
                    cell["crop"] = hit.get("crop", "")
                else:
                    pending.append(cell)
            if not pending or not allow_cli or self.stopped:
                continue
            batch = self.cfg["adjudicate_batch"]
            for i in range(0, len(pending), batch):
                chunk = pending[i:i + batch]
                tlist = []
                for j, cell in enumerate(chunk):
                    a = cell["_adj"]
                    path = scans.crop(hr.half, a["box"], self.store.root, self.cfg["read_long_edge"],
                                      f"adj_r{a['k'] + 1}_{a['field']}", mark=a["mark"])
                    cell["crop"] = str(path)
                    anchor = hr.p1["rows"][a["k"]].get("anchor", "")
                    ctx = f"It is person-row {a['k'] + 1} of {hr.n} on the page" + \
                          (f"; {vision.ANCHOR[hr.side]} reads about \"{anchor}\"." if anchor else ".")
                    tlist.append({"id": f"t{j + 1}", "path": path, "field": a["field"], "candidates": a["cands"],
                                  "context": ctx})
                try:
                    res = self._call("adjudicate", hr.half, vision.adjudicate_prompt(hr.side, tlist),
                                     vision.adjudicate_schema([t["id"] for t in tlist],
                                                             sorted({c["label"] for t in tlist for c in t["candidates"]})),
                                     self.adj_model, self.adj_effort)
                except StopReading:
                    break
                if res["kind"] != "ok":
                    try:
                        self._failed(hr.half, "adjudication", res.get("message", ""))
                    except StopReading:
                        break
                    continue
                try:
                    parsed, problems = vision.parse_adjudication(res["structured"], tlist)
                except vision.BadReply as exc:
                    self._save_bad_reply(hr.half, tlist, res, str(exc))
                    try:
                        self._failed(hr.half, "adjudication", f"unusable reply: {exc}")
                    except StopReading:
                        break
                    continue
                self.consecutive_errors = 0
                if problems:   # the rest of the batch is kept; these cells stay unadjudicated (yellow)
                    saved = self._save_bad_reply(hr.half, tlist, res, "; ".join(problems))
                    self.out(f"  ! {hr.half.name}: adjudication kept {len(parsed)} of {len(tlist)} cells; "
                             f"{'; '.join(problems)[:300]} (reply saved to {saved.name})")
                for j, cell in enumerate(chunk):
                    result = parsed.get(f"t{j + 1}")
                    if result is None:
                        continue
                    a = cell["_adj"]
                    self.store.put("adj", a["key"], {"image": hr.half.name, "row": a["k"] + 1, "field": a["field"],
                                                     "model": self.adj_model, "time": now_iso(),
                                                     "candidates": a["cands"], "crop": cell["crop"],
                                                     "result": result})
                    out[id(cell)] = self._adj_entry(result, a["cands"], a["sheet_label"])
        return out

    @staticmethod
    def _adj_entry(result, cands, sheet_label):
        texts = {c["label"]: c["text"] for c in cands}
        result = {**result, "_texts": texts}
        summary = f"read {result['transcription']!r} ({result['legibility']}); " + "; ".join(
            f"{'sheet ' if lbl == sheet_label else ''}{texts[lbl]!r}: {v['verdict']} ({v['evidence']})"
            for lbl, v in result["verdicts"].items())
        return result, sheet_label, summary

    # --- the run ----------------------------------------------------------------------------

    def run(self) -> int:
        a, cfg = self.args, self.cfg
        self.not_checked = set()
        self.consecutive_errors = 0
        sheet = self.open_sheet()
        self.colmap = resolve_columns(sheet.headers, cfg["columns"])
        wanted = [f.strip() for chunk in (a.fields or []) for f in chunk.split(",") if f.strip()] or list(FIELDS)
        bad = [f for f in wanted if f not in FIELDS]
        if bad:
            raise SystemExit(f"unknown field(s) {bad}; fields are: {', '.join(FIELDS)}")
        # read_fields drive the full-resolution strips; fields are the ones
        # checked and colored. --skip-names leaves names out of the second
        # only, so the readings (and their cache keys) don't change and names
        # still help to find the rows.
        self.read_fields = [f for f in wanted if f in self.colmap]
        self.fields = [f for f in self.read_fields if not (getattr(a, "skip_names", False) and f == "name")]
        unmapped = [f for f in wanted if f not in self.colmap]
        self.out(f"Spreadsheet: {sheet.path if hasattr(sheet, 'path') else cfg['spreadsheet']} "
                 f"(sheet '{sheet.sheet_name}', rows {cfg['header_row'] + 1}-{sheet.last_row})")
        for f in self.fields:
            m = self.colmap[f]
            self.out(f"  {FIELD_LABEL[f]:<19} <- " + (m["header"] if m["kind"] == "single"
                                                       else " + ".join(m["headers"]) + " (date in three columns)"))
        if unmapped:
            self.out(f"  not in the sheet (not checked): {', '.join(FIELD_LABEL[f] for f in unmapped)}")
        if getattr(a, "skip_names", False) and "name" in self.colmap:
            self.out("  Names are not checked this run (--skip-names): the Name column keeps its colors")
        if not self.fields:
            raise SystemExit("nothing to check: none of the selected fields has a column in the sheet")

        lefts, rights = scans.discover_both(cfg)
        if cfg.get("halves_by_number"):
            self.out(f"Scans: even numbers are left pages, odd numbers right pages "
                     f"({len(lefts)} left, {len(rights)} right)")
        stray = scans.stray_scans(cfg)
        if stray:
            self.out(f"Note: {stray}")
        misplaced = "" if cfg.get("halves_by_number") else \
            scans.misplaced_left_halves(lefts, rights, cfg["left_images_folder"])
        if misplaced:
            if not a.dry_run:
                self.out(f"STOPPED: {misplaced}")
                return 2
            self.out(f"Note: {misplaced}")
        self.pairs = scans.hypothesis_pairs(lefts, rights)
        selected = self.select_pairs(self.pairs)
        need = {s for s in ("left", "right") if self.checked_fields(s)}
        halves = [h for p in selected for h in p if h and h.side in need]
        for p in selected:
            for side, h in zip(("left", "right"), p):
                if h is None and side in need:
                    other = p[0] or p[1]
                    self.not_checked.add(f"{other.name}: no {side}-half scan, so "
                                         f"{', '.join(FIELD_LABEL[f] for f in self.checked_fields(side))} "
                                         f"can't be checked for that page")
        self.out(f"Scans: {len(selected)} page(s) selected, {len(halves)} half-image(s) to use")

        # Plan (and, for a dry run, stop before any Claude call or write).
        todo = [h for h in halves if not self.store.has("page", self._p1_key(h))]
        self.out(f"Page readings: {len(halves) - len(todo)} cached, {len(todo)} to read"
                 f" (model {self.model}, effort {self.effort})")
        reading_allowed = not (a.dry_run or a.no_read)
        if a.dry_run:
            self.out("DRY RUN: no Claude calls and no files will be written. Results below use cached readings only.")

        if reading_allowed:
            try:
                for i, h in enumerate(halves, 1):
                    self.out(f"[{i}/{len(halves)}] {h.name}: page reading")
                    self.get_pass1(h, True)
                for i, h in enumerate(halves, 1):
                    p1 = self.get_pass1(h, False)
                    if p1 is None:
                        continue
                    if not self.half_needs_check(sheet, h, p1):
                        self.out(f"[{i}/{len(halves)}] {h.name}: every cell on its rows is already blue or blank; "
                                 f"full-resolution reading skipped")
                        continue
                    self.out(f"[{i}/{len(halves)}] {h.name}: full-resolution reading")
                    self.get_pass2(h, p1, True)
            except StopReading as exc:
                self.out(f"STOPPED reading: {exc}")
            except KeyboardInterrupt:
                self.out("\nInterrupted. Every reading finished so far is saved; run the same command to resume.")
                raise

        readings = {}
        for h in halves:
            p1 = self.get_pass1(h, False)
            if p1 is None:
                self.not_checked.add(f"{h.name}: not read yet" + (f" ({self.failed[h.name]})" if h.name in self.failed else ""))
                continue
            strips, p2 = self.get_pass2(h, p1, False)
            missing = [s["id"] for s in strips if s["id"] not in p2]
            if missing:
                self.not_checked.add(f"{h.name}: {len(missing)} of {len(strips)} full-resolution strips not read yet "
                                     f"(cells there can't be BLUE)")
            readings[hkey(h)] = self.build_half(h, p1, strips, p2)

        cells, findings, pages = self.evaluate(sheet, readings, allow_cli=reading_allowed)
        for hr in readings.values():
            if not hr.align["block"]:
                self.not_checked.add(f"{hr.half.name}: its rows were not found in the sheet")
        output = None
        self.paths = self.output_paths(sheet)
        if not a.dry_run:
            cells, sheet, output = self.write_output(sheet, cells, readings)
        self.finish(sheet, cells, findings, pages, output, unmapped)
        if self.stopped:
            self.out(f"Run stopped early ({self.stopped}). Re-run the same command later to continue; "
                     f"finished readings are reused.")
            return 2
        return 0

    def output_paths(self, sheet):
        a = self.args
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        outdir = Path(self.cfg["output_dir"])
        if sheet.kind == "xlsx":
            # a copy of a copy is named after the original, not "x.checked-1.checked-2"
            stem = re.sub(r"(\.checked-\d{8}-\d{6})+$", "", sheet.path.stem)
            if a.in_place:
                out = sheet.path
            elif a.out:
                out = Path(a.out)
            else:
                out = outdir / f"{stem}.checked-{stamp}{sheet.path.suffix}"
            base = (outdir / f"{stem}.checked-{stamp}") if a.in_place else out.with_suffix("")
        else:
            out = None
            safe = re.sub(r"[^\w.-]+", "_", sheet.title)
            base = outdir / f"{safe}.checked-{stamp}"
        return out, base

    def write_output(self, sheet, cells, readings):
        """Re-check, then color. The copy is made from exactly the bytes the
        decisions were made on; if the file changed meanwhile, everything is
        decided again from the new version (cached readings only, no new
        Claude calls) before anything is colored."""
        if self.before_write:
            self.before_write()
        if sheet.kind != "xlsx":
            return self._write_google(sheet, cells, readings)
        lock = excel_lock_file(sheet.path)
        if lock.exists():
            if self.args.in_place:
                raise SystemExit(f"{sheet.path.name} is open in Excel ({lock.name} exists). Close it before --in-place.")
            self.out(f"Note: {sheet.path.name} looks open in Excel. Unsaved edits made there are not seen; "
                     f"save in Excel and re-run if you have any.")
        for attempt in range(3):
            current = sheet.path.read_bytes()
            if sha256_bytes(current) == sheet.fingerprint:
                break
            self.out("The spreadsheet changed on disk since it was read; deciding again from the new version "
                     "(no new Claude calls).")
            sheet = self.open_sheet(data=current)
            self.colmap = resolve_columns(sheet.headers, self.cfg["columns"])
            for hr in readings.values():
                hr.align = None
            cells, _f, _p = self.evaluate(sheet, readings, allow_cli=False)
            self.rechecked = True
        else:
            raise SystemExit("The spreadsheet keeps changing on disk; nothing was colored. Try again when it is idle.")
        # Explicit per-cell re-check against the bytes being written.
        keep = []
        for c in cells:
            now = repr(sheet.raw(c["sheet_row"], c["col"]))
            if now != c["_raw_repr"]:
                self.not_checked.add(f"{c['cell']}: changed during the run; not colored")
                continue
            keep.append(c)
        cells = keep
        out, _base = self.paths
        pal = self.cfg["palette"]
        targets = {(c["sheet_row"], c["col"]): pal[c["color"]].upper() for c in cells}
        tmp_out = out.with_name(f".{out.stem}.checker-tmp{out.suffix}") if self.args.in_place else out
        info = write_colored_copy(sheet.data, sheet.sheet_index, targets, tmp_out)
        problems = verify_copy(sheet.data, tmp_out, sheet.sheet_index, targets, info["inserted"])
        if problems:
            tmp_out.unlink(missing_ok=True)
            raise SystemExit("Verification of the colored copy FAILED; it was deleted. Problems:\n  " +
                             "\n  ".join(problems[:20]))
        if self.args.in_place:
            if sha256_bytes(sheet.path.read_bytes()) != sheet.fingerprint:
                tmp_out.unlink(missing_ok=True)
                raise SystemExit("The spreadsheet changed while the copy was being made; it was not replaced.")
            backup_dir = Path(self.cfg["backup_dir"])
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup = backup_dir / f"{sheet.path.stem}_before_checker_{dt.datetime.now():%Y%m%d_%H%M%S}{sheet.path.suffix}"
            shutil.copy2(sheet.path, backup)
            os.replace(tmp_out, sheet.path)
            self.out(f"Backed up the original to {backup}")
        self.out(f"Colored {len(targets)} cells; verified that no value, formula or other formatting changed.")
        return cells, sheet, out

    def _write_google(self, sheet, cells, readings):
        pal = self.cfg["palette"]
        expected = {(c["sheet_row"], c["col"]): c["_raw_repr"] for c in cells}
        colors = {(c["sheet_row"], c["col"]): pal[c["color"]].upper() for c in cells}
        result = sheet.apply_colors(colors, expected, in_place=self.args.in_place,
                                    copy_name=f"{sheet.title} (Checker {dt.datetime.now():%Y-%m-%d %H:%M})")
        for ref in result["skipped"]:
            self.not_checked.add(f"{ref}: changed during the run; not colored")
        cells = [c for c in cells if c["cell"] not in set(result["skipped"])]
        self.out(f"Colored {len(cells)} cells in {result['url']}; verified that no value or formula changed.")
        return cells, sheet, result["url"]

    def finish(self, sheet, cells, findings, pages, output, unmapped):
        for c in cells:
            for k in [k for k in c if k.startswith("_")]:
                del c[k]
        counts = {col: sum(1 for c in cells if c["color"] == col) for col in ("blue", "yellow", "red", "orange")}
        self.out(f"Result: {len(cells)} cells checked -- {counts['blue']} blue, {counts['yellow']} yellow, "
                 f"{counts['red']} red, {counts['orange']} orange (rows swapped); "
                 f"{len(findings)} alignment finding(s).")
        if self.skipped:
            self.out(f"Skipped (left as they are): {self.skipped.get('blue', 0)} already-blue cells, "
                     f"{self.skipped.get('blank', 0)} blank cells.")
        for f in findings[:15]:
            self.out(f"  - {f['image']}: {f['detail']}")
        if len(findings) > 15:
            self.out(f"  ... {len(findings) - 15} more in the report")
        if self.args.dry_run:
            return
        _out, base = self.paths
        base.parent.mkdir(parents=True, exist_ok=True)
        pal = self.cfg["palette"]
        used = sheet.colors_in_use() if hasattr(sheet, "colors_in_use") else set()
        palette_warnings = [f"the source already contained the Checker's {name} ({pal[name]}) before this run "
                            f"(an earlier Checker copy?)" for name in pal if pal[name].upper() in used]
        conv = self.cfg["conventions"]
        summary = {
            "source_name": getattr(sheet, "path", Path(str(self.cfg["spreadsheet"]))).name
            if sheet.kind == "xlsx" else sheet.title,
            "source": str(self.cfg["spreadsheet"]), "sheet": sheet.sheet_name, "fingerprint": sheet.fingerprint,
            "time": now_iso(), "model": self.model, "effort": self.effort, "adj_model": self.adj_model,
            "output": str(output) if output else None,
            "fields": [FIELD_LABEL[f] for f in self.fields],
            "unmapped": [FIELD_LABEL[f] for f in unmapped],
            "palette": pal, "pages": pages, "findings": findings,
            "not_checked": sorted(self.not_checked) + ([f"Stopped early: {self.stopped}"] if self.stopped else [])
            + (["Names: not checked this run (name checking was turned off); the Name column keeps its colors"]
               if getattr(self.args, "skip_names", False) and "name" in self.colmap else []),
            "palette_warnings": palette_warnings,
            "conventions": [
                "Ditto marks are resolved to the value they repeat" + ("" if conv["resolve_ditto"] else " (off)"),
                "Repeat-offence counters such as (2nd) are ignored in Offence"
                + ("" if conv["strip_offence_counters"] else " (off)"),
                "Case, spacing and punctuation differences are not errors; \"&\" = \"and\"",
                "Name order (\"Surname, Given\" vs \"Given Surname\") is not an error"
                + ("" if conv["name_order_free"] else " (off)"),
                "Abbreviation expansions are " + ("accepted" if conv["accept_abbreviation_expansion"]
                                                  else "YELLOW, with the register's form suggested"),
                "Ages compare as numbers; dates compare as dates (day, month, year)",
            ],
        }
        summary["skipped"] = dict(self.skipped)
        write_csv(base.with_name(base.name + ".audit.csv"), cells)
        write_markdown(base.with_name(base.name + ".audit.md"), summary, cells)
        # Machine-readable summary for the web page.
        atomic_write_text(base.with_name(base.name + ".audit.json"), json.dumps({
            **summary, "counts": counts, "checked": len(cells), "stopped": self.stopped,
            "auth_problem": self.auth_problem, "csv": str(base.with_name(base.name + ".audit.csv")),
            "markdown": str(base.with_name(base.name + ".audit.md")),
            "options": {"images": self.args.images, "range": self.args.range, "fields": self.args.fields,
                        "no_read": self.args.no_read, "skip_names": getattr(self.args, "skip_names", False)},
        }, indent=1, ensure_ascii=False, default=str))
        self.store.save_state({"time": now_iso(), "source": str(self.cfg["spreadsheet"]),
                               "fingerprint": sheet.fingerprint, "output": str(output) if output else None,
                               "cells": {c["cell"]: {"color": c["color"], "reason": c["reason"],
                                                     "value": c["sheet_value"]} for c in cells}})
        self.out(f"Report: {base.with_name(base.name + '.audit.md')}")
        self.out(f"        {base.with_name(base.name + '.audit.csv')}")
        if output:
            self.out(f"Annotated copy: {output}")


def hkey(half):
    return f"{half.side}/{half.name}"


def half_fields_union(strips):
    return list(dict.fromkeys(f for s in strips for f in s["fields"]))


def sheet_header(sheet, col):
    for h, c in sheet.headers.items():
        if c == col:
            return h
    return get_column_letter(col)


def _fmt_cell(c):
    if not c:
        return ""
    s = repr(c["value"]) + f" ({c['legibility']})"
    if c.get("ditto"):
        s += f" from ditto {c.get('raw', '')!r}"
    if c.get("alternatives"):
        s += f" alt: {', '.join(map(repr, c['alternatives']))}"
    return s
