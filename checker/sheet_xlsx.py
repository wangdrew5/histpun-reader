"""Excel workbooks (.xlsx): reading values, and coloring cells in a copy.

Reading uses openpyxl. Writing does NOT round-trip the workbook through
openpyxl (that can drop charts, images, extensions and other features).
Instead the copy is made by patching the .xlsx package directly:

  xl/styles.xml   new solid fills and new cell formats are APPENDED; each new
                  format is a clone of the cell's existing format with only
                  its fill changed, so font, border, number format,
                  alignment and protection are kept.
  the sheet XML   only the style attribute (s="...") of each target cell's
                  start tag is changed (or a value-less <c r=".." s=".."/> is
                  added for a target cell that has no XML element yet).

Every other file in the package is copied byte for byte, and no cell value
or formula is touched. verify_copy() proves this after writing.
"""
import colorsys
import copy
import hashlib
import io
import re
import zipfile
from pathlib import Path, PurePosixPath

from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import column_index_from_string, get_column_letter

from checker.normalize import is_blank

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


class SheetError(Exception):
    pass


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


# --- reading ----------------------------------------------------------------------

def describe_fill(fill) -> str:
    if fill is None or not fill.fill_type:
        return "none"
    c = fill.fgColor
    if c is None:
        return fill.fill_type
    if c.type == "rgb":
        return f"{fill.fill_type}:{c.rgb}"
    if c.type == "theme":
        return f"{fill.fill_type}:theme{c.theme}{'' if not c.tint else f' tint {c.tint:.2f}'}"
    if c.type == "indexed":
        return f"{fill.fill_type}:indexed{c.indexed}"
    return fill.fill_type


def theme_colors(theme_xml) -> list:
    """Theme colour RGBs in Excel's theme-index order (lt1, dk1, lt2, dk2,
    accent1-6, hlink, folHlink)."""
    if not theme_xml:
        return []
    from lxml import etree
    try:
        root = etree.fromstring(theme_xml if isinstance(theme_xml, bytes) else theme_xml.encode())
    except etree.XMLSyntaxError:
        return []
    scheme = next((el for el in root.iter() if isinstance(el.tag, str) and el.tag.endswith("}clrScheme")), None)
    if scheme is None:
        return []
    by_name = {}
    for el in scheme:
        name = etree.QName(el).localname
        val = None
        for c in el:
            val = c.get("val") if etree.QName(c).localname == "srgbClr" else c.get("lastClr")
        by_name[name] = (val or "000000").upper()
    order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
             "hlink", "folHlink"]
    return [by_name.get(n, "000000") for n in order]


def apply_tint(rgb: str, tint: float) -> str:
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
    return "".join(f"{round(v * 255):02X}" for v in (r, g, b))


def resolve_fill_rgb(fill, theme: list):
    """The solid fill's colour as RRGGBB, or None (no fill / not solid)."""
    if fill is None or fill.fill_type != "solid" or fill.fgColor is None:
        return None
    c = fill.fgColor
    try:
        if c.type == "rgb" and isinstance(c.rgb, str):
            return c.rgb[-6:].upper()
        if c.type == "theme" and c.theme is not None and c.theme < len(theme):
            return apply_tint(theme[c.theme], c.tint or 0.0) if c.tint else theme[c.theme]
        if c.type == "indexed" and c.indexed is not None and c.indexed < len(COLOR_INDEX):
            return COLOR_INDEX[c.indexed][-6:].upper()
    except (TypeError, ValueError):
        return None
    return None


class XlsxSheet:
    """A snapshot of one worksheet, taken from the file's bytes."""

    kind = "xlsx"

    def __init__(self, path, sheet=0, header_row=1, data: bytes = None):
        self.path = Path(path)
        self.data = data if data is not None else self.path.read_bytes()
        self.fingerprint = sha256_bytes(self.data)
        self.header_row = header_row
        try:
            wb_f = load_workbook(io.BytesIO(self.data), data_only=False)
            wb_v = load_workbook(io.BytesIO(self.data), data_only=True)
        except Exception as exc:
            raise SheetError(f"can't open {self.path.name} as an .xlsx workbook: {exc}") from exc
        names = wb_f.sheetnames
        if isinstance(sheet, int):
            if not 0 <= sheet < len(names):
                raise SheetError(f"sheet index {sheet} out of range; sheets are {names}")
            self.sheet_name = names[sheet]
        else:
            if sheet not in names:
                raise SheetError(f"no sheet named {sheet!r}; sheets are {names}")
            self.sheet_name = sheet
        self.sheet_index = names.index(self.sheet_name)
        self.theme = theme_colors(getattr(wb_f, "loaded_theme", None))
        self.ws_f = wb_f[self.sheet_name]
        self.ws_v = wb_v[self.sheet_name]
        self.headers = {}
        for c in range(1, self.ws_f.max_column + 1):
            v = self.ws_f.cell(header_row, c).value
            if isinstance(v, str) and v.strip() and v.strip() not in self.headers:
                self.headers[v.strip()] = c
        last = header_row
        for r in range(self.ws_f.max_row, header_row, -1):
            if any(not is_blank(self.ws_f.cell(r, c).value) for c in self.headers.values()):
                last = r
                break
        self.last_row = last
        self.cf_ranges = []
        for cf in self.ws_f.conditional_formatting:
            has_fill = any(getattr(getattr(rule, "dxf", None), "fill", None) is not None for rule in cf.rules)
            self.cf_ranges.append((str(cf.sqref), has_fill, cf.sqref))

    def rows(self):
        return range(self.header_row + 1, self.last_row + 1)

    def is_formula(self, r, c) -> bool:
        v = self.ws_f.cell(r, c).value
        return isinstance(v, str) and v.startswith("=")

    def value(self, r, c):
        """The value a reader sees: the cached result for a formula (None
        when the file has no cached result)."""
        if self.is_formula(r, c):
            return self.ws_v.cell(r, c).value
        return self.ws_f.cell(r, c).value

    def raw(self, r, c):
        return self.ws_f.cell(r, c).value

    def fill(self, r, c) -> str:
        return describe_fill(self.ws_f.cell(r, c).fill)

    def fill_rgb(self, r, c):
        return resolve_fill_rgb(self.ws_f.cell(r, c).fill, self.theme)

    def cf_for(self, r, c) -> list:
        ref = f"{get_column_letter(c)}{r}"
        return [(s, has_fill) for s, has_fill, sq in self.cf_ranges if ref in sq]

    def colors_in_use(self) -> set:
        out = set()
        for row in self.ws_f.iter_rows(min_row=1, max_row=self.last_row):
            for cell in row:
                f = cell.fill
                if f is not None and f.fill_type == "solid" and f.fgColor is not None and f.fgColor.type == "rgb":
                    out.add(str(f.fgColor.rgb)[-6:].upper())
        return out


# --- the package ------------------------------------------------------------------

def _sheet_part(z: zipfile.ZipFile, sheet_index: int) -> str:
    from lxml import etree  # read-only parsing of workbook.xml and its rels
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    sheets = [el for el in wb.iter() if isinstance(el.tag, str) and el.tag.endswith("}sheet")]
    if not 0 <= sheet_index < len(sheets):
        raise SheetError("sheet index out of range in workbook.xml")
    rid = sheets[sheet_index].get(f"{{{REL_NS}}}id")
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for rel in rels:
        if rel.get("Id") == rid:
            target = rel.get("Target")
            if target.startswith("/"):
                return target.lstrip("/")
            return str(PurePosixPath("xl") / target)
    raise SheetError(f"no relationship {rid} for the sheet")


def _set_attr(start_tag: str, name: str, value) -> str:
    pat = re.compile(rf'(\s{name}=")[^"]*(")')
    if pat.search(start_tag):
        return pat.sub(lambda m: f"{m.group(1)}{value}{m.group(2)}", start_tag, count=1)
    end = -2 if start_tag.endswith("/>") else -1
    return f'{start_tag[:end]} {name}="{value}"{start_tag[end:]}'


def _get_attr(start_tag: str, name: str):
    m = re.search(rf'\s{name}="([^"]*)"', start_tag)
    return m.group(1) if m else None


def _block(xml: str, tag: str):
    m = re.search(rf"<((?:\w+:)?){tag}\b([^>]*)>(.*?)</\1{tag}>", xml, re.S)
    if not m:
        raise SheetError(f"styles.xml has no <{tag}> block")
    return m


def patch_styles(xml: str, needed: list) -> tuple:
    """needed: [(base_xf_index, "RRGGBB")]. Returns (new_xml, {(base, rgb): new_xf_index})."""
    fills = _block(xml, "fills")
    p = fills.group(1)
    n_fills = len(re.findall(rf"<{p}fill\b", fills.group(3)))
    colors = sorted({rgb for _b, rgb in needed})
    fill_index = {rgb: n_fills + i for i, rgb in enumerate(colors)}
    new_fills = "".join(f'<{p}fill><{p}patternFill patternType="solid"><{p}fgColor rgb="FF{rgb}"/>'
                        f'<{p}bgColor indexed="64"/></{p}patternFill></{p}fill>' for rgb in colors)
    fills_attrs = _set_attr(f"<x{fills.group(2)}>", "count", n_fills + len(colors))[2:-1]
    fills_new = f"<{p}fills{fills_attrs}>{fills.group(3)}{new_fills}</{p}fills>"
    xml = xml[:fills.start()] + fills_new + xml[fills.end():]

    xfs_m = _block(xml, "cellXfs")
    p = xfs_m.group(1)
    xfs = re.findall(rf"<{p}xf\b(?:[^>]*?/>|[^>]*?>.*?</{p}xf>)", xfs_m.group(3), re.S)
    mapping, added = {}, []
    for base, rgb in sorted(set(needed)):
        src = xfs[base] if 0 <= base < len(xfs) else xfs[0]
        tag_end = src.index(">") + 1
        start = src[:tag_end]
        start = _set_attr(start, "fillId", fill_index[rgb])
        start = _set_attr(start, "applyFill", 1)
        added.append(start + src[tag_end:])
        mapping[(base, rgb)] = len(xfs) + len(added) - 1
    xfs_attrs = _set_attr(f"<x{xfs_m.group(2)}>", "count", len(xfs) + len(added))[2:-1]
    xfs_new = f"<{p}cellXfs{xfs_attrs}>{xfs_m.group(3)}{''.join(added)}</{p}cellXfs>"
    xml = xml[:xfs_m.start()] + xfs_new + xml[xfs_m.end():]
    return xml, mapping


_ROW_RE = r"<{p}row\b([^>]*?)(?:/>|>(.*?)</{p}row>)"
_CELL_RE = r"<{p}c\b([^>]*?)(?:/>|>.*?</{p}c>)"


def _col_styles(xml: str) -> list:
    out = []
    m = re.search(r"<((?:\w+:)?)cols\b[^>]*>(.*?)</\1cols>", xml, re.S)
    if m:
        for cm in re.finditer(rf"<{m.group(1)}col\b([^>]*?)/?>", m.group(2)):
            a = cm.group(1)
            lo, hi, st = _get_attr(a, "min"), _get_attr(a, "max"), _get_attr(a, "style")
            if lo and hi and st:
                out.append((int(lo), int(hi), int(st)))
    return out


def _split_ref(ref: str):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    if not m:
        raise SheetError(f"unexpected cell reference {ref!r}")
    return int(m.group(2)), column_index_from_string(m.group(1))


def patch_sheet(xml: str, targets: dict, style_for) -> tuple:
    """targets: {(row, col): rgb}. style_for(base_s, rgb) -> new s, where
    base_s is the cell's current style (or, for a cell with no XML element,
    the row's or column's style). Returns (new_xml, inserted_cells)."""
    sd = re.search(r"<((?:\w+:)?)sheetData\b([^>]*?)(/>|>(.*?)</\1sheetData>)", xml, re.S)
    if not sd:
        raise SheetError("worksheet has no <sheetData>")
    p = sd.group(1)
    inner = sd.group(4) or ""
    col_styles = _col_styles(xml)
    by_row = {}
    for (r, c), rgb in targets.items():
        by_row.setdefault(r, {})[c] = rgb
    inserted = []

    def col_style(c):
        for lo, hi, st in col_styles:
            if lo <= c <= hi:
                return st
        return 0

    def empty_cell(r, c, base, rgb):
        inserted.append((r, c))
        return f'<{p}c r="{get_column_letter(c)}{r}" s="{style_for(base, rgb)}"/>'

    def new_row(r):
        cells = "".join(empty_cell(r, c, col_style(c), rgb) for c, rgb in sorted(by_row[r].items()))
        return f'<{p}row r="{r}">{cells}</{p}row>'

    def patch_row(r, attrs, body):
        row_base = int(_get_attr(attrs, "s") or 0) if _get_attr(attrs, "customFormat") in ("1", "true") else None
        want = dict(by_row[r])
        out, bpos = [], 0
        for cm in re.finditer(_CELL_RE.format(p=p), body, re.S):
            ref = _get_attr(cm.group(1), "r")
            if ref is None:
                raise SheetError("a <c> without r= attribute; this workbook layout is not supported")
            c = _split_ref(ref)[1]
            for tc in sorted(k for k in want if k < c):  # missing target cells that sort before this one
                out.append(body[bpos:cm.start()])
                bpos = cm.start()
                out.append(empty_cell(r, tc, row_base if row_base is not None else col_style(tc), want.pop(tc)))
            if c in want:
                tag_end = cm.start() + len(f"<{p}c") + len(cm.group(1))
                start = body[cm.start():tag_end]
                base = int(_get_attr(start, "s") or 0)
                out.append(body[bpos:cm.start()])
                out.append(_set_attr(start + ">", "s", style_for(base, want.pop(c)))[:-1])
                bpos = tag_end
        out.append(body[bpos:])
        for tc in sorted(want):  # target cells after the last existing cell
            out.append(empty_cell(r, tc, row_base if row_base is not None else col_style(tc), want[tc]))
        start_tag = f"<{p}row{attrs}>"
        spans = _get_attr(attrs, "spans")
        if spans and re.fullmatch(r"\d+:\d+", spans):
            lo, hi = map(int, spans.split(":"))
            cols = list(by_row[r])
            start_tag = _set_attr(start_tag, "spans", f"{min([lo] + cols)}:{max([hi] + cols)}")
        return f"{start_tag}{''.join(out)}</{p}row>"

    pieces, pos = [], 0
    pending = sorted(by_row)
    for m in re.finditer(_ROW_RE.format(p=p), inner, re.S):
        r_attr = _get_attr(m.group(1), "r")
        if r_attr is None:
            raise SheetError("a <row> without r= attribute; this workbook layout is not supported")
        r = int(r_attr)
        while pending and pending[0] < r:  # target rows with no XML element yet
            pieces.append(inner[pos:m.start()])
            pos = m.start()
            pieces.append(new_row(pending.pop(0)))
        if not pending or pending[0] != r:
            continue
        pending.pop(0)
        pieces.append(inner[pos:m.start()])
        pieces.append(patch_row(r, m.group(1), m.group(2) or ""))
        pos = m.end()
    pieces.append(inner[pos:])
    pieces.extend(new_row(r) for r in pending)
    new_xml = xml[:sd.start()] + f"<{p}sheetData{sd.group(2)}>" + "".join(pieces) + f"</{p}sheetData>" + xml[sd.end():]
    return new_xml, inserted


def _base_styles(xml: str, targets: dict) -> list:
    """Every (base_s, rgb) pair patch_sheet will ask for (dry pass)."""
    asked = []

    def style_for(base, rgb):
        asked.append((base, rgb))
        return 0

    patch_sheet(xml, targets, style_for)
    return asked


def write_colored_copy(src_data: bytes, sheet_index: int, targets: dict, out_path: Path) -> dict:
    """targets: {(row, col): "RRGGBB"}. Writes the copy and returns
    {"sheet_part", "inserted"}."""
    zin = zipfile.ZipFile(io.BytesIO(src_data))
    part = _sheet_part(zin, sheet_index)
    sheet_xml = zin.read(part).decode("utf-8")
    styles_xml = zin.read("xl/styles.xml").decode("utf-8")
    needed = _base_styles(sheet_xml, targets)
    new_styles, mapping = patch_styles(styles_xml, needed) if needed else (styles_xml, {})
    new_sheet, inserted = patch_sheet(sheet_xml, targets, lambda base, rgb: mapping[(base, rgb)])
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = out_path.with_name(f".{out_path.name}.tmp")
    with zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                data = new_sheet.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                data = new_styles.encode("utf-8")
            zout.writestr(info, data)
    tmp.replace(out_path)
    return {"sheet_part": part, "inserted": inserted}


# --- proving nothing else changed ---------------------------------------------------

def _style_tuple(cell):
    # openpyxl's style proxies compare by identity; copies compare by value
    return (cell.number_format, copy.copy(cell.font), copy.copy(cell.border), copy.copy(cell.alignment),
            copy.copy(cell.protection))


def verify_copy(src_data: bytes, out_path: Path, sheet_index: int, targets: dict, inserted=()) -> list:
    """Problems found (empty list = verified). Checks: same package members;
    every member except styles.xml and the target sheet byte-identical; on
    every sheet every cell's value/formula identical; every cell's format
    identical except the targets' fill; each target's fill is the color
    asked for; merged cells, conditional formats and validations unchanged."""
    problems = []
    out_data = Path(out_path).read_bytes()
    za, zb = zipfile.ZipFile(io.BytesIO(src_data)), zipfile.ZipFile(io.BytesIO(out_data))
    part = _sheet_part(za, sheet_index)
    if za.namelist() != zb.namelist():
        problems.append("the copy's package members differ from the original")
    for name in za.namelist():
        if name in (part, "xl/styles.xml"):
            continue
        if name in zb.namelist() and za.read(name) != zb.read(name):
            problems.append(f"{name} changed")
    wa, wb = load_workbook(io.BytesIO(src_data)), load_workbook(io.BytesIO(out_data))
    inserted = set(inserted)
    for si, (sa, sb) in enumerate(zip(wa.worksheets, wb.worksheets)):
        rows = max(sa.max_row, sb.max_row)
        cols = max(sa.max_column, sb.max_column)
        for r in range(1, rows + 1):
            for c in range(1, cols + 1):
                ca, cb = sa.cell(r, c), sb.cell(r, c)
                if ca.value != cb.value or type(ca.value) is not type(cb.value):
                    problems.append(f"{sb.title}!{get_column_letter(c)}{r}: value changed "
                                    f"({ca.value!r} -> {cb.value!r})")
                    continue
                is_target = si == sheet_index and (r, c) in targets
                if is_target:
                    rgb = targets[(r, c)]
                    f = cb.fill
                    if not (f.fill_type == "solid" and str(f.fgColor.rgb).upper().endswith(rgb.upper())):
                        problems.append(f"{sb.title}!{get_column_letter(c)}{r}: fill is not {rgb}")
                    if (r, c) not in inserted and _style_tuple(ca) != _style_tuple(cb):
                        problems.append(f"{sb.title}!{get_column_letter(c)}{r}: format other than fill changed")
                elif _style_tuple(ca) != _style_tuple(cb) or copy.copy(ca.fill) != copy.copy(cb.fill):
                    problems.append(f"{sb.title}!{get_column_letter(c)}{r}: formatting of an unchecked cell changed")
                if len(problems) > 50:
                    return problems
        if [str(m) for m in sa.merged_cells.ranges] != [str(m) for m in sb.merged_cells.ranges]:
            problems.append(f"{sb.title}: merged cells changed")
        if [(str(cf.sqref), len(cf.rules)) for cf in sa.conditional_formatting] != \
                [(str(cf.sqref), len(cf.rules)) for cf in sb.conditional_formatting]:
            problems.append(f"{sb.title}: conditional formatting changed")
        if len(sa.data_validations.dataValidation) != len(sb.data_validations.dataValidation):
            problems.append(f"{sb.title}: data validation changed")
    return problems


def excel_lock_file(path: Path) -> Path:
    return Path(path).with_name("~$" + Path(path).name)

