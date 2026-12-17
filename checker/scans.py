"""Scans: discovery, identity, the filename pairing hypothesis, and the
Checker's own prepared images and crops (never the Reader's resize cache).

Pairing by filename number (left N with right N+1) is only a HYPOTHESIS
here; run.py confirms or rejects it from the printed page numbers and from
where each half's rows land in the sheet.
"""
import hashlib
from pathlib import Path

from PIL import Image, ImageDraw

from common import IMAGE_EXTS, extract_number, natural_key
from field_tracker import file_sha256

Image.MAX_IMAGE_PIXELS = None  # 50MP camera scans are legitimate here


class Half:
    def __init__(self, path: Path, side: str):
        self.path = Path(path)
        self.side = side  # "left" | "right"
        self.name = self.path.name
        self.number = extract_number(self.path.stem)
        self._sha = None

    @property
    def sha(self) -> str:
        if self._sha is None:
            self._sha = file_sha256(self.path)
        return self._sha

    def __repr__(self):
        return f"Half({self.side} {self.name})"


def is_side_number(number, side: str) -> bool:
    """Even file numbers are left pages, odd numbers right pages."""
    return number is not None and (number % 2 == 0) == (side == "left")


def discover(folder, side: str, by_number: bool = False) -> list:
    """The scans of one half. by_number: only files whose number belongs to
    that half (even = left, odd = right), so both halves can share a folder."""
    folder = Path(folder) if folder else None
    if not folder or not folder.is_dir():
        return []
    halves = [Half(p, side) for p in sorted(folder.iterdir(), key=natural_key)
              if p.is_file() and p.suffix.lower() in IMAGE_EXTS]
    if by_number:
        halves = [h for h in halves if is_side_number(h.number, side)]
    return halves


def discover_both(cfg) -> tuple:
    by_number = cfg.get("halves_by_number", False)
    return (discover(cfg["left_images_folder"], "left", by_number),
            discover(cfg["right_images_folder"], "right", by_number))


def stray_scans(cfg) -> str:
    """With halves_by_number and two different folders: files left out
    because their number belongs to the other half (or they have none)."""
    if not cfg.get("halves_by_number") or Path(cfg["left_images_folder"]) == Path(cfg["right_images_folder"]):
        return ""
    notes = []
    for side in ("left", "right"):
        folder = Path(cfg[f"{side}_images_folder"])
        if not folder.is_dir():
            continue
        odd = [h.name for h in discover(folder, side) if not is_side_number(h.number, side)]
        if odd:
            notes.append(f"{len(odd)} scan(s) in the {side}-half folder have a number that isn't a {side} page "
                         f"and are left out ({', '.join(odd[:3])}{', ...' if len(odd) > 3 else ''})")
    return "; ".join(notes)


def misplaced_left_halves(lefts: list, rights: list, left_folder) -> str:
    """A scan's half (left or right) comes from its folder. If the left folder
    is empty but the right folder holds neighbouring numbers (N and N+1, as a
    left half and its right half are numbered), the left halves were probably
    moved in with the right ones. Reading them as right halves would compare
    the wrong columns, so a run must not go ahead. Returns a message or ""."""
    if lefts:
        return ""
    nums = sorted({h.number for h in rights if h.number is not None})
    have = set(nums)
    neighbours = [n for n in nums if n + 1 in have]
    if len(neighbours) < 3:
        return ""
    ex = ", ".join(f"{n}+{n + 1}" for n in neighbours[:3])
    return (f"there are no left-half scans in {left_folder}, but the right-half folder holds "
            f"{len(neighbours)} pairs of neighbouring numbers ({ex}, ...). The left halves look like they were "
            f"moved in with the right halves. Move them back to {left_folder} (or set left_images_folder in the "
            f"Checker config); otherwise they would be read as right halves.")


def hypothesis_pairs(lefts: list, rights: list) -> list:
    """[(left or None, right or None)] by filename number (right = left + 1).
    Numbers held by two files (e.g. 91.jpg and 91_copy.jpg) are paired with
    nothing, so they are checked on their own and never guessed between."""
    def by_number(halves):
        out = {}
        for h in halves:
            out.setdefault(h.number, []).append(h)
        return out

    L, R = by_number(lefts), by_number(rights)
    pairs, used_r = [], set()
    for h in lefts:
        partners = R.get(h.number + 1, []) if h.number is not None else []
        if len(L.get(h.number, [])) == 1 and len(partners) == 1:
            pairs.append((h, partners[0]))
            used_r.add(partners[0].name)
        else:
            pairs.append((h, None))
    for h in rights:
        if h.name not in used_r:
            pairs.append((None, h))
    pairs.sort(key=lambda p: ((p[0] or p[1]).number or 0, (p[0] or p[1]).name))
    return pairs


def _cache_name(half: Half, suffix: str) -> str:
    return f"{half.path.stem}_{half.sha[:12]}{suffix}"


def prepare_page(half: Half, cache_dir: Path, long_edge: int) -> Path:
    """The whole half, downscaled to the model's resolution limit."""
    out = cache_dir / "prepared" / _cache_name(half, f"_{long_edge}.jpg")
    if out.is_file():
        return out
    out.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(half.path) as im:
        w, h = im.size
        im = im.convert("RGB")
        if max(w, h) > long_edge:
            s = long_edge / max(w, h)
            im = im.resize((max(1, round(w * s)), max(1, round(h * s))), Image.LANCZOS)
        tmp = out.with_suffix(".tmp.jpg")
        im.save(tmp, quality=92)
        tmp.replace(out)
    return out


def image_size(half: Half):
    with Image.open(half.path) as im:
        return im.size


def crop_path(half: Half, box_frac, cache_dir: Path, long_edge: int, tag: str, mark=None) -> Path:
    """Where crop() saves (or saved) this crop."""
    x0, y0, x1, y1 = (min(1.0, max(0.0, v)) for v in box_frac)
    key = hashlib.sha1(repr((round(x0, 4), round(y0, 4), round(x1, 4), round(y1, 4), mark, long_edge)).encode()).hexdigest()[:10]
    return cache_dir / "crops" / _cache_name(half, f"_{tag}_{key}.jpg")


def crop(half: Half, box_frac, cache_dir: Path, long_edge: int, tag: str, mark=None) -> Path:
    """Full-resolution crop of box_frac = (x0, y0, x1, y1) as fractions of the
    original image, downscaled only if it exceeds long_edge. mark = (y0, y1)
    fractions of the ORIGINAL image: a red bar is drawn in a white margin
    added to the left of the crop (the handwriting itself is never drawn on)."""
    x0, y0, x1, y1 = (min(1.0, max(0.0, v)) for v in box_frac)
    out = crop_path(half, box_frac, cache_dir, long_edge, tag, mark)
    if out.is_file():
        return out
    out.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(half.path) as im:
        W, H = im.size
        box = (int(x0 * W), int(y0 * H), max(int(x0 * W) + 1, int(x1 * W)), max(int(y0 * H) + 1, int(y1 * H)))
        region = im.convert("RGB").crop(box)
    w, h = region.size
    scale = min(1.0, long_edge / max(w, h))
    if mark is not None:
        pad = max(12, int(0.04 * w))
        canvas = Image.new("RGB", (w + pad, h), "white")
        canvas.paste(region, (pad, 0))
        my0 = int((mark[0] * H) - box[1])
        my1 = int((mark[1] * H) - box[1])
        ImageDraw.Draw(canvas).rectangle([pad // 4, max(0, my0), pad - pad // 4, min(h - 1, my1)], fill=(220, 0, 0))
        region = canvas
        w, h = region.size
        scale = min(1.0, long_edge / max(w, h))
    if scale < 1.0:
        region = region.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.LANCZOS)
    tmp = out.with_suffix(".tmp.jpg")
    region.save(tmp, quality=92)
    tmp.replace(out)
    return out
