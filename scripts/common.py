"""What every entry point shares: stdout setup, config, image selection, and
the progress files. No Excel and no Claude here."""
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

SCRIPTS_DIR = Path(__file__).parent
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp"}
NUM_RE = re.compile(r"\d+")


def configure_stdout():
    """Line-buffer stdout so progress shows live even when redirected to a
    file or pipe. Called from each main(), never at import. Skipped when
    stdout has been swapped for something that can't be reconfigured (a test
    capture, a closed stream)."""
    reconfigure = getattr(sys.stdout, "reconfigure", None)
    if reconfigure is None:
        return
    try:
        reconfigure(line_buffering=True)
    except (ValueError, OSError):
        pass


def now_iso():
    return datetime.now().isoformat(timespec="seconds")


def natural_key(path: Path):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", path.name)]


def extract_number(stem: str):
    m = NUM_RE.search(stem)
    return int(m.group()) if m else None


def load_config(path) -> dict:
    return json.loads(Path(path).read_text())


def field_cache_path(config: dict) -> Path:
    """The shared per-field tracker; every command defaults to the same file."""
    return Path(config.get("field_cache_file") or SCRIPTS_DIR.parent / "field_cache.json")


def add_selection_args(ap, default_config: str, only_example: str):
    ap.add_argument("--limit", type=int, default=None, help="Only process this many new images (for validation runs)")
    ap.add_argument("--only", default=None,
                    help=f"Process only this one filename (e.g. {only_example}), ignoring everything else pending")
    ap.add_argument("--config", default=str(SCRIPTS_DIR / default_config))


def page_half(path: Path):
    """Which half of a ledger page a scan is, from its file number: even
    numbers are left pages, odd numbers right pages (90.jpg + 91.jpg is one
    page). None when the name has no number."""
    n = extract_number(Path(path).stem)
    return None if n is None else ("left" if n % 2 == 0 else "right")


def list_images(folder: Path, half: str = None) -> list:
    """Scans in number order. With half="left" or "right", only that half's
    scans (see page_half), so both halves can share one folder. Any other
    half (e.g. "card": one whole page per scan) keeps every scan."""
    images = sorted((p for p in folder.iterdir() if p.suffix.lower() in IMAGE_EXTS), key=natural_key)
    if half in ("left", "right"):
        images = [p for p in images if page_half(p) == half]
    return images


def select_images(images: list, is_done, only, limit, folder: Path, already_done_message: str) -> list:
    """--only / --limit selection over images not yet done. Exits with a
    message when --only names a missing or already-done image."""
    if only:
        match = next((p for p in images if p.name == only), None)
        if match is None:
            sys.exit(f"'{only}' was not found in {folder}")
        if is_done(match):
            sys.exit(already_done_message.format(name=only))
        return [match]
    todo = [p for p in images if not is_done(p)]
    return todo[:limit] if limit else todo


def load_progress(path: Path) -> dict:
    if path.is_file():
        return json.loads(path.read_text())
    return {}


def atomic_write_text(path: Path, text: str):
    """Write to a temp file beside path, flush it to disk, then swap it in,
    so a crash leaves either the old file or the new one, never half of one."""
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, path)


def save_progress(path: Path, data: dict):
    atomic_write_text(path, json.dumps(data, indent=2, ensure_ascii=False))


def backup_workbook(workbook_path: Path, backup_dir: Path) -> Path:
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"{workbook_path.stem}_backup_{stamp}{workbook_path.suffix}"
    shutil.copy2(workbook_path, dest)
    return dest


# Results from claude_cli that mean "stop the whole run now": a usage limit,
# or the CLI being signed out. Either way the image goes back to pending.
STOP_KINDS = ("rate_limit", "signed_out")
SIGN_IN_COMMAND = "claude auth login"


def stop_lines(result: dict, kept: str) -> list:
    """What to print when a call comes back with one of STOP_KINDS. `kept`
    says what survives, e.g. "finished fields are kept"."""
    message = (result.get("message") or "").strip()
    if result["kind"] == "signed_out":
        return ["NOT SIGNED IN TO CLAUDE -- stopped before trying any more images.",
                f"  {message.splitlines()[0] if message else 'the claude CLI is not signed in'}",
                f"Sign in again (in a terminal: {SIGN_IN_COMMAND}), then re-run the same command -- {kept}."]
    return ["SUBSCRIPTION LIMIT REACHED.", f"  {message}",
            f"Re-run the same command after the reset -- {kept}."]


def record_stop(progress: dict, progress_path: Path, name: str, result: dict, processed: int):
    """Shared stop handling (usage limit or signed out) for the two workbook pipelines."""
    lines = stop_lines(result, "already-done images will be skipped automatically")
    for line in lines[:2]:
        print(line)
    progress[name] = {
        "status": "pending",
        "note": f"stopped before processing: {lines[1].strip()}",
        "timestamp": now_iso(),
    }
    save_progress(progress_path, progress)
    print(f"\nStopped after {processed} image(s) this run. Progress saved to:\n  {progress_path}")
    print(lines[2])
