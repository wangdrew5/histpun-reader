"""Local web interface for the Checker: http://127.0.0.1:8766

Built like the Reader's web page (scripts/web_app.py): it SHOWS state (the
Checker cache, audit reports, annotated copies, the CLI sign-in) and RUNS
fixed commands -- run_checker.sh with validated options, and `claude auth`
for signing in. It never reads images or colors a spreadsheet itself; the
one file it writes is a spreadsheet you add on the page, saved unchanged in
checker_uploads/ so a run can read it.

Safety, as in the Reader:
- listens on 127.0.0.1 only and rejects other Host headers (DNS rebinding);
- every /api call needs a random token embedded in the page it serves;
- a fixed list of commands with validated arguments, never a shell;
- one command at a time.

Checker runs started here have ANTHROPIC_API_KEY / ANTHROPIC_AUTH_TOKEN
removed from their environment, so the claude CLI always uses the
subscription sign-in, never API billing.

Usage:
    ./run_checker_web.sh                 # opens the browser
    ./run_checker_web.sh --port 9001 --no-browser
"""
import argparse
import csv
import json
import os
import re
import secrets
import shutil
import signal
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

from checker import PACKAGE_DIR, READER_DIR
from checker.config import FIELD_LABEL, FIELDS, half_of, load_config, resolve_columns
from common import configure_stdout

WEB_DIR = PACKAGE_DIR / "web"
STATIC = {
    "/": (WEB_DIR / "index.html", "text/html; charset=utf-8"),
    "/app.css": (READER_DIR / "web" / "app.css", "text/css; charset=utf-8"),  # the Reader's look, shared
    "/checker.css": (WEB_DIR / "checker.css", "text/css; charset=utf-8"),
    "/app.js": (WEB_DIR / "app.js", "application/javascript; charset=utf-8"),
}
NAME_RE = re.compile(r"^[A-Za-z0-9*?][A-Za-z0-9 ._()*?-]{0,120}$")
RANGE_RE = re.compile(r"^\d{1,5}(-\d{1,5})?$")
MODELS = ["claude-opus-5-5", "claude-sonnet-5-5", "claude-fable-5-1", "claude-haiku-5-5"]
EFFORTS = ["low", "medium", "high", "xhigh", "max"]
STRIPPED_ENV = ("ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN")

COMMANDS = {
    "check": {"title": "Check", "uses_claude": True, "args": [],
              "what": "Reads scans that aren't read yet, checks every cell that isn't blue or blank, and writes a "
                      "new colored copy plus the audit report."},
    "recolor": {"title": "Re-color from saved readings", "uses_claude": False, "args": ["--no-read"],
                "what": "No Claude calls. Uses saved readings only to check and color a new copy -- e.g. after "
                        "editing cells, or to combine several partial runs into one copy."},
    "dry_run": {"title": "Dry run (plan)", "uses_claude": False, "args": ["--dry-run"],
                "what": "No Claude calls and no files written. Shows the column mapping, how many scans are "
                        "selected and how many readings are already saved."},
}
RUN_OPTIONS = ["spreadsheet", "sheet", "header_row", "images", "range", "limit", "fields", "model", "effort", "adjudication_model",
               "no_adjudicate", "include_blue", "include_blank", "skip_names"]


def subscription_env():
    env = dict(os.environ, PYTHONUNBUFFERED="1")
    for k in STRIPPED_ENV:
        env.pop(k, None)
    return env


# --- state --------------------------------------------------------------------------

def _count(folder: Path, pattern="*.json"):
    return sum(1 for _ in folder.glob(pattern)) if folder.is_dir() else 0


def upload_dir(ctx) -> Path:
    cfg = ctx["cfg"]
    return Path(cfg.get("upload_dir") or Path(cfg["output_dir"]).with_name("checker_uploads"))


def spreadsheet_choices(ctx) -> list:
    """The original spreadsheet, spreadsheets added on the page, then every
    annotated copy (newest first). Running on a copy carries its colors
    forward: blue cells are skipped."""
    cfg = ctx["cfg"]
    out = []
    src = str(cfg["spreadsheet"])
    p = Path(src)
    out.append({"id": "original", "label": f"Original: {p.name}" if p.suffix else src, "path": src,
                "kind": "original", "exists": p.is_file() or src.startswith(("https://", "gsheet:")),
                "modified": _mtime(p)})
    updir = upload_dir(ctx)
    if updir.is_dir():
        ups = sorted((f for f in updir.glob("*.xlsx") if not f.name.startswith((".", "~$"))),
                     key=lambda f: f.stat().st_mtime, reverse=True)
        for f in ups:
            out.append({"id": f"upload:{f.name}", "label": f"Added: {f.name}", "path": str(f), "kind": "upload",
                        "exists": True, "modified": _mtime(f)})
    outdir = Path(cfg["output_dir"])
    if outdir.is_dir():
        copies = sorted((f for f in outdir.glob("*.xlsx") if not f.name.startswith((".", "~$"))),
                        key=lambda f: f.stat().st_mtime, reverse=True)
        for f in copies:
            out.append({"id": f.name, "label": f"Checked copy: {f.name}", "path": str(f), "kind": "copy",
                        "exists": True, "modified": _mtime(f)})
    return out


def _mtime(p: Path):
    try:
        return time.strftime("%b %d, %H:%M", time.localtime(p.stat().st_mtime))
    except OSError:
        return None


# --- spreadsheets added on the page ---------------------------------------------------

UPLOAD_MAX_BYTES = 200 * 1024 * 1024
HEADER_SCAN_ROWS = 10


def _headers_of(row) -> dict:
    """{header text: column number}, as XlsxSheet reads them."""
    headers = {}
    for c, v in enumerate(row, 1):
        if isinstance(v, str) and v.strip() and v.strip() not in headers:
            headers[v.strip()] = c
    return headers


def inspect_workbook(ctx, path, label=None) -> dict:
    """Which worksheet and header row to use, and which register fields the
    columns cover. Read-only; cached per file version."""
    p = Path(path)
    st = p.stat()
    key = (str(p.resolve()), st.st_mtime_ns, st.st_size)
    cache = ctx.setdefault("inspect_cache", {})
    if key in cache:
        return cache[key]
    from openpyxl import load_workbook  # only needed here
    try:
        wb = load_workbook(p, read_only=True, data_only=False)
    except Exception as exc:  # not a workbook, password-protected, damaged...
        raise ValueError(f"{label or p.name} couldn't be opened as an Excel workbook ({type(exc).__name__}). "
                         "Save it from Excel as .xlsx and try again.") from None
    sheets = []
    try:
        for i, ws in enumerate(wb.worksheets):
            top = list(ws.iter_rows(min_row=1, max_row=HEADER_SCAN_ROWS, values_only=True))
            best = (0, 1, {}, {})
            for r, row in enumerate(top, 1):
                headers = _headers_of(row)
                colmap = resolve_columns(headers, ctx["cfg"]["columns"])
                if len(colmap) > best[0]:
                    best = (len(colmap), r, colmap, headers)
            n, header_row, colmap, headers = best
            rows = ws.max_row
            if rows is None:
                rows = sum(1 for _ in ws.iter_rows(values_only=True))
            found = [{"field": f, "label": FIELD_LABEL[f],
                      "header": m["header"] if m["kind"] == "single" else " + ".join(m["headers"])}
                     for f, m in colmap.items()]
            sheets.append({"index": i, "name": ws.title, "header_row": header_row,
                           "rows": max(0, (rows or 0) - header_row), "found": found,
                           "missing": [{"field": f, "label": FIELD_LABEL[f]} for f in FIELDS if f not in colmap],
                           "headers": list(headers)})
    finally:
        wb.close()
    if not sheets:
        raise ValueError(f"{label or p.name} has no worksheets.")
    best = max(sheets, key=lambda sh: (len(sh["found"]), -sh["index"]))
    result = {"name": p.name, "sheets": sheets, "best": best["index"]}
    cache[key] = result
    return result


def _safe_upload_name(filename: str) -> str:
    name = Path(unquote(filename or "")).name
    stem, suffix = os.path.splitext(name)
    if suffix.lower() != ".xlsx":
        raise ValueError("Only Excel .xlsx files can be checked. In Excel, use File > Save As > Excel Workbook (.xlsx).")
    stem = re.sub(r"[^A-Za-z0-9 ._()-]+", "_", stem).strip(" ._") or "spreadsheet"
    stem = re.sub(r"(\.checked-\d{8}-\d{6})+$", "", stem)[:100]
    return stem + ".xlsx"


def save_upload(ctx, filename: str, data: bytes) -> dict:
    """Store a spreadsheet chosen on the page in the uploads folder. The file
    is only ever read from there; colored copies go to the output folder."""
    import hashlib
    name = _safe_upload_name(filename)
    if not data:
        raise ValueError("The file is empty.")
    if len(data) > UPLOAD_MAX_BYTES:
        raise ValueError("The file is larger than 200 MB.")
    if not data.startswith(b"PK"):
        raise ValueError(f"{name} isn't an .xlsx workbook (an old .xls, or a renamed file?). "
                         "Save it from Excel as .xlsx and try again.")
    folder = upload_dir(ctx)
    folder.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha256(data).hexdigest()
    stem = name[:-5]
    target, n = folder / name, 2
    while target.exists():
        if hashlib.sha256(target.read_bytes()).hexdigest() == digest:
            break                                # the same file again: reuse it
        target, n = folder / f"{stem} ({n}).xlsx", n + 1
    else:
        tmp = folder / f".part-{secrets.token_hex(4)}.xlsx"     # hidden: not listed until it's checked
        tmp.write_bytes(data)
        try:
            inspect_workbook(ctx, tmp, label=name)
        except ValueError:
            tmp.unlink(missing_ok=True)
            raise
        os.replace(tmp, target)
        ctx.get("inspect_cache", {}).clear()
    info = inspect_workbook(ctx, target)
    return {"ok": True, "id": f"upload:{target.name}", "path": str(target), "inspect": info}


def choice_by_id(ctx, sid: str):
    return next((c for c in spreadsheet_choices(ctx) if c["id"] == sid), None)


def inspect_choice(ctx, sid: str) -> dict:
    choice = choice_by_id(ctx, sid)
    if choice is None:
        raise LookupError("unknown spreadsheet")
    path = Path(choice["path"])
    if not path.is_file() or path.suffix.lower() != ".xlsx":
        return {"name": choice["label"], "sheets": [], "best": None, "note": "Not an .xlsx file on this computer."}
    return inspect_workbook(ctx, path)


def list_runs(ctx, limit=40) -> list:
    outdir = Path(ctx["cfg"]["output_dir"])
    if not outdir.is_dir():
        return []
    runs = []
    for f in sorted(outdir.glob("*.audit.json"), key=lambda f: f.stat().st_mtime, reverse=True)[:limit]:
        try:
            data = json.loads(f.read_text())
        except (OSError, ValueError):
            continue
        runs.append({"id": f.name, "time": data.get("time"), "source_name": data.get("source_name"),
                     "output": data.get("output"), "output_name": Path(data["output"]).name if data.get("output") else None,
                     "counts": data.get("counts", {}), "checked": data.get("checked", 0),
                     "skipped": data.get("skipped", {}), "stopped": data.get("stopped"),
                     "auth_problem": data.get("auth_problem"), "findings": len(data.get("findings", [])),
                     "model": data.get("model"), "fields": data.get("fields", []),
                     "options": data.get("options", {})})
    return runs


def run_detail(ctx, run_id: str):
    outdir = Path(ctx["cfg"]["output_dir"])
    if not re.fullmatch(r"[^/\\]+\.audit\.json", run_id or ""):
        return None
    f = outdir / run_id
    if not f.is_file():
        return None
    data = json.loads(f.read_text())
    cells = []
    csv_path = Path(data.get("csv") or "")
    if csv_path.is_file() and csv_path.resolve().parent == outdir.resolve():
        with open(csv_path, newline="") as fh:
            cells = list(csv.DictReader(fh))
    return {"summary": {k: v for k, v in data.items() if k not in ("csv",)}, "cells": cells}


def read_images(ctx) -> set:
    """Scans with at least one successful page reading logged (any model)."""
    path = Path(ctx["cfg"]["cache_dir"]) / "calls.jsonl"
    out = set()
    try:
        lines = path.read_text().splitlines()
    except OSError:
        return out
    for line in lines:
        try:
            e = json.loads(line)
        except ValueError:
            continue
        if e.get("pass") == "page" and e.get("outcome") == "ok" and e.get("image"):
            out.add(e["image"])
    return out


def scan_list(ctx) -> dict:
    """Every scan, in page order (by file number), with its half and the
    other half of its page, for the file picker."""
    from checker import scans as S  # imports Pillow; only needed here
    cfg = ctx["cfg"]
    lefts, rights = S.discover_both(cfg)
    done = read_images(ctx)
    files = []
    for left, right in S.hypothesis_pairs(lefts, rights):
        for h, other in ((left, right), (right, left)):
            if h is not None:
                files.append({"name": h.name, "side": h.side, "number": h.number,
                              "partner": other.name if other else None, "read": h.name in done})
    warning = "" if cfg.get("halves_by_number") else S.misplaced_left_halves(lefts, rights, cfg["left_images_folder"])
    return {"files": files, "warning": warning, "note": S.stray_scans(cfg),
            "by_number": bool(cfg.get("halves_by_number")),
            "folders": {"left": str(cfg["left_images_folder"]), "right": str(cfg["right_images_folder"])}}


def calls_summary(ctx) -> dict:
    path = Path(ctx["cfg"]["cache_dir"]) / "calls.jsonl"
    out = {"total": 0, "by_outcome": {}, "by_pass": {}, "last": None, "last_error": None}
    if not path.is_file():
        return out
    try:
        lines = path.read_text().splitlines()[-20000:]
    except OSError:
        return out
    for line in lines:
        try:
            e = json.loads(line)
        except ValueError:
            continue
        out["total"] += 1
        out["by_outcome"][e.get("outcome")] = out["by_outcome"].get(e.get("outcome"), 0) + 1
        out["by_pass"][e.get("pass")] = out["by_pass"].get(e.get("pass"), 0) + 1
        out["last"] = {"time": e.get("time"), "pass": e.get("pass"), "image": e.get("image"),
                       "outcome": e.get("outcome")}
        if e.get("outcome") != "ok":
            out["last_error"] = {"time": e.get("time"), "image": e.get("image"), "pass": e.get("pass"),
                                 "message": (e.get("message") or "")[:400]}
    return out


def build_status(ctx) -> dict:
    cfg = ctx["cfg"]
    cache = Path(cfg["cache_dir"])

    sl = scan_list(ctx)
    files = sl["files"]
    runs = list_runs(ctx)
    return {
        "scans": {"left": sum(f["side"] == "left" for f in files), "right": sum(f["side"] == "right" for f in files),
                  "names": [f["name"] for f in files], **sl},
        "cache": {"page": _count(cache / "page"), "strips": _count(cache / "strips"), "adj": _count(cache / "adj"),
                  "exists": cache.is_dir()},
        "calls": calls_summary(ctx),
        "spreadsheets": spreadsheet_choices(ctx),
        "runs": runs,
        "fields": [{"id": f, "label": FIELD_LABEL[f], "half": half_of(f)} for f in FIELDS],
        "models": MODELS, "efforts": EFFORTS,
        "defaults": {"model": cfg["model"], "effort": cfg["effort"],
                     "adjudication_model": cfg.get("adjudication_model") or ""},
        "palette": cfg["palette"],
        "commands": [{"id": k, "title": v["title"], "what": v["what"], "uses_claude": v["uses_claude"]}
                     for k, v in COMMANDS.items()],
        "login": ctx.get("login"),
        "api_key_in_env": [k for k in STRIPPED_ENV if os.environ.get(k)],
        "job": job_summary(ctx),
    }


# --- signing in -------------------------------------------------------------------------

def claude_path():
    return shutil.which("claude")


def login_status(ctx) -> dict:
    """`claude auth status --json`, no Claude usage."""
    exe = claude_path()
    result = {"checked": time.strftime("%H:%M:%S"), "cli_found": bool(exe), "cli_path": exe,
              "api_key_in_env": [k for k in STRIPPED_ENV if os.environ.get(k)]}
    if not exe:
        result.update(logged_in=False, error="The claude command was not found on PATH.")
        ctx["login"] = result
        return result
    try:
        ver = subprocess.run([exe, "--version"], capture_output=True, text=True, timeout=20,
                             env=subscription_env())
        result["version"] = ver.stdout.strip()
        out = subprocess.run([exe, "auth", "status", "--json"], capture_output=True, text=True, timeout=30,
                             env=subscription_env())
        data = json.loads(out.stdout or "{}")
        acct = data.get("account") if isinstance(data.get("account"), dict) else {}
        result.update(logged_in=bool(data.get("loggedIn")), auth_method=data.get("authMethod"),
                      email=data.get("email") or acct.get("email"),
                      subscription=data.get("subscriptionType") or data.get("plan"),
                      raw={k: v for k, v in data.items() if k in ("loggedIn", "authMethod", "apiProvider",
                                                                  "subscriptionType", "email", "orgName")})
    except (subprocess.TimeoutExpired, ValueError, OSError) as exc:
        result.update(logged_in=False, error=f"couldn't read the sign-in status: {exc}")
    ctx["login"] = result
    return result


def login_test(ctx, model: str) -> dict:
    """One tiny real call (uses a very small amount of subscription usage).
    Catches what `auth status` can't: an expired session, a plan without
    access to the model, a usage limit."""
    exe = claude_path()
    if not exe:
        return {"ok": False, "message": "The claude command was not found on PATH."}
    if model not in MODELS:
        model = ctx["cfg"]["model"]
    cmd = [exe, "-p", "Reply with exactly the word OK and nothing else.", "--output-format", "json",
           "--model", model, "--effort", "low", "--no-session-persistence", "--strict-mcp-config",
           "--disable-slash-commands", "--allowedTools", "Read"]
    start = time.time()
    try:
        out = subprocess.run(cmd, capture_output=True, text=True, timeout=180, env=subscription_env(),
                             cwd=str(READER_DIR))
    except subprocess.TimeoutExpired:
        return {"ok": False, "model": model, "message": "No answer within 3 minutes."}
    secs = round(time.time() - start, 1)
    try:
        data = json.loads(out.stdout.strip().splitlines()[-1]) if out.stdout.strip() else {}
    except ValueError:
        data = {}
    text = data.get("result") if isinstance(data.get("result"), str) else ""
    if out.returncode == 0 and not data.get("is_error") and "OK" in (text or "").upper():
        result = {"ok": True, "model": model, "seconds": secs, "message": f"Claude answered: {text.strip()[:60]}"}
    else:
        msg = text or (out.stderr or out.stdout).strip()[-600:] or f"exit code {out.returncode}"
        result = {"ok": False, "model": model, "seconds": secs, "message": msg}
    ctx["login_test"] = result
    return result


def open_terminal_login() -> dict:
    """macOS: open Terminal with `claude auth login` (the most reliable way to
    sign in, because the CLI can ask for input there)."""
    if sys.platform != "darwin":
        return {"error": "Opening Terminal is only supported on macOS. Run: claude auth login"}
    script = 'tell application "Terminal" to do script "claude auth login --claudeai"\n' \
             'tell application "Terminal" to activate'
    subprocess.Popen(["osascript", "-e", script], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return {"ok": True}


# --- running commands ---------------------------------------------------------------------

def build_argv(ctx, command: str, params: dict) -> list:
    """Validated argv for an allowed command; raises ValueError otherwise."""
    if command == "login":
        exe = claude_path()
        if not exe:
            raise ValueError("The claude command was not found on PATH.")
        return [exe, "auth", "login", "--claudeai"]
    spec = COMMANDS.get(command)
    if spec is None:
        raise ValueError(f"unknown command {command!r}")
    unknown = {k for k, v in params.items() if v not in (None, "", False, [])} - set(RUN_OPTIONS)
    if unknown:
        raise ValueError(f"unknown option(s): {', '.join(sorted(unknown))}")
    argv = [str(ctx["root"] / "run_checker.sh"), *spec["args"]]
    if ctx.get("config_path"):
        argv += ["--config", str(ctx["config_path"])]
    sid = params.get("spreadsheet") or "original"
    choice = choice_by_id(ctx, sid)
    if choice is None:
        raise ValueError("pick a spreadsheet from the list")
    if choice["kind"] in ("copy", "upload"):
        argv += ["--spreadsheet", choice["path"]]
    sheet, header_row = params.get("sheet"), params.get("header_row")
    if sheet not in (None, ""):
        try:
            sheet = int(sheet)
        except (TypeError, ValueError):
            raise ValueError("worksheet must be picked from the list") from None
        n = len(inspect_choice(ctx, sid)["sheets"])
        if not 0 <= sheet < n:
            raise ValueError("worksheet must be picked from the list")
        argv += ["--sheet", str(sheet)]
    if header_row not in (None, ""):
        try:
            header_row = int(header_row)
        except (TypeError, ValueError):
            raise ValueError("header row must be a whole number") from None
        if not 1 <= header_row <= 50:
            raise ValueError("header row must be between 1 and 50")
        argv += ["--header-row", str(header_row)]
    images = params.get("images") or []
    if isinstance(images, str):
        images = [x.strip() for x in images.split(",") if x.strip()]
    if not isinstance(images, list):
        raise ValueError("images must be a list of scan names")
    order = {f["name"]: i for i, f in enumerate(scan_list(ctx)["files"])}
    for name in images:
        if not isinstance(name, str) or not NAME_RE.match(name) or name not in order:
            raise ValueError(f"{name!r} isn't one of the scans")
    if images:
        # always in page order (by file number), whatever order they were picked in
        argv += ["--images", ",".join(sorted(set(images), key=order.__getitem__))]
    rng = str(params.get("range") or "").strip()
    if rng:
        if not RANGE_RE.match(rng):
            raise ValueError("range must look like 90-120")
        argv += ["--range", rng]
    limit = params.get("limit")
    if limit not in (None, ""):
        try:
            limit = int(limit)
        except (TypeError, ValueError):
            raise ValueError("limit must be a whole number") from None
        if limit < 1:
            raise ValueError("limit must be at least 1")
        argv += ["--limit", str(limit)]
    fields = params.get("fields") or []
    if not isinstance(fields, list) or any(f not in FIELDS for f in fields):
        raise ValueError("unknown field")
    if fields and len(fields) < len(FIELDS):
        argv += ["--fields", ",".join(fields)]
    for key, flag, allowed in (("model", "--model", MODELS), ("effort", "--effort", EFFORTS),
                               ("adjudication_model", "--adjudication-model", MODELS)):
        v = params.get(key)
        if v:
            if v not in allowed:
                raise ValueError(f"{key} must be one of {', '.join(allowed)}")
            argv += [flag, v]
    for key, flag in (("no_adjudicate", "--no-adjudicate"), ("include_blue", "--include-blue"),
                      ("include_blank", "--include-blank"), ("skip_names", "--skip-names")):
        if params.get(key):
            argv.append(flag)
    return argv


def start_job(ctx, command: str, params: dict) -> dict:
    with ctx["lock"]:
        job = ctx.get("job")
        if job and job["proc"].poll() is None:
            return {"error": "Another command is still running. Wait for it or stop it first.", "status": 409}
        argv = build_argv(ctx, command, params)
        interactive = command == "login"
        proc = subprocess.Popen(argv, cwd=ctx["root"], stdin=subprocess.PIPE if interactive else subprocess.DEVNULL,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1,
                                env=subscription_env(), start_new_session=True)
        title = "Sign in to Claude" if interactive else COMMANDS[command]["title"]
        shown = [Path(argv[0]).name, *argv[1:]]
        job = {"id": secrets.token_hex(4), "command": command, "title": title, "argv": shown, "proc": proc,
               "lines": [], "started": time.time(), "stopped": False, "interactive": interactive}
        ctx["job"] = job

    def pump():
        buf = ""
        while True:
            ch = proc.stdout.read(1)  # char by char: a sign-in prompt may not end in a newline
            if not ch:
                break
            if ch == "\n":
                job["lines"].append(_clean(buf))
                buf = ""
            else:
                buf += ch
                if len(buf) > 4000:
                    job["lines"].append(_clean(buf))
                    buf = ""
            job["partial"] = _clean(buf)
        if buf:
            job["lines"].append(_clean(buf))
        job["partial"] = ""
        proc.wait()
        if interactive:
            login_status(ctx)
    threading.Thread(target=pump, daemon=True).start()
    return {"job": job_summary(ctx)}


ANSI_RE = re.compile(r"\x1b\[[0-9;?]*[ -/]*[@-~]|\x1b\][^\x07]*\x07|\r")


def _clean(s: str) -> str:
    return ANSI_RE.sub("", s)


def send_input(ctx, text: str) -> dict:
    job = ctx.get("job")
    if not job or job["proc"].poll() is not None or not job.get("interactive"):
        return {"error": "Nothing is waiting for input.", "status": 409}
    if len(text) > 4000 or "\x00" in text:
        return {"error": "That input is too long.", "status": 400}
    try:
        job["proc"].stdin.write(text.rstrip("\n") + "\n")
        job["proc"].stdin.flush()
    except (BrokenPipeError, OSError):
        return {"error": "The sign-in command is no longer listening.", "status": 409}
    job["lines"].append("> (input sent)")
    return {"job": job_summary(ctx)}


def stop_job(ctx) -> dict:
    """Ctrl+C: the Checker saves finished readings and stops its Claude call."""
    job = ctx.get("job")
    if not job or job["proc"].poll() is not None:
        return {"job": job_summary(ctx)}
    job["stopped"] = True
    try:
        os.killpg(job["proc"].pid, signal.SIGINT)
    except ProcessLookupError:
        pass

    def escalate():
        try:
            job["proc"].wait(timeout=15)
        except subprocess.TimeoutExpired:
            try:
                os.killpg(job["proc"].pid, signal.SIGTERM)
            except ProcessLookupError:
                pass
    threading.Thread(target=escalate, daemon=True).start()
    return {"job": job_summary(ctx)}


def job_summary(ctx, since: int = 0):
    job = ctx.get("job")
    if not job:
        return None
    code = job["proc"].poll()
    state = "running" if code is None else ("stopped" if job["stopped"] else ("finished" if code == 0 else
                                            ("stopped early" if code == 2 else "failed")))
    return {"id": job["id"], "command": job["command"], "title": job["title"], "argv": " ".join(job["argv"]),
            "state": state, "code": code, "elapsed": round(time.time() - job["started"]),
            "lines": job["lines"][since:], "total": len(job["lines"]), "partial": job.get("partial", ""),
            "interactive": job.get("interactive", False)}


def reveal(ctx, path: str, how: str) -> dict:
    """Show an annotated copy or report in Finder, or open it."""
    outdir = Path(ctx["cfg"]["output_dir"]).resolve()
    p = Path(path or "").resolve()
    original = Path(str(ctx["cfg"]["spreadsheet"])).resolve()
    if not p.is_file() or (p.parent not in (outdir, upload_dir(ctx).resolve()) and p != original):
        return {"error": "Only files in the Checker output folder (or the original spreadsheet) can be opened.",
                "status": 400}
    if sys.platform != "darwin":
        return {"error": f"Open it yourself: {p}", "status": 400}
    subprocess.Popen(["open", "-R", str(p)] if how == "reveal" else ["open", str(p)],
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return {"ok": True}


def crop_file(ctx, path: str):
    crops = (Path(ctx["cfg"]["cache_dir"]) / "crops").resolve()
    p = Path(path or "").resolve()
    if p.parent != crops or p.suffix.lower() != ".jpg" or not p.is_file():
        return None
    return p.read_bytes()


# --- HTTP ---------------------------------------------------------------------------------

def make_handler(ctx):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def _send(self, code, body, ctype="application/json; charset=utf-8"):
            data = body if isinstance(body, bytes) else json.dumps(body, default=str).encode()
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(data)

        def _allowed_host(self):
            host = (self.headers.get("Host") or "").split(":")[0]
            return host in ("127.0.0.1", "localhost")

        def _authorized(self, query=None):
            token = self.headers.get("X-Token", "") or ((query or {}).get("token", [""])[0])
            return secrets.compare_digest(token, ctx["token"])

        def do_GET(self):
            if not self._allowed_host():
                return self._send(403, {"error": "forbidden host"})
            url = urlparse(self.path)
            if url.path in STATIC:
                path, ctype = STATIC[url.path]
                body = path.read_bytes()
                if url.path == "/":
                    body = body.replace(b"__TOKEN__", ctx["token"].encode())
                return self._send(200, body, ctype)
            if not url.path.startswith("/api/"):
                return self._send(404, {"error": "not found"})
            query = parse_qs(url.query)
            # Crop images are loaded by <img>, which can't send a header; the
            # token comes in the query string for this one read-only route.
            if not self._authorized(query if url.path == "/api/crop" else None):
                return self._send(403, {"error": "missing token"})
            if url.path == "/api/status":
                return self._send(200, build_status(ctx))
            if url.path == "/api/job":
                return self._send(200, {"job": job_summary(ctx, int(query.get("since", ["0"])[0] or 0))})
            if url.path == "/api/run-detail":
                detail = run_detail(ctx, query.get("id", [""])[0])
                return self._send(200, detail) if detail else self._send(404, {"error": "unknown run"})
            if url.path == "/api/login-status":
                return self._send(200, login_status(ctx))
            if url.path == "/api/inspect":
                try:
                    return self._send(200, inspect_choice(ctx, query.get("id", [""])[0]))
                except LookupError as exc:
                    return self._send(404, {"error": str(exc)})
                except ValueError as exc:
                    return self._send(400, {"error": str(exc)})
            if url.path == "/api/crop":
                data = crop_file(ctx, query.get("path", [""])[0])
                return self._send(200, data, "image/jpeg") if data else self._send(404, {"error": "no such crop"})
            return self._send(404, {"error": "not found"})

        def do_POST(self):
            if not self._allowed_host():
                return self._send(403, {"error": "forbidden host"})
            if not self._authorized():
                return self._send(403, {"error": "missing token"})
            if self.path == "/api/upload":
                return self._upload()
            try:
                length = int(self.headers.get("Content-Length") or 0)
                body = json.loads(self.rfile.read(min(length, 65536)) or b"{}")
            except ValueError:
                return self._send(400, {"error": "bad JSON"})
            if self.path == "/api/run":
                try:
                    result = start_job(ctx, body.get("command", ""), body.get("params") or {})
                except ValueError as exc:
                    return self._send(400, {"error": str(exc)})
                return self._send(result.pop("status", 200), result)
            if self.path == "/api/stop":
                return self._send(200, stop_job(ctx))
            if self.path == "/api/input":
                result = send_input(ctx, str(body.get("text", "")))
                return self._send(result.pop("status", 200), result)
            if self.path == "/api/login-test":
                with ctx["lock"]:
                    job = ctx.get("job")
                    busy = job and job["proc"].poll() is None
                if busy:
                    return self._send(409, {"error": "Wait until the running command finishes."})
                return self._send(200, login_test(ctx, body.get("model") or ""))
            if self.path == "/api/open-terminal-login":
                result = open_terminal_login()
                return self._send(400 if "error" in result else 200, result)
            if self.path == "/api/reveal":
                result = reveal(ctx, body.get("path", ""), body.get("how", "reveal"))
                return self._send(result.pop("status", 200), result)
            return self._send(404, {"error": "not found"})

        def _upload(self):
            try:
                length = int(self.headers.get("Content-Length") or 0)
            except ValueError:
                length = -1
            if length <= 0 or length > UPLOAD_MAX_BYTES:
                self.close_connection = True
                return self._send(413 if length > 0 else 400,
                                  {"error": "The file is larger than 200 MB." if length > 0 else "No file received."})
            data, left = bytearray(), length
            while left > 0:
                chunk = self.rfile.read(min(left, 1 << 20))
                if not chunk:
                    break
                data += chunk
                left -= len(chunk)
            if left:
                return self._send(400, {"error": "The upload was cut off; try again."})
            try:
                result = save_upload(ctx, self.headers.get("X-Filename", ""), bytes(data))
            except ValueError as exc:
                return self._send(400, {"error": str(exc)})
            return self._send(200, result)

    return Handler


def make_context(config_path=None, root: Path = READER_DIR) -> dict:
    return {"cfg": load_config(config_path), "config_path": Path(config_path).resolve() if config_path else None,
            "root": root, "token": secrets.token_urlsafe(24), "lock": threading.Lock(), "job": None,
            "login": None}


def main(argv=None):
    configure_stdout()
    ap = argparse.ArgumentParser(prog="run_checker_web.sh", description="Histpun Checker web interface")
    ap.add_argument("--port", type=int, default=8766)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--config", default=None, help="Checker config JSON (defaults are in checker/config.py)")
    args = ap.parse_args(argv)
    ctx = make_context(args.config)
    server = ThreadingHTTPServer(("127.0.0.1", args.port), make_handler(ctx))
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    print(f"Histpun Checker is running at {url}  (only reachable from this computer)")
    print("Leave this window open while you use it; press Ctrl+C here to quit.")
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping...")
        stop_job(ctx)
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
