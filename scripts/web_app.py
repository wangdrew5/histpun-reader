#!/usr/bin/env python3
"""
Local web interface for the whole pipeline: http://127.0.0.1:8765

It only SHOWS state (field cache, progress files, exports) and RUNS the
existing launchers -- the same commands you'd type -- so every safety check
stays inside those scripts. Nothing here reads images with Claude or writes
to a workbook itself.

Safety of the page itself:
- listens on 127.0.0.1 only, and rejects requests whose Host isn't this
  machine (blocks DNS-rebinding);
- every /api call needs a random token that is only embedded in the page
  this server serves (blocks other websites from triggering commands);
- only a fixed list of commands, with validated arguments, no shell;
- one command at a time; the crime pipeline's "continue anyway? [y/N]" is
  never answered for you -- the page must send an explicit confirmation.

Usage:
    ./run_web.sh               # opens the browser
    ./run_web.sh --port 9000 --no-browser
"""
import argparse
import json
import os
import re
import secrets
import signal
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from common import (SCRIPTS_DIR, configure_stdout, field_cache_path, list_images, load_config, load_progress,
                    natural_key, page_half)
from card_workbook import CARD_HEADINGS
from field_export import WORKBOOK_FIELDS, WORKBOOK_HEADINGS, pair_pages
from field_tracker import (CARD, CARD_FIELDS, DONE, ERROR, HALF_FIELDS, IN_PROGRESS, TrackerError, load_tracker,
                           moved_record, skip_reason)

ROOT = SCRIPTS_DIR.parent
WEB_DIR = ROOT / "web"
STATIC = {"/": ("index.html", "text/html; charset=utf-8"),
          "/app.css": ("app.css", "text/css; charset=utf-8"),
          "/app.js": ("app.js", "application/javascript; charset=utf-8")}
NAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9 ._()-]{0,120}$")
OUT_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9 ._()-]{0,120}\.xlsx$")

# id -> launcher and which options it accepts. Order = order shown on the page.
COMMANDS = {
    "read": {"config": "both", "launcher": "run_new_workbook.sh", "fixed_args": ["--read-missing"],
             "options": ["fields", "images", "out"], "uses_claude": True, "primary": True,
             "title": "Read the checked columns",
             "what": "Reads the ticked columns on the picked scans (only what isn't saved yet), then rebuilds the "
                     "new workbook from everything saved."},
    "crime": {"config": "right", "launcher": "run_batch.sh", "options": ["only", "limit"], "uses_claude": True,
              "title": "Offence / Parish / Residence → old workbook",
              "what": "Reads right halves (images/) and appends to the old convict workbook."},
    "complexion": {"config": "left", "launcher": "run_complexion_batch.sh", "options": ["only", "limit"], "uses_claude": True,
                   "title": "Race → old workbook",
                   "what": "Reads left halves and fills the Race column of the old workbook, after alignment checks."},
    "complexion_export": {"config": "left", "launcher": "run_complexion_export.sh", "options": ["only", "limit", "out"],
                          "uses_claude": True, "title": "Complexion export",
                          "what": "Race readings into complexion_export.xlsx (Image, Complexion)."},
    "age_birthplace": {"config": "left", "launcher": "run_age_birthplace_export.sh", "options": ["only", "limit", "out"],
                       "uses_claude": True, "title": "Age & Birthplace export",
                       "what": "Reads only missing Age/Birthplace fields; writes age_birthplace_export.xlsx."},
    "conviction": {"config": "right", "launcher": "run_conviction_export.sh", "options": ["only", "limit", "out"],
                   "uses_claude": True, "title": "Conviction export",
                   "what": "Occupation, Time of Conviction, When Received → conviction_export.xlsx."},
    "new_workbook": {"config": "both", "launcher": "run_new_workbook.sh", "options": ["out", "read_missing", "only", "limit"],
                     "uses_claude": False, "title": "Build new workbook",
                     "what": "A fresh workbook from saved readings, one row per person. Never touches the old one. "
                             "Tick “read missing fields” to read what isn't saved yet first (uses Claude)."},
    # Single-page cards: run from the Cards tab, so not listed under "Other commands".
    "cards_read": {"config": "cards", "launcher": "run_cards.sh", "fixed_args": ["--read-missing"],
                   "options": ["images", "out"], "uses_claude": True, "hidden": True, "title": "Read cards",
                   "what": "Reads the picked cards (only fields not saved yet), then rebuilds card_records.xlsx."},
    "cards_build": {"config": "cards", "launcher": "run_cards.sh", "options": ["out"], "uses_claude": False,
                    "hidden": True, "title": "Build card workbook",
                    "what": "Rebuilds card_records.xlsx from saved card readings only."},
    "migration_apply": {"config": "both", "launcher": "run_tracking_migration.sh", "options": [], "fixed_args": ["--apply"],
                        "uses_claude": False, "title": "Apply migration", "hidden": True,
                        "what": "Writes field_cache.json from the old progress files (backed up first)."},
}

FIELD_LABELS = dict(zip(WORKBOOK_FIELDS, WORKBOOK_HEADINGS))
CARD_OUTPUT = "card_records.xlsx"


# --- reading state ---------------------------------------------------------------

def field_state(rec, field):
    """Compact state for one cell of the status grid."""
    if rec is None:
        return {"s": "missing"}
    entry = rec["fields"][field]
    status = entry["status"]
    if status == DONE:
        rows = entry.get("rows", [])
        review = sum(r["status"] == "review" for r in rows)
        return {"s": "review" if review else "done", "n": len(rows), "r": review}
    if status == ERROR:
        return {"s": "error", "m": entry.get("message", "")[:400]}
    if status == IN_PROGRESS:
        return {"s": "in_progress"}
    if entry.get("message"):
        return {"s": status, "m": entry["message"][:400]}
    return {"s": status}


def card_images(ctx) -> list:
    cfg = ctx.get("cards_cfg")
    folder = Path(cfg["images_folder"]) if cfg else None
    return list_images(folder, CARD) if folder and folder.is_dir() else []


def card_cache(ctx) -> Path:
    return Path(ctx["cards_cfg"].get("field_cache_file") or ROOT / "card_cache.json")


def build_card_status(ctx, needs: list) -> dict:
    """The Cards tab: one row per single-page card scan. Appends card errors
    to needs."""
    cfg = ctx.get("cards_cfg")
    fields = [{"id": f, "label": CARD_HEADINGS[f]} for f in CARD_FIELDS]
    if not cfg:
        return {"configured": False, "fields": fields, "cards": []}
    folder = Path(cfg["images_folder"])
    try:
        tracker, cache_error = load_tracker(card_cache(ctx)), None
    except (TrackerError, ValueError) as exc:
        tracker, cache_error = {"images": {}}, str(exc)
    cards, totals = [], {"done": 0, "review": 0, "error": 0, "total": 0, "complete": 0, "skipped": 0}
    for p in card_images(ctx):
        rec = tracker["images"].get(str(p.resolve()))
        if rec is not None and rec.get("half") != CARD:
            rec = None
        skipped = skip_reason(rec) if rec else None
        if skipped and not any(rec["fields"][f]["status"] == DONE for f in CARD_FIELDS):
            totals["skipped"] += 1   # not a card front: left out of the field counts
            cards.append({"name": p.name, "key": str(p.resolve()), "skipped": skipped,
                          "cells": {f: field_state(rec, f) for f in CARD_FIELDS}})
            continue
        cells = {}
        for f in CARD_FIELDS:
            state = field_state(rec, f) if rec else {"s": "pending"}
            cells[f] = state
            totals["total"] += 1
            if state["s"] in ("done", "review"):
                totals["done"] += 1
                totals["review"] += state["s"] == "review"
            if state["s"] == "error":
                totals["error"] += 1
                needs.append({"kind": "card_error", "image": p.name, "field": CARD_HEADINGS[f], "text": state["m"]})
        totals["complete"] += all(c["s"] in ("done", "review") for c in cells.values())
        cards.append({"name": p.name, "key": str(p.resolve()) if rec else None, "cells": cells})
    out = ROOT / CARD_OUTPUT
    return {"configured": True, "folder": str(folder), "folder_exists": folder.is_dir(), "cache_error": cache_error,
            "fields": fields, "cards": cards, "totals": totals,
            "output": {"file": out.name, "exists": out.is_file(),
                       "modified": time.strftime("%b %d, %H:%M", time.localtime(out.stat().st_mtime))
                       if out.is_file() else None}}


def build_status(ctx) -> dict:
    """Everything the page shows, from the files only (no image hashing,
    no Claude): as of the last command that ran."""
    right_cfg, left_cfg = ctx["right_cfg"], ctx["left_cfg"]
    tracker_path = field_cache_path(right_cfg)
    try:
        tracker = load_tracker(tracker_path)
        tracker_error = None
    except (TrackerError, ValueError) as exc:
        tracker, tracker_error = {"images": {}}, str(exc)
    crime_progress = load_progress(Path(right_cfg["progress_file"]))
    comp_progress = load_progress(Path(left_cfg["progress_file"]))
    folders = {"left": Path(left_cfg["images_folder"]), "right": Path(right_cfg["images_folder"])}
    images = {h: (list_images(f, h) if f.is_dir() else []) for h, f in folders.items()}

    def rec(p):
        if not p:
            return None
        r = tracker["images"].get(str(p.resolve()))
        if r is None:      # a scan moved from another folder: shown as before; the next command moves its record
            moved = moved_record(tracker, p, page_half(p))
            r = moved[1] if moved else None
        return r

    pages, totals = [], {"fields_done": 0, "fields_review": 0, "fields_error": 0, "fields_total": 0}
    needs = []
    for left, right, problem in pair_pages(images["left"], images["right"]):
        lrec, rrec = rec(left), rec(right)
        cells = {}
        for f in WORKBOOK_FIELDS:
            half = "left" if f in HALF_FIELDS["left"] else "right"
            img, r = (left, lrec) if half == "left" else (right, rrec)
            if img is None:
                cells[f] = {"s": "no_image"}
                continue
            state = field_state(r, f) if r else {"s": "pending"}
            cells[f] = state
            totals["fields_total"] += 1
            if state["s"] in ("done", "review"):
                totals["fields_done"] += 1
                totals["fields_review"] += state["s"] == "review"
            if state["s"] == "error":
                totals["fields_error"] += 1
                needs.append({"kind": "field_error", "image": img.name, "field": FIELD_LABELS[f],
                              "text": state["m"]})
        counts = {"left": lrec and lrec["row_count"], "right": rrec and rrec["row_count"]}
        if problem is None and None not in counts.values() and counts["left"] != counts["right"]:
            problem = f"row counts disagree: left {counts['left']}, right {counts['right']}"
            needs.append({"kind": "page_mismatch", "image": f"{left.name} / {right.name}", "text": problem})
        pages.append({
            "left": left.name if left else None, "right": right.name if right else None,
            "left_key": str(left.resolve()) if left and lrec else None,
            "right_key": str(right.resolve()) if right and rrec else None,
            "rows": counts["left"] or counts["right"], "problem": problem, "cells": cells,
            "old_workbook": {
                "crime": crime_progress.get(right.name, {}).get("status") if right else None,
                "race": comp_progress.get(left.name, {}).get("status") if left else None,
            },
        })

    for name, entry in crime_progress.items():
        if entry.get("status") in ("error", "in_progress"):
            needs.append({"kind": f"crime_{entry['status']}", "image": name,
                          "text": entry.get("message") or "left in progress by a run that didn't finish "
                                                           "(check the end of the old workbook)"})
    for name, entry in comp_progress.items():
        if isinstance(entry, dict) and entry.get("status") in ("error", "conflict", "misaligned", "in_progress"):
            needs.append({"kind": f"complexion_{entry['status']}", "image": name,
                          "text": entry.get("message") or (
                              f"{len(entry.get('conflicts', []))} Race cell(s) disagree with the reading"
                              if entry["status"] == "conflict" else "will resume on the next run")})

    outputs = []
    for label, path in [("Old convict workbook", Path(right_cfg["workbook_path"])),
                        ("New workbook", ROOT / "convict_records_new.xlsx"),
                        ("Complexion export", ROOT / "complexion_export.xlsx"),
                        ("Age & Birthplace export", ROOT / "age_birthplace_export.xlsx"),
                        ("Conviction export", ROOT / "conviction_export.xlsx"),
                        ("Card records", ROOT / CARD_OUTPUT)]:
        outputs.append({"label": label, "file": path.name, "exists": path.is_file(),
                        "modified": time.strftime("%b %d, %H:%M", time.localtime(path.stat().st_mtime))
                        if path.is_file() else None})

    return {
        "cache_exists": tracker_path.is_file(), "cache_error": tracker_error,
        "images": {h: len(v) for h, v in images.items()},
        "fields": [{"id": f, "label": FIELD_LABELS[f], "half": "left" if f in HALF_FIELDS["left"] else "right"}
                   for f in WORKBOOK_FIELDS],
        "pages": pages, "totals": totals, "needs": needs, "outputs": outputs,
        "cards": build_card_status(ctx, needs),
        "old_workbook": {"crime_done": sum(e.get("status") == "done" for e in crime_progress.values()),
                         "race_done": sum(isinstance(e, dict) and e.get("status") == "done"
                                          for e in comp_progress.values())},
        "stuck_crime": sorted(n for n, e in crime_progress.items() if e.get("status") == "in_progress"),
        "commands": [{"id": k, "primary": bool(v.get("primary")),
                      **{x: v[x] for x in ("title", "what", "options", "uses_claude")}}
                     for k, v in COMMANDS.items() if not v.get("hidden")],
        "job": job_summary(ctx),
    }


def image_detail(ctx, key: str, kind: str = ""):
    if kind == "card":
        if not ctx.get("cards_cfg"):
            return None
        tracker, field_ids, labels = load_tracker(card_cache(ctx)), CARD_FIELDS, CARD_HEADINGS
    else:
        tracker, field_ids, labels = load_tracker(field_cache_path(ctx["right_cfg"])), WORKBOOK_FIELDS, FIELD_LABELS
    rec = tracker["images"].get(key)
    if rec is None or (rec.get("half") == CARD) != (kind == "card"):
        return None
    fields = {}
    for f in field_ids:
        entry = rec["fields"][f]
        if entry["status"] == "not_on_page":
            continue
        fields[f] = {"label": labels[f], "status": entry["status"], "rows": entry.get("rows", []),
                     "message": entry.get("message"), "source": entry.get("source"),
                     "updated": entry.get("updated")}
    return {"name": rec["name"], "half": rec["half"], "row_count": rec["row_count"],
            "superseded": len(rec.get("superseded", [])), "fields": fields}


# --- running commands ----------------------------------------------------------------

def build_argv(ctx, command: str, params: dict) -> list:
    """Validated argv for an allowed command; raises ValueError otherwise."""
    spec = ctx["commands"].get(command)
    if spec is None:
        raise ValueError(f"unknown command {command!r}")
    argv = [str(ctx["root"] / spec["launcher"]), *spec.get("fixed_args", [])]
    # Always run against the same config files this page is showing.
    if spec["config"] == "both":
        argv += ["--config", str(ctx["config_paths"]["right"]), "--complexion-config", str(ctx["config_paths"]["left"])]
    elif spec["config"] == "cards":
        if not ctx.get("cards_cfg"):
            raise ValueError("no card config (config_cards.json) was given to this page")
        argv += ["--config", str(ctx["config_paths"]["cards"])]
    else:
        argv += ["--config", str(ctx["config_paths"][spec["config"]])]
    allowed = set(spec["options"])
    unknown = set(k for k, v in params.items() if v not in (None, "", False)) - allowed - {"confirm"}
    if unknown:
        raise ValueError(f"{command} doesn't take {', '.join(sorted(unknown))}")
    only = (params.get("only") or "").strip()
    if only:
        if not NAME_RE.match(only):
            raise ValueError("--only must be a plain file name like 101.jpg")
        argv += ["--only", only]
    limit = params.get("limit")
    if limit not in (None, ""):
        try:
            limit = int(limit)
        except (TypeError, ValueError):
            raise ValueError("--limit must be a whole number") from None
        if limit < 1:
            raise ValueError("--limit must be at least 1")
        argv += ["--limit", str(limit)]
    out = (params.get("out") or "").strip()
    if out:
        if not OUT_RE.match(out):
            raise ValueError("output must be a plain file name ending in .xlsx (it's saved in the project folder)")
        if out == Path(ctx["right_cfg"]["workbook_path"]).name:
            raise ValueError("that's the old convict workbook's name -- pick a new file name")
        argv += ["--out", str(ctx["root"] / out)]
    if params.get("read_missing"):
        argv.append("--read-missing")
    fields = params.get("fields") or []
    if fields:
        if not isinstance(fields, list) or any(f not in WORKBOOK_FIELDS for f in fields):
            raise ValueError("unknown column")
        argv += ["--fields", ",".join(f for f in WORKBOOK_FIELDS if f in fields)]
    images = params.get("images") or []
    if images:
        if not isinstance(images, list):
            raise ValueError("images must be a list of scan names")
        known = {p.name for p in card_images(ctx)} if spec["config"] == "cards" else scan_names(ctx)
        for name in images:
            if not isinstance(name, str) or not NAME_RE.match(name) or name not in known:
                raise ValueError(f"{name!r} isn't one of the scans")
        argv += ["--images", ",".join(sorted(set(images), key=lambda n: natural_key(Path(n))))]
    if command == "read" and not (fields and images):
        raise ValueError("tick at least one column and pick at least one scan")
    if command == "cards_read" and not images:
        raise ValueError("pick at least one card")
    return argv


def scan_names(ctx) -> set:
    out = set()
    for cfg, half in ((ctx["left_cfg"], "left"), (ctx["right_cfg"], "right")):
        folder = Path(cfg["images_folder"])
        if folder.is_dir():
            out |= {p.name for p in list_images(folder, half)}
    return out


def start_job(ctx, command: str, params: dict) -> dict:
    with ctx["lock"]:
        job = ctx.get("job")
        if job and job["proc"].poll() is None:
            return {"error": "Another command is still running. Wait for it or stop it first.", "status": 409}
        argv = build_argv(ctx, command, params)
        stdin_text = None
        if command == "crime":
            stuck = sorted(n for n, e in load_progress(Path(ctx["right_cfg"]["progress_file"])).items()
                           if e.get("status") == "in_progress")
            if stuck and not params.get("confirm"):
                return {"error": "needs_confirmation", "stuck": stuck, "status": 409}
            if stuck:
                stdin_text = "y\n"  # only after the person explicitly confirmed on the page
        if command == "migration_apply" and not params.get("confirm"):
            return {"error": "needs_confirmation", "status": 409}
        env = dict(os.environ, PYTHONUNBUFFERED="1")
        proc = subprocess.Popen(argv, cwd=ctx["root"], stdin=subprocess.PIPE if stdin_text else subprocess.DEVNULL,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1,
                                env=env, start_new_session=True)
        if stdin_text:
            proc.stdin.write(stdin_text)
            proc.stdin.close()
        job = {"id": secrets.token_hex(4), "command": command, "title": ctx["commands"][command]["title"],
               "argv": [Path(argv[0]).name, *argv[1:]], "proc": proc, "lines": [], "started": time.time(),
               "stopped": False}
        ctx["job"] = job

    def pump():
        for line in proc.stdout:
            job["lines"].append(line.rstrip("\n"))
        proc.wait()
    threading.Thread(target=pump, daemon=True).start()
    return {"job": job_summary(ctx)}


def stop_job(ctx) -> dict:
    """Ctrl+C for the running command: the scripts clean up on
    KeyboardInterrupt (and stop their own Claude calls)."""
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
    state = "running" if code is None else ("stopped" if job["stopped"] else ("finished" if code == 0 else "failed"))
    return {"id": job["id"], "command": job["command"], "title": job["title"], "argv": " ".join(job["argv"]),
            "state": state, "code": code, "elapsed": round(time.time() - job["started"]),
            "lines": job["lines"][since:], "total": len(job["lines"])}


def migration_preview(ctx) -> dict:
    out = subprocess.run([str(ctx["root"] / "run_tracking_migration.sh"), "--json",
                          "--config", str(ctx["config_paths"]["right"]),
                          "--complexion-config", str(ctx["config_paths"]["left"])], cwd=ctx["root"],
                         capture_output=True, text=True, timeout=600)
    if out.returncode != 0:
        return {"error": (out.stderr or out.stdout).strip()[-2000:]}
    try:
        return json.loads(out.stdout)
    except ValueError:
        return {"error": "The migration preview didn't return readable results: " + out.stdout.strip()[-1000:]}


# --- HTTP ------------------------------------------------------------------------------

def make_handler(ctx):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def _send(self, code, body, ctype="application/json; charset=utf-8"):
            data = body if isinstance(body, bytes) else json.dumps(body).encode()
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

        def _authorized(self):
            return secrets.compare_digest(self.headers.get("X-Token", ""), ctx["token"])

        def do_GET(self):
            if not self._allowed_host():
                return self._send(403, {"error": "forbidden host"})
            url = urlparse(self.path)
            if url.path in STATIC:
                name, ctype = STATIC[url.path]
                body = (WEB_DIR / name).read_bytes()
                if name == "index.html":
                    body = body.replace(b"__TOKEN__", ctx["token"].encode())
                return self._send(200, body, ctype)
            if not url.path.startswith("/api/"):
                return self._send(404, {"error": "not found"})
            if not self._authorized():
                return self._send(403, {"error": "missing token"})
            query = parse_qs(url.query)
            if url.path == "/api/status":
                return self._send(200, build_status(ctx))
            if url.path == "/api/job":
                return self._send(200, {"job": job_summary(ctx, int(query.get("since", ["0"])[0] or 0))})
            if url.path == "/api/image":
                detail = image_detail(ctx, query.get("key", [""])[0], query.get("kind", [""])[0])
                return self._send(200, detail) if detail else self._send(404, {"error": "unknown image"})
            if url.path == "/api/migration-preview":
                return self._send(200, migration_preview(ctx))
            return self._send(404, {"error": "not found"})

        def do_POST(self):
            if not self._allowed_host():
                return self._send(403, {"error": "forbidden host"})
            if not self._authorized():
                return self._send(403, {"error": "missing token"})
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
            return self._send(404, {"error": "not found"})

    return Handler


def make_context(config: Path, complexion_config: Path, root: Path = ROOT, commands=None,
                 cards_config: Path = None) -> dict:
    """cards_config: the single-page card config; without one the Cards tab
    says so and its commands are refused."""
    cards_cfg = load_config(cards_config) if cards_config and Path(cards_config).is_file() else None
    return {"right_cfg": load_config(config), "left_cfg": load_config(complexion_config), "root": root,
            "cards_cfg": cards_cfg,
            "config_paths": {"right": Path(config).resolve(), "left": Path(complexion_config).resolve(),
                             "cards": Path(cards_config).resolve() if cards_cfg else None},
            "commands": commands or COMMANDS, "token": secrets.token_urlsafe(24), "lock": threading.Lock(),
            "job": None}


def main():
    configure_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--config", default=str(SCRIPTS_DIR / "config.json"))
    ap.add_argument("--complexion-config", default=str(SCRIPTS_DIR / "config_complexion.json"))
    ap.add_argument("--cards-config", default=str(SCRIPTS_DIR / "config_cards.json"),
                    help="single-page card scans (Cards tab)")
    args = ap.parse_args()

    ctx = make_context(Path(args.config), Path(args.complexion_config), cards_config=Path(args.cards_config))
    server = ThreadingHTTPServer(("127.0.0.1", args.port), make_handler(ctx))
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    print(f"Histpun Reader is running at {url}  (only reachable from this computer)")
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
