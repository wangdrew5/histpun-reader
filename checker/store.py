"""The Checker's own cache. It shares nothing with the Reader's
field_cache.json, progress files or resize cache.

Every saved model reply is keyed by a hash of EVERYTHING it depends on:
the pass, the prompt version, the model and effort, the image's SHA-256,
the fields, the crop boxes, and (for adjudications) the spreadsheet value
being judged. So a re-photographed scan, a new prompt, another model, or an
edited spreadsheet cell simply misses the cache, and only the affected
replies are requested again. Verdicts themselves are never cached: they
are recomputed from the current spreadsheet on every run.

Each reply is written atomically as soon as it arrives, so an interrupted
run loses at most the call in flight.
"""
import hashlib
import json
from pathlib import Path

from common import atomic_write_text, now_iso


def key_for(*parts) -> str:
    return hashlib.sha256(json.dumps(parts, sort_keys=True, default=str).encode()).hexdigest()[:24]


class Store:
    def __init__(self, cache_dir):
        self.root = Path(cache_dir)

    def _path(self, kind: str, key: str) -> Path:
        return self.root / kind / f"{key}.json"

    def get(self, kind: str, key: str):
        p = self._path(kind, key)
        if p.is_file():
            try:
                return json.loads(p.read_text())
            except (OSError, json.JSONDecodeError):
                return None  # a damaged entry is just a miss
        return None

    def has(self, kind: str, key: str) -> bool:
        return self._path(kind, key).is_file()

    def put(self, kind: str, key: str, data: dict):
        p = self._path(kind, key)
        p.parent.mkdir(parents=True, exist_ok=True)
        atomic_write_text(p, json.dumps(data, indent=1, ensure_ascii=False, default=str))

    def log_call(self, entry: dict):
        self.root.mkdir(parents=True, exist_ok=True)
        entry = {"time": now_iso(), **entry}
        with open(self.root / "calls.jsonl", "a", encoding="utf-8") as f:
            f.write(json.dumps(entry, ensure_ascii=False, default=str) + "\n")

    def load_state(self) -> dict:
        p = self.root / "state.json"
        if p.is_file():
            try:
                return json.loads(p.read_text())
            except (OSError, json.JSONDecodeError):
                return {}
        return {}

    def save_state(self, state: dict):
        self.root.mkdir(parents=True, exist_ok=True)
        atomic_write_text(self.root / "state.json", json.dumps(state, indent=1, ensure_ascii=False, default=str))
