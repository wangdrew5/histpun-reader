"""Histpun Checker: audits a transcription spreadsheet against the original
register scans and colors cells BLUE / YELLOW / RED (and ORANGE for swapped rows) in a copy.

It reuses the Reader's infrastructure from ../scripts (the streaming
`claude` CLI call, image hashing, atomic file writes, image ordering) but
none of its readings, caches, progress files, row mappings or prompts.
See CHECKER.md.
"""
import sys
from pathlib import Path

PACKAGE_DIR = Path(__file__).resolve().parent
READER_DIR = PACKAGE_DIR.parent
SCRIPTS_DIR = READER_DIR / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
