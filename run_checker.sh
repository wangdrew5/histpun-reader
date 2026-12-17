#!/usr/bin/env bash
# Histpun Checker (see CHECKER.md). Uses the claude CLI with your subscription login; no direct API calls.
set -euo pipefail
cd "$(dirname "$0")"
exec ./.venv/bin/python -m checker "$@"
