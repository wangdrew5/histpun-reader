#!/usr/bin/env bash
# Histpun Checker web interface (see CHECKER.md): http://127.0.0.1:8766
set -euo pipefail
cd "$(dirname "$0")"
exec ./.venv/bin/python -m checker.web_app "$@"
