#!/bin/sh
# One-time setup: a private Python environment with Playwright and its Chromium.
set -e
cd "$(dirname "$0")"
python3 -m venv .venv
.venv/bin/pip install -q --upgrade pip
.venv/bin/pip install -q -r requirements.txt
.venv/bin/python -m playwright install chromium
echo "Done. Run: .venv/bin/python outreach.py --help"
