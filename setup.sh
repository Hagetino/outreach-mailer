#!/bin/sh
# One-time setup: a private Python environment with Playwright and its Chromium.
set -e
cd "$(dirname "$0")"
command -v python3 >/dev/null || { echo "Install Python 3.10 or newer first: https://www.python.org/downloads/"; exit 1; }
python3 -m venv .venv
.venv/bin/pip install -q --upgrade pip
.venv/bin/pip install -q -r requirements.txt
.venv/bin/python -m playwright install chromium
mkdir -p campaigns
echo ""
echo "Done. Next:"
echo "  ./outreach crm login      connect the club CRM (once)"
echo "  ./outreach --help         everything else"
