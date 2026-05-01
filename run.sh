#!/usr/bin/env bash
# YouTube Playlist Exporter - macOS / Linux launcher
set -e
cd "$(dirname "$0")"

if [ ! -x ".venv/bin/python" ]; then
    echo "First-time setup: creating virtual environment..."
    python3 -m venv .venv
    .venv/bin/pip install --upgrade pip >/dev/null
    .venv/bin/pip install -r requirements.txt
fi

.venv/bin/python playlist_export.py "$@"
