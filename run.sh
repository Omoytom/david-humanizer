#!/usr/bin/env bash
# Start humanizer. With no arguments it opens the guided menu.
# You can also pass files:  ./run.sh mydraft.docx
cd "$(dirname "$0")"
[ -f .venv/bin/activate ] && source .venv/bin/activate
python3 humanizer.py "$@"
