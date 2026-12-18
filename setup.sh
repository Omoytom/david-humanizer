#!/usr/bin/env bash
# One-time setup: virtual environment, dependencies and .env file.
set -e
cd "$(dirname "$0")"

python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip >/dev/null
pip install -r requirements.txt
mkdir -p samples drafts output

if [ ! -f .env ]; then
  cp .env.example .env
  echo "Created .env. Open it and paste in your ANTHROPIC_API_KEY."
fi

echo
echo "Done. Next steps:"
echo "  1. Paste your API key into .env"
echo "  2. Put your own writing in samples/  (.docx, .pdf, .txt, .md)"
echo "  3. Put documents to humanize in drafts/"
echo "  4. Run  ./run.sh  and follow the menu"
