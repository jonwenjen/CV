#!/usr/bin/env bash
# Rebuild every generated output from data/resume.json.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

python3 tools/build_linkedin.py
python3 tools/build_site_data.py
python3 tools/build_docx.py
python3 tools/build_pptx.py

echo "All outputs rebuilt."
