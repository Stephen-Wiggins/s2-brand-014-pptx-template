#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

PYTHON="${PYTHON:-}"
if [ -z "$PYTHON" ]; then
  if [ -x "$ROOT/.venv/bin/python" ]; then
    PYTHON="$ROOT/.venv/bin/python"
  else
    PYTHON="python3"
  fi
fi

echo "==> 1. Rebuild brand assets, PPTX/POTX/Guide, color_system.csv, and USAGE_GUIDE.md"
"$PYTHON" scripts/build_template.py

echo "==> 2. Ruff lint check"
"$PYTHON" -m ruff check scripts tests

echo "==> 3. Pytest contract suite"
"$PYTHON" -m pytest -v

echo "==> 4. OOXML strict schema & palette verification"
"$PYTHON" scripts/verify_ooxml.py

echo "==> 5. Production dependency license audit"
"$PYTHON" scripts/check_licenses.py --prod-from pyproject.toml

echo "==> 6. Render overview previews"
"$PYTHON" scripts/render_previews.py

rm -rf docs/screenshots/_tmp
echo "==> ALL LOCAL VERIFICATION CHECKS PASSED"
