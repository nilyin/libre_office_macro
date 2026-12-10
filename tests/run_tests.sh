#!/usr/bin/env bash
#
# Run the DocExport test suite.
#
# Usage:
#   bash tests/run_tests.sh
#
# The image export test requires LibreOffice (soffice/unopkg) in PATH.

set -euo pipefail

repo_root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"

echo "=== Unit tests: extension packaging ==="
python3 -m unittest discover -s "$repo_root/tests" -v

echo
echo "=== Regression test: embedded SVG export ==="
bash "$repo_root/tests/test_image_export.sh"

echo
echo "✅ All DocExport tests passed"
