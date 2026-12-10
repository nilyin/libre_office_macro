#!/usr/bin/env bash
#
# Regression test for embedded SVG figures.
#
# Builds DocExport.oxt from the current .bas sources, installs it into a
# temporary LibreOffice profile (or the shared context when running as root),
# converts tests/fixtures/svg_figures.fodt, and verifies that every extracted
# figure has an extension matching its content and that every generated
# Markdown image reference resolves.
#
# Usage:
#   bash tests/test_image_export.sh
#
# Requires LibreOffice (soffice/unopkg) in PATH and Python 3.

set -euo pipefail

repo_root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
fixture="$repo_root/tests/fixtures/svg_figures.fodt"

for tool in soffice unopkg python3 timeout; do
    if ! command -v "$tool" >/dev/null 2>&1; then
        echo "ERROR: required tool not found: $tool" >&2
        exit 1
    fi
done

if [ ! -f "$fixture" ]; then
    echo "ERROR: fixture not found: $fixture" >&2
    exit 1
fi

workdir="$(mktemp -d "${TMPDIR:-/tmp}/docexport-image-test.XXXXXX")"
cleanup() {
    rm -rf "$workdir"
}
trap cleanup EXIT

oxt="$workdir/DocExport.oxt"
work="$workdir/work"
mkdir -p "$work"

echo "Building $oxt"
python3 "$repo_root/create_oxt.py" --output "$oxt"

soffice_args=()
if [ "$(id -u)" -eq 0 ]; then
    echo "Running as root: installing the extension in the shared context"
    existing_extensions=$(unopkg list --shared 2>/dev/null | grep "^Identifier:" | \
        grep -i docexport | sed 's/^Identifier: //' || true)
    if [ -n "$existing_extensions" ]; then
        printf '%s\n' "$existing_extensions" | while IFS= read -r ext_id; do
            unopkg remove --shared "$ext_id" 2>/dev/null || true
        done
    fi
    soffice_program_dir=$(dirname "$(readlink -f "$(command -v soffice)")")
    shared_cache_dir="$soffice_program_dir/../share/uno_packages/cache"
    if [ -d "$shared_cache_dir" ]; then
        rm -rf "$shared_cache_dir"/* 2>/dev/null || true
    fi
    unopkg add --shared "$oxt"
else
    profile="$workdir/profile"
    mkdir -p "$profile"
    echo "Installing the extension into a temporary user profile"
    unopkg -env:UserInstallation="file://$profile" add "$oxt"
    soffice_args+=("-env:UserInstallation=file://$profile")
fi

cp "$fixture" "$work/svg_figures.fodt"

echo "Converting $work/svg_figures.fodt"
timeout 180 soffice "${soffice_args[@]}" \
    --headless --invisible --nologo --norestore \
    "macro:///DocExport.DocModel.ExportDir(\"$work\",1)"

sleep 3

python3 - "$work" <<'PY'
from pathlib import Path
from urllib.parse import unquote
import re
import sys

root = Path(sys.argv[1])
markdown_files = sorted(root.glob("*.md"))
if not markdown_files:
    raise SystemExit("ERROR: no Markdown output was generated")

images = sorted(Path(p) for p in root.glob("img_*/*") if Path(p).is_file())
if len(images) < 4:
    raise SystemExit(f"ERROR: expected at least 4 extracted figures, found {len(images)}")

for image in images:
    if image.suffix.lower() != ".svg":
        raise SystemExit(f"ERROR: expected a .svg figure, got {image}")
    data = image.read_bytes()
    head = data[:65536].lstrip()
    if not head.startswith(b"<"):
        raise SystemExit(f"ERROR: {image} does not contain SVG/XML data")
    if re.search(rb"<svg(?:\s|>)", head, re.IGNORECASE) is None:
        raise SystemExit(f"ERROR: {image} does not contain an <svg> element")

missing = []
checked = 0
for markdown in markdown_files:
    text = markdown.read_text(encoding="utf-8")
    references = re.findall(r'<img[^>]+src="([^"]+)"', text)
    references += re.findall(r"!\[[^\]]*\]\(([^)]+)\)", text)
    for reference in references:
        if reference.startswith(("http://", "https://", "data:")):
            continue
        target = Path(unquote(reference))
        if not target.is_absolute():
            target = markdown.parent / target
        checked += 1
        if not target.is_file():
            missing.append(f"{markdown.name} -> {reference}")

if missing:
    print("ERROR: broken Markdown image references:", file=sys.stderr)
    for item in missing:
        print(f"  {item}", file=sys.stderr)
    raise SystemExit(1)

print(f"Validated {len(images)} SVG figure(s) and {checked} Markdown reference(s)")
PY

echo "✅ Image export regression test passed"
