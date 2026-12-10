#!/usr/bin/env python3
"""Package the LibreOffice Basic macros into the DocExport.oxt extension.

The extension layout matches the format LibreOffice writes when a Basic
library is deployed as an extension:

    DocExport/
        script.xlb
        dialog.xlb
        <Module>.xba
    META-INF/
        manifest.xml

Each ``.bas`` source is embedded as the text content of a
``script:module`` element, so XML-sensitive characters must be escaped.
"""

from __future__ import annotations

import argparse
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

# --- Configuration ---
OXT_FILENAME = "DocExport.oxt"
LIBRARY_NAME = "DocExport"

# Order is preserved in script.xlb.
BAS_FILES = [
    "DocModel.bas",
    "DocView.bas",
    "ViewHfm.bas",
    "ViewHtml.bas",
    "Utils.bas",
    "mMath.bas",
    "vLatex.bas",
]

PROJECT_ROOT = Path(__file__).resolve().parent


def _write_text(path: Path, content: str, newline: str = "\n") -> None:
    """Write text with explicit line endings, independent of the platform."""
    with path.open("w", encoding="utf-8", newline=newline) as handle:
        handle.write(content)


def _module_xml(module_name: str, bas_content: str) -> str:
    """Wrap Basic source in the XML form used by LibreOffice .xba files."""
    bas_content = bas_content.lstrip("\ufeff")
    escaped = escape(bas_content, {'"': "&quot;", "'": "&apos;"})
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n'
        f'<script:module xmlns:script="http://openoffice.org/2000/script" '
        f'script:name="{module_name}" script:language="StarBasic" '
        f'script:moduleType="normal">{escaped}</script:module>\n'
    )


def _script_xlb(module_names: list[str]) -> str:
    elements = "".join(
        f' <library:element library:name="{module_name}"/>\n'
        for module_name in module_names
    )
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">\n'
        f'<library:library xmlns:library="http://openoffice.org/2000/library" '
        f'library:name="{LIBRARY_NAME}" library:readonly="false" '
        f'library:passwordprotected="false">\n'
        f"{elements}"
        "</library:library>\n"
    )


def _dialog_xlb() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">\n'
        f'<library:library xmlns:library="http://openoffice.org/2000/library" '
        f'library:name="{LIBRARY_NAME}" library:readonly="false" '
        f'library:passwordprotected="false"/>\n'
    )


def _manifest_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        "<manifest:manifest>\n"
        f' <manifest:file-entry manifest:full-path="{LIBRARY_NAME}/" '
        'manifest:media-type="application/vnd.sun.star.basic-library"/>\n'
        "</manifest:manifest>\n"
    )


def create_oxt(output_path: Path | None = None) -> Path:
    """Build DocExport.oxt from the .bas sources in the project root."""
    missing = [name for name in BAS_FILES if not (PROJECT_ROOT / name).is_file()]
    if missing:
        raise SystemExit(
            "Error: required source file(s) not found: " + ", ".join(missing)
        )

    output_path = Path(output_path) if output_path else PROJECT_ROOT / OXT_FILENAME
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as temp_dir:
        temp = Path(temp_dir)
        library_dir = temp / LIBRARY_NAME
        meta_inf_dir = temp / "META-INF"
        library_dir.mkdir(parents=True)
        meta_inf_dir.mkdir(parents=True)

        module_names = []
        for bas_file in BAS_FILES:
            module_name = Path(bas_file).stem
            module_names.append(module_name)
            source = (PROJECT_ROOT / bas_file).read_text(encoding="utf-8")
            _write_text(library_dir / f"{module_name}.xba", _module_xml(module_name, source))
            print(f"Packaged {bas_file} into {LIBRARY_NAME}/{module_name}.xba")

        _write_text(library_dir / "script.xlb", _script_xlb(module_names))
        _write_text(library_dir / "dialog.xlb", _dialog_xlb())
        _write_text(meta_inf_dir / "manifest.xml", _manifest_xml())

        if output_path.exists():
            output_path.unlink()

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as archive:
            for path in sorted(temp.rglob("*")):
                if path.is_file():
                    archive.write(path, path.relative_to(temp).as_posix())

    print(f"\nSuccessfully created extension: {output_path}")
    return output_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--output",
        type=Path,
        default=PROJECT_ROOT / OXT_FILENAME,
        help=f"output path (default: {OXT_FILENAME} in the project root)",
    )
    args = parser.parse_args(argv)
    create_oxt(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
