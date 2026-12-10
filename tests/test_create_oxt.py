#!/usr/bin/env python3
"""Tests for the DocExport.oxt packaging script."""

from __future__ import annotations

import io
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from xml.etree import ElementTree

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

import create_oxt  # noqa: E402

SCRIPT_NS = "{http://openoffice.org/2000/script}"


class CreateOxtTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tempdir = tempfile.TemporaryDirectory()
        cls.oxt_path = Path(cls.tempdir.name) / "DocExport.oxt"
        with redirect_stdout(io.StringIO()):
            create_oxt.create_oxt(cls.oxt_path)

    @classmethod
    def tearDownClass(cls):
        cls.tempdir.cleanup()

    def test_archive_contains_expected_layout(self):
        with zipfile.ZipFile(self.oxt_path) as archive:
            names = set(archive.namelist())

        self.assertIn("META-INF/manifest.xml", names)
        self.assertIn("DocExport/script.xlb", names)
        self.assertIn("DocExport/dialog.xlb", names)
        for bas_file in create_oxt.BAS_FILES:
            module = Path(bas_file).stem
            self.assertIn(f"DocExport/{module}.xba", names)

        self.assertFalse(any(name.startswith("Basic/") for name in names))

    def test_manifest_registers_basic_library(self):
        with zipfile.ZipFile(self.oxt_path) as archive:
            manifest = archive.read("META-INF/manifest.xml").decode("utf-8")

        self.assertIn('manifest:full-path="DocExport/"', manifest)
        self.assertIn(
            'manifest:media-type="application/vnd.sun.star.basic-library"',
            manifest,
        )

    def test_modules_are_valid_xml_and_match_sources(self):
        with zipfile.ZipFile(self.oxt_path) as archive:
            for bas_file in create_oxt.BAS_FILES:
                module = Path(bas_file).stem
                root = ElementTree.fromstring(
                    archive.read(f"DocExport/{module}.xba")
                )
                self.assertEqual(root.get(SCRIPT_NS + "name"), module)
                self.assertEqual(root.get(SCRIPT_NS + "language"), "StarBasic")
                self.assertEqual(root.get(SCRIPT_NS + "moduleType"), "normal")

                source = (REPO_ROOT / bas_file).read_text(encoding="utf-8")
                source = source.lstrip("\ufeff")
                self.assertEqual(root.text, source)

    def test_script_xlb_lists_all_modules(self):
        with zipfile.ZipFile(self.oxt_path) as archive:
            root = ElementTree.fromstring(archive.read("DocExport/script.xlb"))

        library_ns = "{http://openoffice.org/2000/library}"
        listed = {
            element.get(library_ns + "name")
            for element in root.findall(library_ns + "element")
        }
        expected = {Path(bas_file).stem for bas_file in create_oxt.BAS_FILES}
        self.assertEqual(listed, expected)


if __name__ == "__main__":
    unittest.main()
