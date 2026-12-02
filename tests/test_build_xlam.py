from contextlib import redirect_stderr, redirect_stdout
from hashlib import sha256
from io import BytesIO, StringIO
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from scripts import build_xlam as xlam


class NativePackagingTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        self.template = root / "Excel-saved.xlam"
        self.output = root / "ABS.xlam"
        # An opaque stand-in for unit testing the packager, never loaded into Excel.
        self.parts = {
            xlam.CONTENT_TYPES: f"""
                <Types xmlns="{xlam.CONTENT_NS}">
                  <Default Extension="bin" ContentType="{xlam.VBA_TYPE}"/>
                  <Override PartName="/{xlam.WORKBOOK}" ContentType="{xlam.XLAM_TYPE}"/>
                </Types>
            """.strip().encode(),
            xlam.ROOT_RELS: self.root_rels(),
            xlam.WORKBOOK: f'<workbook xmlns="{xlam.SPREADSHEET_NS}"/>'.encode(),
            xlam.WORKBOOK_RELS: f"""
                <Relationships xmlns="{xlam.RELS_NS}">
                  <Relationship Id="rId1" Type="{xlam.VBA_REL}" Target="vbaProject.bin"/>
                </Relationships>
            """.strip().encode(),
            xlam.VBA_PROJECT: xlam.CFB_HEADER + b"Opaque payload for packaging checks only.",
            "xl/worksheets/sheet1.xml": b"<worksheet/>",
        }
        self.write_input()

    def root_rels(self, other=""):
        return f"""
            <Relationships xmlns="{xlam.RELS_NS}">
              <Relationship Id="rId1" Type="{xlam.OFFICE_REL}/officeDocument" Target="{xlam.WORKBOOK}"/>
              <!-- metadata that belongs to the underlying package -->
              {other}
            </Relationships>
        """.strip().encode()

    def write_input(self):
        with ZipFile(self.template, "w") as archive:
            for name, data in self.parts.items():
                archive.writestr(name, data)

    def run_builder(self, template, *args):
        return subprocess.run([
            sys.executable, str(xlam.ROOT / "scripts" / "build_xlam.py"),
            "--template", str(template), *args,
        ], check=False, capture_output=True, text=True)

    def test_build_and_rebuild_preserve_unrelated_parts_byte_for_byte(self):
        first = self.run_builder(self.template, "--output", str(self.output))
        self.assertEqual(first.returncode, 0, first.stderr)
        with ZipFile(self.output) as result:
            self.assertEqual(result.namelist(), sorted(result.namelist()))
            self.assertTrue(all(entry.date_time == (2000, 1, 1, 0, 0, 0) for entry in result.infolist()))
            for name, data in self.parts.items():
                if name not in {xlam.CONTENT_TYPES, xlam.ROOT_RELS}:
                    self.assertEqual(result.read(name), data)
            root = ET.fromstring(result.read(xlam.ROOT_RELS))
            rel = root.find(f".//*[@Type='{xlam.RIBBON_REL}']")
            self.assertEqual(rel.get("Target"), xlam.RIBBON)
            self.assertIn(b"metadata that belongs", result.read(xlam.ROOT_RELS))

        first_bytes = self.output.read_bytes()
        again = self.run_builder(self.output, "--output", str(self.output))
        self.assertEqual(again.returncode, 0, again.stderr)
        self.assertEqual(self.output.read_bytes(), first_bytes)
        check = self.run_builder(self.output, "--check")
        self.assertEqual(check.returncode, 0, check.stderr)
        self.assertEqual(self.output.read_bytes(), first_bytes)

    def test_non_add_in_base_cannot_replace_existing_output(self):
        self.output.write_bytes(b"existing file")
        self.parts[xlam.CONTENT_TYPES] = self.parts[xlam.CONTENT_TYPES].replace(
            xlam.XLAM_TYPE.encode(), b"application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        )
        self.write_input()
        result = self.run_builder(self.template, "--output", str(self.output))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Save the VBA workbook from Excel in Excel Add-In", result.stderr)
        self.assertEqual(self.output.read_bytes(), b"existing file")

    def test_different_ribbon_is_not_overwritten(self):
        self.parts[xlam.ROOT_RELS] = self.root_rels(
            f'<Relationship Id="rIdCustom" Type="{xlam.RIBBON_REL}" Target="customUI/different.xml"/>'
        )
        self.write_input()
        result = self.run_builder(self.template, "--output", str(self.output))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("already has a different RibbonX part", result.stderr)
        self.assertFalse(self.output.exists())

    def write_pin(self, digest, tag="v2026.12.9", asset="abs-xlsx-turbo-2026.12.9.xlam"):
        pin = self.output.with_name("template.json")
        pin.write_text(json.dumps({
            "tag": tag,
            "asset": asset,
            "sha256": digest,
        }), encoding="utf-8")
        return pin

    def test_default_build_reads_verified_public_template(self):
        content = self.template.read_bytes()
        pin = self.write_pin(sha256(content).hexdigest(), tag="vba-template-1", asset="ABS.xlam")
        with (patch.object(xlam, "DEFAULT_OUTPUT", self.output),
              patch.object(xlam, "TEMPLATE_PIN", pin),
              patch.object(sys, "argv", ["build_xlam.py"]),
              patch.object(xlam, "build_opener") as opener,
              redirect_stdout(StringIO())):
            opener.return_value.open.return_value = BytesIO(content)
            self.assertEqual(xlam.main(), 0)
            opener.return_value.open.assert_called_once_with(
                "https://github.com/abnershang/abs-xlsx-turbo/releases/download/"
                "vba-template-1/ABS.xlam",
                timeout=30,
            )
        self.assertEqual(xlam.load_parts(self.output)[xlam.VBA_PROJECT], self.parts[xlam.VBA_PROJECT])

    def test_wrong_pinned_digest_never_reads_archive_or_replaces_output(self):
        pin = self.write_pin("0" * 64)
        self.output.write_bytes(b"existing file")
        with (patch.object(xlam, "DEFAULT_OUTPUT", self.output),
              patch.object(xlam, "TEMPLATE_PIN", pin),
              patch.object(sys, "argv", ["build_xlam.py"]),
              patch.object(xlam, "build_opener") as opener,
              patch.object(xlam, "load_parts") as load_parts,
              redirect_stderr(StringIO()) as stderr):
            opener.return_value.open.return_value = BytesIO(self.template.read_bytes())
            self.assertEqual(xlam.main(), 1)
            load_parts.assert_not_called()
        self.assertIn("did not match its SHA-256", stderr.getvalue())
        self.assertEqual(self.output.read_bytes(), b"existing file")

    def test_default_check_uses_local_output_without_downloading(self):
        result = self.run_builder(self.template, "--output", str(self.output))
        self.assertEqual(result.returncode, 0, result.stderr)
        with (patch.object(xlam, "DEFAULT_OUTPUT", self.output),
              patch.object(sys, "argv", ["build_xlam.py", "--check"]),
              patch.object(xlam, "download_template") as download,
              redirect_stdout(StringIO())):
            self.assertEqual(xlam.main(), 0)
            download.assert_not_called()


if __name__ == "__main__":
    unittest.main()
