import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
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


if __name__ == "__main__":
    unittest.main()
