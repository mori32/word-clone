"""Check the generated DOCX independently of the Word page count."""
from __future__ import annotations

import importlib.util
import os
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("make_baseline", ROOT / "fixtures/make_baseline.py")
baseline = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(baseline)

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = f"{{{NS['w']}}}"

class BaselineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        run = Path(os.environ["WORD_CLONE_RUN_DIR"])
        if not run.is_absolute():
            raise ValueError("WORD_CLONE_RUN_DIR must be absolute")
        path = Path(cls.enterClassContext(tempfile.TemporaryDirectory(dir=run))) / "candidate.docx"
        baseline.create_baseline(path, baseline.DEFAULT_PARAGRAPHS)
        with ZipFile(path) as package:
            cls.bad_entry = package.testzip()
            cls.document = ET.fromstring(package.read("word/document.xml"))
            cls.styles = ET.fromstring(package.read("word/styles.xml"))
            cls.numbering = ET.fromstring(package.read("word/numbering.xml"))
        cls.paragraphs = cls.document.findall("./w:body/w:p", NS)

    def test_package_has_reproducible_edit_location(self):
        self.assertIsNone(self.bad_entry)
        text = "".join(n.text or "" for n in self.document.findall(".//w:t", NS))
        self.assertEqual(text.count(baseline.EDIT_AT), 1)
        self.assertIn(baseline.START_TEXT, text)
        self.assertIn(f"記録{baseline.DEFAULT_PARAGRAPHS:04d}", text)
        body_paragraphs = [p for p in self.paragraphs if p.find("./w:pPr/w:pStyle", NS) is None]
        self.assertEqual(len(body_paragraphs), baseline.DEFAULT_PARAGRAPHS)
        self.assertGreater(len("".join(body_paragraphs[-1].itertext())), 170)

    def test_native_heading_bullet_and_character_formatting(self):
        styles = [n.get(W + "val") for n in self.document.findall(".//w:pStyle", NS)]
        self.assertIn("Heading1", styles)
        self.assertIn("ListBullet", styles)
        bullet_style = self.styles.find("./w:style[@w:styleId='ListBullet']", NS)
        number_id = bullet_style.find("./w:pPr/w:numPr/w:numId", NS).get(W + "val")
        number = self.numbering.find(f"./w:num[@w:numId='{number_id}']", NS)
        abstract_id = number.find("./w:abstractNumId", NS).get(W + "val")
        fmt = self.numbering.find(f"./w:abstractNum[@w:abstractNumId='{abstract_id}']/w:lvl/w:numFmt", NS)
        self.assertEqual(fmt.get(W + "val"), "bullet")
        self.assertIsNotNone(self.document.find(".//w:rPr/w:b", NS))
        self.assertIsNotNone(self.document.find(".//w:rPr/w:i", NS))
        for name in ("Normal", "Heading1", "ListBullet"):
            style = self.styles.find(f"./w:style[@w:styleId='{name}']", NS)
            self.assertEqual(style.find("./w:rPr/w:rFonts", NS).get(W + "eastAsia"), baseline.FONT)

    def test_portrait_a4_uses_automatic_pagination(self):
        sections = self.document.findall(".//w:sectPr", NS)
        self.assertEqual(len(sections), 1)
        size = sections[0].find("./w:pgSz", NS)
        self.assertAlmostEqual(int(size.get(W + "w")), 11906, delta=1)
        self.assertAlmostEqual(int(size.get(W + "h")), 16838, delta=1)
        self.assertIsNone(self.document.find(".//w:textDirection", NS))
        self.assertIsNone(self.document.find(".//w:br[@w:type='page']", NS))
        self.assertIsNone(self.document.find(".//w:pageBreakBefore", NS))

    def test_candidate_generator_refuses_to_replace_a_file(self):
        run = Path(os.environ["WORD_CLONE_RUN_DIR"])
        with tempfile.TemporaryDirectory(dir=run) as tmp:
            path = Path(tmp) / "existing.docx"
            path.write_bytes(b"original")
            with self.assertRaises(FileExistsError):
                baseline.create_baseline(path, 1)
            self.assertEqual(path.read_bytes(), b"original")

if __name__ == "__main__":
    unittest.main()
