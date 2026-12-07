"""Check the independent A7 ZIP/XML verifier against positive and negative examples."""
import importlib.util
import os
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

MODULE = Path(__file__).resolve().parents[1] / "fixtures" / "verify_roundtrip.py"
spec = importlib.util.spec_from_file_location("verify_roundtrip", MODULE)
verifier = importlib.util.module_from_spec(spec)
spec.loader.exec_module(verifier)

RELS = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="content/main.xml"/>
</Relationships>"""
BODY = """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body><w:p><w:r><w:t>前の文、試運転を</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>終えた。</w:t></w:r></w:p>
<w:p><w:r><w:t>ここは変更しない。</w:t></w:r></w:p></w:body></w:document>"""
EDITED = BODY.replace("試運転を", "本日の試運転を")


class RoundtripVerifierTests(unittest.TestCase):
    def setUp(self):
        self.directory = Path(self.enterContext(tempfile.TemporaryDirectory(dir=os.environ["WORD_CLONE_RUN_DIR"])))
        self.source = self.directory / "source.docx"
        self.output = self.directory / "output.docx"
        self.write_archive(self.source, BODY)

    @staticmethod
    def write_archive(path, document, image=b"picture"):
        with ZipFile(path, "x") as package:
            package.writestr("_rels/.rels", RELS)
            package.writestr("content/main.xml", document)
            package.writestr("content/media/picture.png", image)

    def test_accepts_the_expected_insertion_across_two_original_runs(self):
        self.write_archive(self.output, EDITED)
        evidence = verifier.verify(self.source, self.output)
        self.assertTrue(evidence["onlyEditedTextChanged"])
        self.assertEqual(evidence["unchangedPackageEntries"], 2)

    def test_rejects_changed_run_formatting(self):
        self.write_archive(self.output, EDITED.replace("<w:b/>", "<w:i/>"))
        with self.assertRaisesRegex(ValueError, "beyond the expected insertion"):
            verifier.verify(self.source, self.output)

    def test_rejects_changes_to_an_unedited_paragraph(self):
        self.write_archive(self.output, EDITED.replace("ここは変更しない。", "別の箇所も変更。"))
        with self.assertRaisesRegex(ValueError, "beyond the expected insertion"):
            verifier.verify(self.source, self.output)

    def test_rejects_changes_to_an_untouched_part(self):
        self.write_archive(self.output, EDITED, image=b"not the original picture")
        with self.assertRaisesRegex(ValueError, "outside the main document part"):
            verifier.verify(self.source, self.output)


if __name__ == "__main__":
    unittest.main()
