"""Regression cases for page order, preservation of unrelated parts and failed writes."""
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from pptx import Presentation

from formula_editor.equations import parse_xml, to_office_math
from formula_editor.office import NS, insert_equation


class OfficeInsertionTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.math = to_office_math(r"\frac{x^2}{\sqrt y}", "latex")

    def test_reordered_slides(self):
        source, output = self.root / "in.pptx", self.root / "out.pptx"
        deck = Presentation()
        for _ in range(2):
            deck.slides.add_slide(deck.slide_layouts[6])
        ids = deck.slides._sldIdLst
        ids.insert(0, ids[-1])
        deck.save(source)
        insert_equation(source, output, self.math, slide=1)
        with ZipFile(source) as before, ZipFile(output) as after:
            changed = [name for name in before.namelist() if before.read(name) != after.read(name)]
            self.assertEqual(changed, ["ppt/slides/slide2.xml"])
            xml = parse_xml(after.read(changed[0]))
            self.assertIsNotNone(xml.find(".//a14:m/m:oMathPara/m:oMath/m:f", NS))

    def test_inline_word_preserves_text(self):
        source, output = self.root / "in.docx", self.root / "out.docx"
        doc = Document()
        doc.add_paragraph("before")
        doc.add_paragraph("after")
        doc.save(source)
        insert_equation(source, output, self.math, paragraph=1)
        with ZipFile(output) as result:
            body = parse_xml(result.read("word/document.xml")).find("w:body", NS)
            self.assertIsNotNone(body[0].find("m:oMath/m:f", NS))
            self.assertEqual(body[1].find("w:r/w:t", NS).text, "after")
        original = output.read_bytes()
        with self.assertRaises(FileExistsError):
            insert_equation(source, output, self.math)
        self.assertEqual(original, output.read_bytes())

    def test_out_of_range_leaves_no_output(self):
        output = self.root / "out.pptx"
        with self.assertRaises(ValueError):
            insert_equation(None, output, self.math, slide=2)
        self.assertFalse(output.exists())
