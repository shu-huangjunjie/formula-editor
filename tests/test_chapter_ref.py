"""Tests for Word chapter-based equation numbering, chapter breaks, bookmarks, and cross-references."""
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

from formula_editor.batch import format_all_file
from formula_editor.equations import parse_xml, to_office_math
from formula_editor.file_edit import (chapter_break_file, insert_reference_file, list_file,
                                      refresh_numbers_file)
from formula_editor.office import NS, insert_equation


def _body(path):
    with ZipFile(path) as z:
        return parse_xml(z.read("word/document.xml")).find("w:body", NS)


class ChapterAndCrossRefTests(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def test_explicit_chapter_numbering_breaks_and_cross_references(self):
        p0, p1, p2, p3, p4, p5 = (self.root / f"step{i}.docx" for i in range(6))
        doc = Document()
        doc.add_paragraph("Chapter 1: Electrostatics")
        doc.add_paragraph("Chapter 2: Electrodynamics")
        doc.add_paragraph("Summary: see ")
        doc.save(p0)

        # Insert (1.1) after paragraph 1 with custom label
        bm1 = insert_equation(p0, p1, to_office_math(r"\nabla\cdot\mathbf{E}=\frac{\rho}{\varepsilon_0}", "latex"),
                              paragraph=1, layout="display", numbered=True, chapter=1, label="eq:gauss",
                              font="Times New Roman", font_size=12)
        self.assertEqual(bm1, "eq_gauss")

        # Insert (1.2) after paragraph 1 (will sit BEFORE eq:gauss? Wait: paragraph=1 inserts right after p1,
        # pushing eq:gauss down to become (1.2)!)
        bm0 = insert_equation(p1, p2, to_office_math(r"F=qE", "latex"),
                              paragraph=1, layout="display", numbered=True, chapter=1, label="eq:lorentz",
                              font="Times New Roman", font_size=12)
        self.assertEqual(bm0, "eq_lorentz")

        # Verify order: eq_lorentz is (1.1), eq_gauss shifted to (1.2)!
        listed = list_file(p2)["equations"]
        self.assertEqual([(e["number"], e["bookmark"]) for e in listed],
                         [("(1.1)", "eq_lorentz"), ("(1.2)", "eq_gauss")])

        # Insert chapter break on paragraph 2 ("Chapter 2") and an equation in chapter 2
        br = chapter_break_file(p2, p3, paragraph=2, chapter=2)
        self.assertEqual(br["chapter"], 2)
        bm2 = insert_equation(p3, p4, to_office_math(r"\nabla\times\mathbf{E}=-\frac{\partial\mathbf{B}}{\partial t}", "latex"),
                              paragraph=2, layout="display", numbered=True, chapter="seq", chapter_sep="-",
                              font="Times New Roman", font_size=12)
        self.assertTrue(bm2.startswith("EQ_"))
        listed4 = list_file(p4)["equations"]
        self.assertEqual([e["number"] for e in listed4], ["(1.1)", "(1.2)", "(2-1)"])

        # Insert cross-reference to eq:gauss (normalized to eq_gauss) in paragraph 3
        ref_info = insert_reference_file(p4, p5, target="eq:gauss", paragraph=3, prefix="式 ")
        self.assertEqual(ref_info["bookmark"], "eq_gauss")
        self.assertEqual(ref_info["display"], "(1.2)")

        # Check REF field XML
        body = _body(p5)
        ref_fld = body.find(".//w:fldSimple[@w:instr=' REF eq_gauss \\h \\* MERGEFORMAT ']", NS)
        self.assertIsNotNone(ref_fld)
        self.assertEqual("".join(ref_fld.itertext()), "(1.2)")

        # Now insert another equation at the very start of Chapter 1 -> eq_gauss should become (1.3)
        # AND the REF field in paragraph 3 should automatically update to (1.3)!
        p6 = self.root / "step6.docx"
        insert_equation(p5, p6, to_office_math(r"V=IR", "latex"),
                        paragraph=1, layout="display", numbered=True, chapter=1,
                        font="Times New Roman", font_size=12)
        listed6 = list_file(p6)["equations"]
        self.assertEqual([e["number"] for e in listed6], ["(1.1)", "(1.2)", "(1.3)", "(2-1)"])
        body6 = _body(p6)
        ref_fld6 = body6.find(".//w:fldSimple[@w:instr=' REF eq_gauss \\h \\* MERGEFORMAT ']", NS)
        self.assertEqual("".join(ref_fld6.itertext()), "(1.3)")

        # Run format_all_file and ensure multi-field chapter labels keep their fields, bookmarks, and receive new size
        p7 = self.root / "step7.docx"
        res = format_all_file(p6, p7, size=14)
        self.assertEqual(res["count"], 4)
        listed7 = list_file(p7)["equations"]
        self.assertEqual([e["number"] for e in listed7], ["(1.1)", "(1.2)", "(1.3)", "(2-1)"])
        body7 = _body(p7)
        for tbl in body7.findall("w:tbl", NS):
            num_cell = tbl.findall("w:tr/w:tc", NS)[-1]
            for run in num_cell.iter(qn("w:r")):
                self.assertEqual(run.find("w:rPr/w:sz", NS).get(qn("w:val")), "28")
                self.assertEqual(run.find("w:rPr/w:rFonts", NS).get(qn("w:ascii")), "Times New Roman")

    def test_heading_linked_chapter_numbering_and_unbookmarked_ref(self):
        p0, p1, p2, p3, p4 = (self.root / f"h{i}.docx" for i in range(5))
        doc = Document()
        doc.add_heading("Introduction", level=1)
        doc.add_paragraph("First section text")
        doc.add_heading("Methods", level=1)
        doc.add_paragraph("Second section text")
        doc.add_paragraph("Recall ")
        doc.save(p0)

        insert_equation(p0, p1, to_office_math("a+b=c", "latex"),
                        paragraph=2, layout="display", numbered=True, chapter="heading")
        insert_equation(p1, p2, to_office_math("x^2+y^2=1", "latex"),
                        paragraph=4, layout="display", numbered=True, chapter="heading1")
        listed = list_file(p2)["equations"]
        self.assertEqual([e["number"] for e in listed], ["(1.1)", "(2.1)"])

        # Verify STYLEREF 1 \s and SEQ Equation \s 1 field instructions exist
        body2 = _body(p2)
        instrs = [f.get(qn("w:instr")) for f in body2.findall(".//w:fldSimple", NS)]
        self.assertTrue(any("STYLEREF 1 \\s" in i for i in instrs))
        self.assertTrue(any("SEQ Equation \\* ARABIC \\s 1" in i for i in instrs))

        # Insert plain unbookmarked equation and reference it by ID (should auto-bookmark)
        insert_equation(p2, p3, to_office_math("E=mc^2", "latex"),
                        paragraph=2, layout="display", numbered=True)
        eq_id = list_file(p3)["equations"][0]["id"]
        ref = insert_reference_file(p3, p4, equation_id=eq_id, paragraph=5, prefix="Eq. ")
        self.assertTrue(ref["bookmark"].startswith("EQ_"))
        refresh_numbers_file(p4)
        self.assertEqual(len(list_file(p4)["equations"]), 3)


if __name__ == "__main__":
    unittest.main()
