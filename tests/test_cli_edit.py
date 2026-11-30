"""A listed address must update only its native equation, even in shared text containers."""
import shutil
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
from pptx import Presentation
from pptx.util import Inches

from formula_editor.equations import parse_xml, to_office_math
from formula_editor.file_edit import edit_file, list_file, styled_replacement
from formula_editor.office import NS, insert_equation, slide_math, tag
from formula_editor.word import edit_word, format_math
from formula_editor.word_fonts import semantic_run_text


def math(source):
    return to_office_math(source, "latex")


class SymbolFontTests(unittest.TestCase):
    def test_edit_of_symbol_only_equation_preserves_primary_and_explicit_math_font(self):
        with tempfile.TemporaryDirectory() as temp:
            for ext, part, fonts, attr in (
                ("docx", "word/document.xml", "w:rPr/w:rFonts", tag("w:ascii")),
                ("pptx", "ppt/slides/slide1.xml", "a:rPr/a:latin", "typeface")
            ):
                for primary in ("Times New Roman", "STIX Two Math"):
                    with self.subTest(ext=ext, primary=primary):
                        file = Path(temp) / (primary + "." + ext)
                        insert_equation(None, file, math(r"\cdots"), font=primary, font_size=12)
                        target, = list_file(file)["equations"]
                        self.assertEqual(target["text"], "⋯")
                        self.assertEqual(target["latex"], r"\cdots")
                        edit_file(file, None, target["id"], math(r"x\notin A+\mp1"))
                        with ZipFile(file) as archive:
                            root = parse_xml(archive.read(part))
                        faces = {c: run.find(fonts, NS).get(attr) for run in root.iter(tag("m:r"))
                                 for c in semantic_run_text(run)}
                        self.assertEqual(faces["x"], primary)
                        self.assertEqual(faces["1"], primary)
                        self.assertEqual(faces["∉"], "Symbol" if primary == "Times New Roman" else primary)
                        self.assertEqual(faces["∓"], "MT Extra" if primary == "Times New Roman" else primary)
                        self.assertEqual(list_file(file)["equations"][0]["text"], "x∉A+∓1")

    def test_word_resave_with_inherited_western_font_and_size(self):
        original = format_math(math("x"), "Times New Roman", 12)
        for style in original.iter(tag("w:rPr")):
            fonts = style.find(tag("w:rFonts"))
            for key in ("w:ascii", "w:hAnsi", "w:cs"):
                del fonts.attrib[tag(key)]
            style.remove(style.find(tag("w:sz")))
        replacement = styled_replacement(original, math("y"), "word")
        self.assertEqual(replacement.find(".//w:rFonts", NS).get(tag("w:ascii")), "Times New Roman")
        self.assertEqual(replacement.find(".//w:sz", NS).get(tag("w:val")), "24")


def word_fixture(path):
    doc = Document()
    p = doc.add_paragraph("before ")
    for suffix in (" between ", " after"):
        p._p.append(format_math(math("x"), "Times New Roman", 12))
        p.add_run(suffix)
    edit_word(doc._element, math(r"\frac{a}{b}"), None, numbered=True, font="Arial", font_size=17)
    doc.sections[0].header.paragraphs[0]._p.append(math("h"))
    doc.save(path)


def slide_fixture(path):
    deck = Presentation()
    first = deck.slides.add_slide(deck.slide_layouts[6])
    deck.slides.add_slide(deck.slide_layouts[6])
    slide_ids = deck.slides._sldIdLst
    slide_ids.insert(0, slide_ids[-1])
    shape = first.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1))
    p = shape.text_frame.paragraphs[0]
    p.add_run().text = "before "
    for suffix in (" between ", " after"):
        wrapper = ET.SubElement(p._p, tag("a14:m"), nsmap={"a14": NS["a14"]})
        node = slide_math(math("x"), "Arial", 17)
        for style in node.iter(tag("a:rPr")):
            fill = ET.Element(tag("a:solidFill"))
            ET.SubElement(fill, tag("a:srgbClr"), val="236789")
            style.insert(0, fill)
        ET.SubElement(wrapper, tag("m:oMathPara")).append(node)
        p.add_run().text = suffix
    table = first.shapes.add_table(1, 2, Inches(1), Inches(3), Inches(6), Inches(1)).table
    cell = table.cell(0, 1).text_frame.paragraphs[0]._p
    wrapper = ET.SubElement(cell, tag("a14:m"), nsmap={"a14": NS["a14"]})
    ET.SubElement(wrapper, tag("m:oMathPara")).append(slide_math(math("t"), "Arial", 13))
    deck.save(path)


def part(path, name):
    with ZipFile(path) as package:
        return parse_xml(package.read(name))


def outside_equation(root, index):
    target = list(root.iter(tag("m:oMath")))[index]
    target.getparent().remove(target)
    return ET.tostring(root, method="c14n", exclusive=True)


class AddressedEditingTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def test_word_number_style_headers_and_surrounding_text(self):
        path = self.root / "test.docx"
        word_fixture(path)
        rows = list_file(path)["equations"]
        self.assertEqual([r["latex"] for r in rows], ["x", "x", r"\frac{a}{b}", "h"])
        self.assertNotEqual(rows[0]["id"], rows[1]["id"])
        self.assertEqual(rows, list_file(path)["equations"])
        original = part(path, "word/document.xml")
        edit_file(path, None, rows[2]["id"], math(r"\sqrt{z}"))
        changed = part(path, "word/document.xml")
        equation = changed.find(".//w:tbl//m:oMath", NS)
        self.assertIsNotNone(equation.find("m:rad", NS))
        self.assertEqual(equation.find(".//w:rFonts", NS).get(tag("w:ascii")), "Arial")
        self.assertEqual(equation.find(".//w:sz", NS).get(tag("w:val")), "34")
        self.assertEqual(outside_equation(original, 2), outside_equation(changed, 2))
        edit_file(path, None, rows[3]["id"], math("j"))
        self.assertEqual(list_file(path)["equations"][3]["latex"], "j")

    def test_slide_second_zone_and_table_cell_in_reordered_deck(self):
        path = self.root / "sample.pptx"
        slide_fixture(path)
        rows = list_file(path)["equations"]
        self.assertEqual([r["latex"] for r in rows], ["x", "x", "t"])
        self.assertEqual([r["location"]["slide"] for r in rows], [2, 2, 2])
        self.assertEqual(rows[1]["location"]["equation"], 2)
        self.assertEqual(rows[2]["location"]["column"], 2)
        output = self.root / "updated.pptx"
        edit_file(path, output, rows[1]["id"], math("y+1"))
        with ZipFile(path) as before, ZipFile(output) as after:
            self.assertEqual([name for name in before.namelist() if before.read(name) != after.read(name)],
                             ["ppt/slides/slide1.xml"])
        name = "ppt/slides/slide1.xml"
        original, changed = part(path, name), part(output, name)
        item = list(changed.iter(tag("m:oMath")))[1]
        self.assertEqual({s.get("sz") for s in item.iter(tag("a:rPr"))}, {"1700"})
        self.assertEqual({s.get("typeface") for s in item.iter(tag("a:latin"))}, {"Arial"})
        self.assertEqual({s.get("val") for s in item.iter(tag("a:srgbClr"))}, {"236789"})
        self.assertEqual(outside_equation(original, 1), outside_equation(changed, 1))
        edit_file(path, None, rows[2]["id"], math("k"))
        self.assertEqual([r["latex"] for r in list_file(path)["equations"]], ["x", "x", "k"])

    def test_invalid_id_copy_and_existing_output_are_safe(self):
        path, second = self.root / "a.docx", self.root / "b.docx"
        word_fixture(path)
        shutil.copyfile(path, second)
        old = list_file(path)["equations"][1]["id"]
        for source, output, error in ((second, None, ValueError), (path, second, FileExistsError)):
            previous = source.read_bytes(), second.read_bytes()
            with self.assertRaises(error):
                edit_file(source, output, old, math("z"))
            self.assertEqual(previous, (source.read_bytes(), second.read_bytes()))
        edit_file(path, None, old, math("z"))
        before = path.read_bytes()
        with self.assertRaisesRegex(ValueError, "stale"):
            edit_file(path, None, old, math("w"))
        self.assertEqual(before, path.read_bytes())
        self.assertEqual([r["latex"] for r in list_file(path)["equations"][:2]], ["x", "z"])

    def test_empty_document(self):
        path = self.root / "empty.docx"
        Document().save(path)
        self.assertEqual(list_file(path), {"host": "word", "count": 0, "equations": []})

    def test_deleted_duplicate_does_not_redirect_a_listed_id(self):
        path = self.root / "duplicates.docx"
        word_fixture(path)
        old_id = list_file(path)["equations"][0]["id"]
        doc = Document(path)
        first = next(doc.paragraphs[0]._p.iter(tag("m:oMath")))
        first.getparent().remove(first)
        doc.save(path)
        before = path.read_bytes()
        with self.assertRaisesRegex(ValueError, "stale"):
            edit_file(path, None, old_id, math("unexpected"))
        self.assertEqual(before, path.read_bytes())
