import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from formula_editor.batch import format_all_file
from formula_editor.catalog import package_entries
from formula_editor.equations import parse_xml, to_office_math
from formula_editor.file_edit import list_file
from formula_editor.office import NS, slide_math, tag
from formula_editor.word import edit_word, format_math
from formula_editor.word_fonts import semantic_run_text


def equation(s):
    return to_office_math(s, "latex")


def formula_texts(path):
    return [(e["text"], e["latex"]) for e in list_file(path)["equations"]]


def add_slide_math(paragraph):
    wrapper = ET.SubElement(paragraph._p, tag("a14:m"), nsmap={"a14": NS["a14"]})
    ET.SubElement(wrapper, tag("m:oMathPara")).append(slide_math(equation(r"a=-b+c\times d"), "Cambria Math", 18))


class BatchFormatTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_word_stories_inline_display_fields_and_repeat(self):
        path, copy = self.root / "before.docx", self.root / "after.docx"
        doc = Document()
        p = doc.add_paragraph("before ")
        for text in (" between ", " after"):
            p._p.append(equation(r"a_i=-b+c"))
            p.add_run(text)
        edit_word(doc._element, equation(r"\nabla\cdot E=0"), None, numbered=True, font="Arial", font_size=19)
        p = doc.sections[0].header.paragraphs[0]
        p._p.append(equation(r"\sum_{i=1}^{N-1}i"))
        field = doc._element.find(".//w:fldSimple", NS)
        field.set(tag("w:fldLock"), "true")
        field.set(tag("w:instr"), r" SEQ Equation \r 27 \* ARABIC ")
        field.find("w:r/w:t", NS).text = "27"
        doc.save(path)
        original = path.read_bytes()
        result = format_all_file(path, copy)
        self.assertEqual((result["count"], result["fontSize"], result["font"]), (4, 12, "Times New Roman"))
        self.assertEqual(path.read_bytes(), original)
        self.assertEqual(formula_texts(copy), formula_texts(path))
        for _ in range(2):
            with ZipFile(copy) as z:
                entries = list(package_entries(z, "word", "test"))
                self.assertEqual([len(e.node.findall(".//m:d", NS)) for e in entries], [1, 1, 1, 0])
                for entry in entries:
                    for run in entry.node.iter(tag("m:r"), tag("m:ctrlPr")):
                        self.assertEqual(run.find("w:rPr/w:sz", NS).get(tag("w:val")), "24")
                body = parse_xml(z.read("word/document.xml"))
                field = body.find(".//w:fldSimple", NS)
                self.assertEqual((field.get(tag("w:fldLock")), field.get(tag("w:instr"))),
                                 ("true", r" SEQ Equation \r 27 \* ARABIC "))
                label = field.getparent()
                self.assertEqual("".join(label.itertext(tag("w:t"))), "(27)")
                self.assertEqual(label.find("w:pPr/w:jc", NS).get(tag("w:val")), "right")
                for run in label.iter(tag("w:r")):
                    self.assertEqual(run.find("w:rPr/w:rFonts", NS).get(tag("w:ascii")), "Times New Roman")
                    self.assertEqual(run.find("w:rPr/w:sz", NS).get(tag("w:val")), "24")
                self.assertEqual([t.text for t in body.findall("w:body/w:p/w:r/w:t", NS)],
                                 ["before ", " between ", " after"])
            format_all_file(copy)

    def test_powerpoint_all_slides_groups_cells_inline_labels_and_geometry(self):
        path, copy = self.root / "before.pptx", self.root / "after.pptx"
        ppt = Presentation()
        for idx in (1, 2):
            slide = ppt.slides.add_slide(ppt.slide_layouts[6])
            group = slide.shapes.add_group_shape()
            box = group.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
            p = box.text_frame.paragraphs[0]
            for prefix in ("prefix ", " between "):
                p.add_run().text = prefix
                add_slide_math(p)
            p.add_run().text = "\t(8)"
            cell = slide.shapes.add_table(1, 2, Inches(1), Inches(3), Inches(4), Inches(1)).table.cell(0, 1)
            add_slide_math(cell.text_frame.paragraphs[0])
            label = slide.shapes.add_textbox(Inches(7), Inches(1), Inches(1), Inches(1))
            label.name = "公式编号 " + str(idx)
            label.text_frame.paragraphs[0].add_run().text = "(27)"
            label.text_frame.paragraphs[0].font.size = Pt(20)
            apart = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(1), Inches(1))
            apart.text_frame.paragraphs[0].add_run().text = "(99)"
            free = group.shapes.add_textbox(Inches(6), Inches(1), Inches(1), Inches(1))
            free.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
            free.text_frame.paragraphs[0].add_run().text = "(5)"
        ppt.save(path)
        self.assertEqual(format_all_file(path, copy, 14.5)["count"], 6)
        self.assertEqual(formula_texts(path), formula_texts(copy))
        with ZipFile(path) as old, ZipFile(copy) as new:
            for name in old.namelist():
                if name not in ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml"):
                    self.assertEqual(old.read(name), new.read(name))
                    continue
                a, b = parse_xml(old.read(name)), parse_xml(new.read(name))
                xml = lambda root, query: [ET.tostring(n, method="c14n", exclusive=True) for n in root.findall(query, NS)]
                self.assertEqual(xml(a, ".//a:xfrm"), xml(b, ".//a:xfrm"))
                self.assertEqual(list(a.itertext(tag("a:t"))), list(b.itertext(tag("a:t"))))
                self.assertEqual(len(b.findall(".//m:d", NS)), 6)
                for run in b.iter(tag("m:r")):
                    self.assertEqual(run.find("a:rPr", NS).get("sz"), "1450")
                    if semantic_run_text(run) in ("+", "×", "=", "−"):
                        self.assertEqual(run.find("a:rPr/a:latin", NS).get("typeface"), "Symbol")
                for text in b.iter(tag("a:t")):
                    props = text.getparent().find(tag("a:rPr"))
                    if text.text in ("\t(8)", "(27)", "(5)"):
                        self.assertEqual(props.get("sz"), "1450")
                    elif text.text in ("(99)", "prefix ", " between "):
                        self.assertIsNone(props)

    def test_word_tab_number_and_two_column_row_keep_reference_marks(self):
        path = self.root / "labels.docx"
        doc = Document()
        p = doc.add_paragraph()
        p._p.append(equation("x-y"))
        p.add_run().add_tab()
        p.add_run("(")
        for kind in ("begin", "instrText", "separate", "t", "end"):
            r = p.add_run()._r
            if kind in ("t", "instrText"):
                ET.SubElement(r, tag("w:" + kind)).text = "42" if kind == "t" else r" SEQ Equation \r 42 "
            else:
                ET.SubElement(r, tag("w:fldChar")).set(tag("w:fldCharType"), kind)
        p.add_run(")")
        tab = doc.add_table(1, 2)
        tab.cell(0, 0).paragraphs[0]._p.append(equation("a+b"))
        tab.cell(0, 1).text = "(3.2a)"
        doc.save(path)
        format_all_file(path, size=15)
        body = Document(path)._element.body
        row_labels = [body[0], body[1].findall("w:tr/w:tc", NS)[1]]
        for label, expected in zip(row_labels, ("(42)", "(3.2a)")):
            self.assertEqual("".join(label.itertext(tag("w:t"))), expected)
            for run in label.iter(tag("w:r")):
                self.assertEqual(run.find("w:rPr/w:sz", NS).get(tag("w:val")), "30")
        self.assertEqual(body[0].find("w:r/w:instrText", NS).text, r" SEQ Equation \r 42 ")
        self.assertEqual(len(body[0].findall("w:r/w:fldChar", NS)), 3)

    def test_atomic_write_no_matches_and_errors(self):
        path, copy = self.root / "empty.docx", self.root / "output.docx"
        doc = Document()
        doc.add_paragraph("unchanged")
        doc.save(path)
        raw = path.read_bytes()
        self.assertEqual(format_all_file(path)["count"], 0)
        self.assertEqual(path.read_bytes(), raw)
        format_all_file(path, copy)
        self.assertEqual(copy.read_bytes(), raw)
        for points in (float("nan"), 0, 12.25):
            with self.assertRaises(ValueError):
                format_all_file(path, size=points)
        for _ in range(2):
            doc.add_paragraph()._p.append(equation("x+y"))
        doc.save(path)
        raw = path.read_bytes()
        with self.assertRaises(FileExistsError):
            format_all_file(path, copy)
        with patch("formula_editor.batch.format_math", side_effect=[format_math(equation("x+y")), ValueError("failed")]):
            with self.assertRaisesRegex(ValueError, "failed"):
                format_all_file(path)
        self.assertEqual(path.read_bytes(), raw)
        self.assertEqual(set(self.root.iterdir()), {path, copy})
