import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as ET

from formula_editor.cli import main
from formula_editor.catalog import latex_previews
from formula_editor.equations import parse_xml, to_office_math
from formula_editor.office import NS, insert_equation, slide_math
from formula_editor.ribbon import read_selection
from formula_editor import symbol_fonts
from formula_editor.word import format_math
from formula_editor.word_fonts import semantic_run_text


def body_of(file):
    with ZipFile(file) as package:
        return parse_xml(package.read("word/document.xml")).find("w:body", NS)


class WordFormatTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.equation = to_office_math(r"x^2+1", "latex")

    def test_layout_font_and_size_affect_only_inserted_equation(self):
        source = self.folder / "before.docx"
        display = self.folder / "display.docx"
        inline = self.folder / "inline.docx"
        original = Document()
        original.add_paragraph("First").add_run(" paragraph").italic = True
        original.add_paragraph("Last paragraph")
        original.save(source)
        insert_equation(source, display, self.equation, paragraph=1, layout="display",
                        font="Cambria Math", font_size=14.5)
        insert_equation(display, inline, self.equation, layout="inline")
        body = body_of(inline)
        self.assertEqual("".join(body[0].itertext()), "First paragraph")
        self.assertEqual(body[1].find("w:pPr/w:jc", NS).get(qn("w:val")), "center")
        self.assertEqual(body[1].find("m:oMathPara/m:oMathParaPr/m:jc", NS).get(qn("m:val")), "center")
        math = body[1].find("m:oMathPara/m:oMath", NS)
        for owner in list(math.iter(qn("m:r"))) + list(math.iter(qn("m:ctrlPr"))):
            self.assertEqual(owner.find("w:rPr/w:rFonts", NS).get(qn("w:ascii")), "Cambria Math")
            self.assertEqual(owner.find("w:rPr/w:sz", NS).get(qn("w:val")), "29")
        self.assertIsNotNone(body[2].find("m:oMath/m:sSup", NS))
        self.assertEqual(body[2].find("w:r/w:t", NS).text, "Last paragraph")
        self.assertIsNone(body[2].find(".//w:sz", NS))
        self.assertIsNone(self.equation.find(".//w:sz", NS))

    def test_numbering_refreshes_simple_and_word_complex_sequence_fields(self):
        source, first, second = (self.folder / name for name in ("in.docx", "one.docx", "two.docx"))
        original = Document()
        original.add_paragraph("Insert here")
        paragraph = original.add_paragraph()
        for step, value in (("begin", None), ("instrText", " SEQ "),
                            ("instrText", r'"Equation" \* ARABIC '), ("separate", None),
                            ("t", "1"), ("end", None)):
            run = paragraph.add_run()._r
            element = OxmlElement("w:" + step if value is not None else "w:fldChar")
            if value is None:
                element.set(qn("w:fldCharType"), step)
            else:
                element.text = value
            run.append(element)
        other = OxmlElement("w:fldSimple")
        other.set(qn("w:instr"), " SEQ Figure ")
        original.add_paragraph()._p.append(other)
        original.save(source)
        insert_equation(source, first, self.equation, numbered=True)
        insert_equation(first, second, self.equation, numbered=True, paragraph=1)
        body = body_of(second)
        tables = body.findall("w:tbl", NS)
        self.assertEqual(len(tables), 2)
        self.assertEqual(body.index(tables[0]), 1)
        for table, expected in zip(tables, ("1", "3")):
            cells = table.findall("w:tr/w:tc", NS)
            widths = [cell.find("w:tcPr/w:tcW", NS).get(qn("w:w")) for cell in cells]
            self.assertEqual(widths, ["625", "3750", "625"])
            self.assertIsNotNone(cells[1].find("w:p/m:oMathPara/m:oMath/m:sSup", NS))
            self.assertEqual(cells[2].find("w:p/w:pPr/w:jc", NS).get(qn("w:val")), "right")
            field = cells[2].find(".//w:fldSimple", NS)
            self.assertEqual(field.get(qn("w:dirty")), "true")
            self.assertEqual("".join(cells[2].itertext()), f"({expected})")
        begin = body[2].find("w:r/w:fldChar", NS)
        self.assertEqual(begin.get(qn("w:dirty")), "true")
        self.assertEqual(body[2].find("w:r/w:t", NS).text, "2")
        self.assertIsNone(body[3].find("w:fldSimple", NS).get(qn("w:dirty")))

    def test_empty_inline_paragraph_uses_words_own_trailing_space(self):
        output = self.folder / "inline.docx"
        insert_equation(None, output, self.equation, layout="inline")
        paragraph = body_of(output)[0]
        self.assertIsNotNone(paragraph.find("m:oMath", NS))
        space = paragraph.find("w:r/w:t", NS)
        self.assertEqual(space.text, " ")
        self.assertEqual(space.get(qn("xml:space")), "preserve")

    def test_ordinary_font_preserves_math_structure_alphabets_and_variable_styles(self):
        source = to_office_math(r"\frac{x_1}{\sqrt{\mathbf{z}}}+\sin(a)+\mathbb{R}", "latex")
        original = ET.tostring(source)
        result = format_math(source, "Times New Roman", 12.5)
        self.assertIsNotNone(result.find("m:f/m:num/m:sSub", NS))
        self.assertIsNotNone(result.find("m:f/m:den/m:rad", NS))
        runs = {run.find("m:t", NS).text: run for run in result.iter(qn("m:r"))}
        for text in ("x", "1", "z", "sin", "a"):
            self.assertIsNotNone(runs[text].find("m:rPr/m:nor", NS))
            self.assertEqual(runs[text].find("w:rPr/w:rFonts", NS).get(qn("w:ascii")), "Times New Roman")
        self.assertEqual(runs["z"].find("w:rPr/w:b", NS).get(qn("w:val"), "1"), "1")
        self.assertEqual(runs["x"].find("w:rPr/w:i", NS).get(qn("w:val"), "1"), "1")
        self.assertEqual(runs["sin"].find("w:rPr/w:i", NS).get(qn("w:val")), "0")
        special = next(run for text, run in runs.items() if "\u211d" in text)
        self.assertIsNone(special.find("m:rPr/m:nor", NS))
        self.assertEqual(special.find("w:rPr/w:rFonts", NS).get(qn("w:ascii")), "Times New Roman")
        self.assertEqual(ET.tostring(source), original)

    def test_math_operators_use_symbol_in_word_and_powerpoint(self):
        source = to_office_math(r"\nabla\cdot\mathbf{E}=-\frac{\partial B}{\partial t}"
                                r"+\nabla\times A+\sqrt{x}+\sum_{i=1}^n i+\text{tag}", "latex")
        expected = latex_previews([source])[0]
        symbols = set("∇·=−∂+×")
        for formatter, props, family in (
                (format_math, "w:rPr/w:rFonts", qn("w:ascii")), (slide_math, "a:rPr/a:latin", "typeface")):
            with self.subTest(formatter=formatter.__name__):
                # Font-only formatting must include all the native structure control characters.
                result = formatter(source, "Times New Roman", None)
                controls = list(result.iter(qn("m:ctrlPr")))
                self.assertGreaterEqual(len(controls), 3)
                marked = set()
                for owner in list(result.iter(qn("m:r"))) + controls:
                    text = semantic_run_text(owner)
                    self.assertEqual(owner.find(props, NS).get(family),
                                     "Symbol" if symbols.intersection(text) else "Times New Roman")
                    if symbols.intersection(text):
                        self.assertIsNotNone(owner.find("m:rPr/m:nor", NS))
                        marked.update(symbols.intersection(text))
                self.assertEqual(marked, symbols)
                self.assertEqual(latex_previews([result])[0], expected)

    def test_font_change_round_trips_through_the_latex_editor(self):
        source = to_office_math(r"x^2+\mathbf{v}+\alpha+\sin(x)+\text{sin}+\mathbb{R}", "latex")
        formatted = format_math(source, "Times New Roman", 15)
        switched_back = format_math(formatted, "Cambria Math")
        package_ns = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
        read_back = []
        for equation in (source, formatted, switched_back):
            package = ET.Element(package_ns + "package")
            part = ET.SubElement(package, package_ns + "part")
            part.set(package_ns + "name", "/word/document.xml")
            part.append(equation)
            (self.folder / "selection.xml").write_bytes(ET.tostring(package))
            read_back.append(read_selection(self.folder, "word"))
        self.assertIn(r"\mathbf{v}", read_back[0])
        self.assertIn(r"\text{sin}", read_back[0])
        self.assertEqual(read_back, [read_back[0]] * 3)

    def test_main_equalities_are_operators_but_limits_negation_and_prose_stay_compact(self):
        source = to_office_math(r"a=b=-y+\sum_{n=1}^{N}x_{i=j}+\underset{k=0}{z}+\text{u=v}", "latex")
        expected_latex, = latex_previews([source])
        for formatter in (format_math, slide_math):
            with self.subTest(formatter=formatter.__name__):
                result = formatter(source, "Times New Roman", 12)
                boxes = result.findall(".//m:box", NS)
                self.assertEqual(len(boxes), 2)
                self.assertEqual(boxes, result.findall("m:box", NS))
                for box in boxes:
                    self.assertEqual(box.find("m:boxPr/m:opEmu", NS).get(qn("m:val")), "1")
                    self.assertEqual(box.findtext("m:e/m:r/m:t", "", NS), "=")
                self.assertTrue(semantic_run_text(boxes[1].getnext()).startswith("−"))
                self.assertEqual("".join(semantic_run_text(r) for r in result.iter(qn("m:r"))),
                                 "a=b=−y+n=1Nx" + "i=j+zk=0+u=v")
                self.assertEqual(latex_previews([result]), [expected_latex])
        self.assertFalse(format_math(source, "Cambria Math", 12).findall(".//m:box", NS))

    def test_restoring_a_powerpoint_equality_box_does_not_nest_it_or_accumulate_spacing(self):
        source = to_office_math(r"x=\frac{-a}{b}", "latex")
        slide = slide_math(source, "Times New Roman", 12)
        operator = slide.find(".//m:opEmu", NS)
        operator.getparent().remove(operator)  # PowerPoint normalizes the flag away on save.
        equal = slide.find(".//m:box/m:e/m:r/m:t", NS)
        equal.text = "\uf03d"  # Alternate Windows Symbol spelling of '='.
        for font, size in (("Times New Roman", 12), (None, 24), ("Times New Roman", 24)):
            slide = slide_math(slide, font, size)
            self.assertEqual(len(slide.findall(".//m:box", NS)), 1)
            self.assertEqual(slide.find("m:box/m:boxPr/m:opEmu", NS).get(qn("m:val")), "1")
            self.assertEqual(slide.find("m:box/m:e/m:r/a:rPr", NS).get("sz"), str(size * 100))
            self.assertEqual(latex_previews([slide]), latex_previews([source]))

    def test_spacing_preserves_compound_signs_and_existing_alignment(self):
        source = ET.Element(qn("m:oMath"))
        for text in ("a:", "=b", "==c", "=−d"):
            run = ET.SubElement(source, qn("m:r"))
            if text == "=−d":
                ET.SubElement(ET.SubElement(run, qn("m:rPr")), qn("m:aln"))
            ET.SubElement(run, qn("m:t")).text = text
        formatted = format_math(source, "Times New Roman", 12)
        box, = formatted.findall(".//m:box", NS)
        self.assertIsNotNone(box.find("m:boxPr/m:aln", NS))
        self.assertEqual(len(formatted.findall(".//m:aln", NS)), 1)
        self.assertEqual("".join(semantic_run_text(r) for r in formatted.iter(qn("m:r"))), "a:=b==c=−d")

    def test_legacy_slots_and_coincident_glyphs_round_trip_in_both_hosts(self):
        text = "x2α∇ρΔ∆ΩΩμµ·⋅×−⋯⋮⋱∵↦∓"
        source = ET.Element(qn("m:oMath"))
        ET.SubElement(ET.SubElement(source, qn("m:r")), qn("m:t")).text = text
        for formatter, props, attr in ((format_math, "w:rPr/w:rFonts", qn("w:ascii")),
                                       (slide_math, "a:rPr/a:latin", "typeface")):
            with self.subTest(host=formatter.__name__):
                first = formatter(source, "Times New Roman", 12)
                resized = formatter(first, None, 18)
                reapplied = formatter(resized, "Times New Roman", 12)
                raw = {"α": 0xF061, "∇": 0xF0D1, "ρ": 0xF072, "×": 0xF0B4, "−": 0xF02D,
                       "⋯": 0xF04C, "⋮": 0xF04D, "⋱": 0xF04F, "∵": 0xF051, "↦": 0xF061, "∓": 0xF06D}
                for stage in (first, resized, reapplied):
                    result = {}
                    for run in stage.iter(qn("m:r")):
                        physical = run.findtext("m:t", "", NS)
                        family = run.find(props, NS).get(attr)
                        for char, stored in zip(semantic_run_text(run), physical):
                            result[char] = (family, ord(stored))
                    self.assertEqual("".join(result), text)
                    for char, (face, slot) in result.items():
                        expected = "Times New Roman" if char in "x2" else "MT Extra" if char in "⋯⋮⋱∵↦∓" else "Symbol"
                        self.assertEqual(face, expected)
                        if char in raw:
                            self.assertEqual(slot, raw[char])
                    self.assertEqual(len(stage.findall(".//a:rPr", NS)) if formatter == slide_math
                                     else len(stage.findall(".//w:rPr", NS)), len(list(stage.iter(qn("m:r")))))
                for other in ("Arial", "Cambria Math"):
                    changed = formatter(reapplied, other, 14)
                    self.assertEqual("".join(changed.itertext(qn("m:t"))), text)
                    self.assertTrue(all(f.get(attr) == other for f in changed.findall(".//" + props, NS)))

    def test_missing_slots_preserve_the_real_unicode_symbol(self):
        symbol_fonts._symbol_glyph.cache_clear()
        self.addCleanup(symbol_fonts._symbol_glyph.cache_clear)
        with patch.object(symbol_fonts, "_installed_slots", return_value=frozenset({0xF061})):
            for char in ("∇", "⋯", "ϵ"):
                self.assertEqual(symbol_fonts.math_glyph(char, set()), ("STIX Two Math", char))
            self.assertEqual(symbol_fonts.math_glyph("α", set()), ("Symbol", "\uf061"))
            self.assertEqual(symbol_fonts.math_glyph("x", set()), ("Times New Roman", "x"))

    def test_native_math_fonts_keep_bold_vectors_next_to_operators(self):
        source = to_office_math(r"\nabla\cdot\mathbf{E}=0", "latex")
        for formatter in (format_math, slide_math):
            native = formatter(source, "Cambria Math", 12)
            vector, = [r for r in native.iter(qn("m:r")) if r.findtext("m:t", "", NS) == "E"]
            self.assertEqual(vector.find("m:rPr/m:sty", NS).get(qn("m:val")), "b")
            converted = formatter(native, "Times New Roman", 12)
            self.assertEqual(latex_previews([source, native, converted]), [latex_previews([source])[0]] * 3)

    def test_slide_restyle_preserves_color_links_and_legacy_plain_text(self):
        source = slide_math(to_office_math(r"\alpha+\text{α-1}", "latex"), "Arial", 14)
        for run in source.iter(qn("m:r")):
            drawing = run.find("a:rPr", NS)
            fill = ET.Element(qn("a:solidFill"))
            ET.SubElement(fill, qn("a:srgbClr"), val="FF0000")
            drawing.insert(0, fill)
            ET.SubElement(drawing, qn("a:sym"), typeface="Arial")
            ET.SubElement(drawing, qn("a:hlinkClick")).set(qn("r:id"), "rId7")
        restored = slide_math(source, "Times New Roman", None)
        for run in restored.iter(qn("m:r")):
            props, = run.findall("a:rPr", NS)
            self.assertEqual(props.get("sz"), "1400")
            self.assertEqual(props.find("a:solidFill/a:srgbClr", NS).get("val"), "FF0000")
            self.assertEqual(props.find("a:hlinkClick", NS).get(qn("r:id")), "rId7")
            face = "Times New Roman" if semantic_run_text(run) == "α-1" else "Symbol"
            self.assertEqual(props.find("a:latin", NS).get("typeface"), face)
            self.assertEqual(props.find("a:sym", NS).get("typeface"), face)

    def test_restyling_words_saved_minus_keeps_math_minus_and_literal_hyphen(self):
        source = to_office_math(r"x-y+\text{a-b}", "latex")
        for t in source.iter(qn("m:t")):
            t.text = t.text.replace("−", "-")
        styled = format_math(source, "Times New Roman", 12)
        self.assertEqual("".join(semantic_run_text(r) for r in styled.iter(qn("m:r"))), "x−y+a-b")

    def test_invalid_or_unsupported_combinations_leave_no_output(self):
        for suffix, options in (("docx", {"layout": "inline", "numbered": True}),
                                ("docx", {"font_size": float("nan")}), ("docx", {"font_size": 12.25}),
                                ("docx", {"font": "   "}), ("pptx", {"layout": "display"})):
            output = self.folder / ("out." + suffix)
            with self.subTest(options=options), self.assertRaises(ValueError):
                insert_equation(None, output, self.equation, **options)
            self.assertFalse(output.exists())
        stderr = io.StringIO()
        with patch("sys.argv", ["formula", "insert", "--active", "powerpoint", "--numbered",
                                "--latex", "x"]), redirect_stderr(stderr):
            self.assertEqual(main(), 1)
        self.assertIn(".docx", json.loads(stderr.getvalue())["error"])

    def test_upright_anchor_shields_word_stretchy_glyphs_and_round_trips_cleanly(self):
        for tex in (
            r"\rho\left(\frac{\partial \mathbf{u}}{\partial t}\right)=-\nabla p",
            r"y=\sqrt{\frac{a}{b}}",
            r"\mathbf{A}=\begin{pmatrix} a & b \\ c & d \end{pmatrix}",
        ):
            with self.subTest(tex=tex):
                source = to_office_math(tex, "latex")
                expected = latex_previews([source])[0]
                styled = format_math(source, "Times New Roman", 12)
                self.assertEqual(styled[0].tag, qn("m:phant"))
                self.assertEqual(styled[0].find("m:phantPr/m:show", NS).get(qn("m:val")), "0")
                self.assertEqual(styled[0].find("m:phantPr/m:ctrlPr/w:rPr/w:sz", NS).get(qn("w:val")), "24")
                self.assertEqual(latex_previews([styled])[0], expected)
                # Idempotent on restyle, resizes cleanly, and disappears in native math fonts.
                reapplied = format_math(styled, "Times New Roman", 12)
                self.assertEqual(len(reapplied.findall("m:phant", NS)), 1)
                resized = format_math(styled, None, 15)
                self.assertEqual(resized[0].find("m:phantPr/m:ctrlPr/w:rPr/w:sz", NS).get(qn("w:val")), "30")
                native = format_math(styled, "Cambria Math", 12)
                self.assertEqual(len(native.findall(".//m:phant", NS)), 0)
                self.assertEqual(latex_previews([native])[0], expected)
        for tex in (r"1+\rho\left(\frac{a}{b}\right)", r"\frac{a}{b}\left(\frac{c}{d}\right)", r"x+y=z"):
            styled = format_math(to_office_math(tex, "latex"), "Times New Roman", 12)
            self.assertEqual(len(styled.findall(".//m:phant", NS)), 0)
