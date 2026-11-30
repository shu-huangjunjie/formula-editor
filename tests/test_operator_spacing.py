import unittest
from copy import deepcopy

from docx.oxml.ns import qn
from lxml import etree as ET

from formula_editor.catalog import latex_previews
from formula_editor.equations import to_office_math
from formula_editor.office import NS, slide_math
from formula_editor.word import format_math
from formula_editor.word_fonts import semantic_run_text


THIN, MEDIUM = "\u2009", "\u205f"


def operator_gaps(node):
    result = []
    for delimiter in node.iter(qn("m:d")):
        bounds = [delimiter.find("m:dPr/m:" + side, NS) for side in ("begChr", "endChr")]
        if any(b is None for b in bounds):
            continue
        left, right = (b.get(qn("m:val")) for b in bounds)
        if left in ("", THIN, MEDIUM, "\u200a") and right in ("", THIN, MEDIUM, "\u200a"):
            run = delimiter.find("m:e/m:r", NS)
            if run is not None:
                result.append((semantic_run_text(run), left, right))
    return result


class OperatorSpacingTests(unittest.TestCase):
    def test_binary_operators_read_back_across_runs_and_structures(self):
        source = to_office_math(r"\nabla\cdot\mathbf E=\mathbf J+\frac{a}{b}-(-c)\times\sqrt{-d}", "latex")
        expected = [("·", THIN, THIN), ("+", MEDIUM, MEDIUM), ("−", MEDIUM, MEDIUM), ("×", THIN, THIN)]
        for formatter in (format_math, slide_math):
            with self.subTest(host=formatter.__name__):
                new = formatter(source, "Times New Roman", 12)
                large = formatter(new, None, 24)
                reapplied = formatter(large, "Times New Roman", 12)
                unchanged_style = formatter(reapplied, None, None)
                native_font = formatter(reapplied, "Cambria Math", 12)
                versions = [new, large, reapplied, unchanged_style, native_font]
                for v in versions:
                    self.assertEqual(operator_gaps(v), expected)
                self.assertEqual(latex_previews(versions), latex_previews([source]) * len(versions))
                size = (new.find("m:d/m:dPr/m:ctrlPr/w:rPr/w:sz", NS).get(qn("w:val"))
                        if formatter == format_math else new.find("m:d/m:dPr/m:ctrlPr/a:rPr", NS).get("sz"))
                self.assertEqual(size, "24" if formatter == format_math else "1200")
        self.assertEqual(operator_gaps(source), [])

    def test_prefix_signs_implicit_products_text_and_scripts(self):
        cases = [
            (r"+a+-b-+c=-d", ["+", "−"]),
            (r"\sum_{n=1}^{N-1}a_{i+j}^{k\times l}-\mu_0\epsilon_0 xy", ["−"]),
            (r"\frac{-a+b}{c-d}\times(-e)", ["+", "−", "×"]),
            (r"\text{A+B}-3.14x", ["−"]),
            (r"|x|-|{-y}|", ["−"]),
            (r"\sin -x+\mathit{sin}-y", ["+", "−"]),
        ]
        for source, operators in cases:
            for formatter in (format_math, slide_math):
                with self.subTest(host=formatter.__name__, latex=source):
                    formatted = formatter(to_office_math(source, "latex"), "Times New Roman", 12)
                    for result in (formatted, formatter(formatted, "Times New Roman", 12)):
                        self.assertEqual([char for char, _, _ in operator_gaps(result)], operators)
                        for name in ("sub", "sup", "lim", "deg"):
                            for slot in result.iter(qn("m:" + name)):
                                self.assertEqual(operator_gaps(slot), [])

    def test_explicit_spaces_survive_editing_and_override_each_side(self):
        cases = [
            (r"a\,+b", [("+", "", MEDIUM)], r"\,"),
            (r"a-\quad b", [("−", MEDIUM, "")], r"\quad"),
            (r"a\!\cdot b", [("·", "", THIN)], r"\!"),
            (r"a\!+b", [("+", "\u200a", MEDIUM)], r"\!"),
            (r"a\:\times\;b", [], r"\;"),
        ]
        for formatter in (format_math, slide_math):
            with self.subTest(host=formatter.__name__):
                originals = [formatter(to_office_math(s, "latex"), "Times New Roman", 12) for s, _, _ in cases]
                for original, latex, (_, gaps, command) in zip(originals, latex_previews(originals), cases):
                    self.assertEqual(operator_gaps(original), gaps)
                    self.assertIn(command, latex)
                    edited = formatter(to_office_math(latex, "latex"), "Times New Roman", 12)
                    self.assertEqual(operator_gaps(edited), gaps)

    def test_reclassifies_operator_moved_into_a_script_or_to_the_start(self):
        for formatter in (format_math, slide_math):
            with self.subTest(host=formatter.__name__):
                source = formatter(to_office_math("x-y", "latex"), "Times New Roman", 12)
                self.assertEqual(operator_gaps(source), [("−", MEDIUM, MEDIUM)])
                power = to_office_math("x^2", "latex")
                sup = power.find("m:sSup/m:sup", NS)
                sup.remove(sup.find("m:r", NS))
                for part in source:
                    sup.append(deepcopy(part))
                self.assertEqual(operator_gaps(formatter(power, None, None)), [])
                source.remove(source[0])
                unary = formatter(source, None, None)
                self.assertEqual(operator_gaps(unary), [])
                self.assertEqual("".join(semantic_run_text(r) for r in unary.iter(qn("m:r"))), "−y")

    def test_legacy_split_runs_and_both_dot_characters(self):
        source = ET.Element(qn("m:oMath"))
        for text in ("a", "·", "b⋅", "c", "-", "d"):
            ET.SubElement(ET.SubElement(source, qn("m:r")), qn("m:t")).text = text
        for formatter in (format_math, slide_math):
            with self.subTest(host=formatter.__name__):
                styled = formatter(source, "Times New Roman", 12)
                self.assertEqual(operator_gaps(styled), [
                    ("·", THIN, THIN), ("⋅", THIN, THIN), ("−", MEDIUM, MEDIUM)
                ])
                self.assertEqual("".join(semantic_run_text(r) for r in styled.iter(qn("m:r"))), "a·b⋅c−d")

    def test_powerpoint_native_math_italic_nabla_is_a_left_operand(self):
        # A native PowerPoint save may encode nabla as a styled Unicode symbol.
        source = ET.Element(qn("m:oMath"))
        ET.SubElement(ET.SubElement(source, qn("m:r")), qn("m:t")).text = "𝛻×𝐁"
        for font in ("Cambria Math", "Times New Roman"):
            styled = slide_math(source, font, 12)
            self.assertEqual(operator_gaps(styled), [("×", THIN, THIN)])
