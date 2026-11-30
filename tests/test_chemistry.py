"""Tests for ChemType (\\ce{...} and \\pu{...}) compilation and Office Math formatting."""
import unittest

from docx.oxml.ns import qn

from formula_editor.chemistry import chem_to_latex, expand_chemistry, unit_to_latex
from formula_editor.equations import to_office_math
from formula_editor.office import NS, slide_math
from formula_editor.word import format_math
from formula_editor.word_fonts import semantic_run_text


class ChemistryTests(unittest.TestCase):
    def test_expand_chemistry_leaves_plain_latex_untouched(self):
        plain = r"\frac{-b \pm \sqrt{b^2 - 4ac}}{2a} + \centerdot"
        self.assertEqual(expand_chemistry(plain), plain)

    def test_common_chemical_equations_and_upright_elements(self):
        cases = [
            (r"\ce{H2O}", r"\text{H}_{2}\text{O}"),
            (r"\ce{2H2 + O2 -> 2H2O}", r"2\text{H}_{2} + \text{O}_{2} \longrightarrow 2\text{H}_{2}\text{O}"),
            (r"\ce{Fe^2+ + SO4^2- -> FeSO4}", r"\text{Fe}^{2+} + \text{SO}_{4}^{2-} \longrightarrow \text{FeSO}_{4}"),
            (r"\ce{H+ + OH- <=> H2O}", r"\text{H}^{+} + \text{OH}^{-} \rightleftharpoons \text{H}_{2}\text{O}"),
            (r"\ce{^{238}_{92}U -> ^{234}_{90}Th + ^{4}_{2}He}",
             r"{}^{238}_{92}\text{U} \longrightarrow {}^{234}_{90}\text{Th} + {}^{4}_{2}\text{He}"),
            (r"\ce{CuSO4.5H2O}", r"\text{CuSO}_{4}\cdot 5\text{H}_{2}\text{O}"),
            (r"\ce{CaCO3 v + H2 ^}", r"\text{CaCO}_{3} \downarrow + \text{H}_{2} \uparrow"),
            (r"\ce{H-C#C-H}", r"\text{H}\text{-}\text{C}\equiv \text{C}\text{-}\text{H}"),
            (r"\ce{1/2 O2(g)}", r"\frac{1}{2} \text{O}_{2}\,(\text{g})"),
        ]
        for source, expected in cases:
            with self.subTest(source=source):
                self.assertEqual(expand_chemistry(source), expected)
                omml = to_office_math(source, "latex")
                self.assertEqual(omml.tag, qn("m:oMath"))

    def test_reaction_arrows_with_conditions_and_upright_single_letter_elements(self):
        tex = expand_chemistry(r"\ce{N2 + 3H2 <=>[催化剂][高温高压] 2NH3}")
        self.assertIn(r"\rightleftharpoons", tex)
        self.assertIn(r"\text{催化剂}", tex)
        self.assertIn(r"\text{高温高压}", tex)
        omml = to_office_math(r"\ce{2KClO3 ->[MnO2][\Delta] 2KCl + 3O2 ^}", "latex")
        formatted = format_math(omml, "Times New Roman", 12)
        seen = set()
        for run in formatted.iter(qn("m:r")):
            text = semantic_run_text(run)
            if text in ("KClO", "KCl", "O", "MnO"):
                seen.add(text)
                # Upright normal run: m:nor is set and w:i is absent or 0.
                self.assertIsNotNone(run.find("m:rPr/m:nor", NS))
                italic = run.find("w:rPr/w:i", NS)
                self.assertTrue(italic is None or italic.get(qn("w:val")) == "0")
                self.assertEqual(run.find("w:rPr/w:rFonts", NS).get(qn("w:ascii")), "Times New Roman")
        self.assertEqual(seen, {"KClO", "KCl", "O", "MnO"})

    def test_physical_units_and_direct_chem_format(self):
        self.assertEqual(unit_to_latex("9.8 m/s^2"), r"9.8\,\text{m}/\text{s}^{2}")
        self.assertEqual(unit_to_latex("1.2e-3 kJ mol-1"), r"1.2 \times 10^{-3}\,\text{kJ}\,\text{mol}^{-1}")
        omml = to_office_math(r"2H2 + O2 ->[\Delta] 2H2O", "chem")
        self.assertIsNotNone(slide_math(omml, "Times New Roman", 14))
        self.assertIsNotNone(to_office_math(r"\Delta H = \pu{-285.8 kJ mol-1}", "latex"))

    def test_unclosed_brace_raises(self):
        with self.assertRaises(ValueError):
            expand_chemistry(r"\ce{H2O")
        with self.assertRaises(ValueError):
            chem_to_latex("   ")

    def test_chinese_annotations_variable_conditions_and_compact_double_bond(self):
        cjk = expand_chemistry(r"\ce{3Cu + 8HNO3(稀) -> 3Cu(NO3)2 + 2NO ^ + 4H2O}")
        self.assertIn(r"(\text{稀})", cjk)
        self.assertIsNotNone(to_office_math(r"\ce{3Cu + 8HNO3(稀) -> 3Cu(NO3)2 + 2NO ^ + 4H2O}", "latex"))

        cond = expand_chemistry(r"\ce{A + B ->[T_1][p_1] C}")
        self.assertIn(r"\overset{T_1}", cond)
        self.assertIn(r"\underset{p_1}", cond)

        hydrate_var = expand_chemistry(r"\ce{Fe2O3.xH2O}")
        self.assertEqual(hydrate_var, r"\text{Fe}_{2}\text{O}_{3}\cdot x\text{H}_{2}\text{O}")

        # Double bond '=' inside CH2=CH2 should stay compact (not boxed as wide math equality)
        alkene = format_math(to_office_math(r"\ce{CH2=CH2 + H2 ->[Ni] CH3-CH3}", "latex"), "Times New Roman", 12)
        self.assertEqual(len(alkene.findall(".//m:box", NS)), 0)


if __name__ == "__main__":
    unittest.main()
