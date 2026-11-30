"""Tests for document diagnostics, repair, batch folder processing, CLI commands, and server APIs."""
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement, parse_xml as word_xml
from docx.oxml.ns import qn
from pptx import Presentation

from formula_editor.cli import main
from formula_editor.diagnose import batch_directory, diagnose_directory, diagnose_file, repair_file
from formula_editor.equations import to_office_math
from formula_editor.file_edit import insert_reference_file
from formula_editor.office import insert_equation
from formula_editor.server import create_app


class DiagnoseAndBatchTests(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def _build_problematic_docx(self, path):
        step1 = self.root / "_step1.docx"
        step2 = self.root / "_step2.docx"
        doc = Document()
        doc.add_paragraph("Intro")
        doc.add_paragraph("See ref: ")
        # Inject a legacy MathType OLE object in paragraph 3
        p_ole = doc.add_paragraph()
        ole_run = word_xml(
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:o="urn:schemas-microsoft-com:office:office">'
            '<w:object><o:OLEObject Type="Embed" ProgID="Equation.DSMT4"/></w:object>'
            '</w:r>'
        )
        p_ole._p.append(ole_run)
        # Inject a broken cross-reference in paragraph 4
        p_bad = doc.add_paragraph("Broken ref: ")
        bad_fld = OxmlElement("w:fldSimple")
        bad_fld.set(qn("w:instr"), r" REF EQ_missing \h ")
        r_bad = OxmlElement("w:r")
        t_bad = OxmlElement("w:t")
        t_bad.text = "(99)"
        r_bad.append(t_bad)
        bad_fld.append(r_bad)
        p_bad._p.append(bad_fld)
        doc.save(step1)

        # Insert an equation styled with Cambria Math 18pt and numbered with bookmark
        insert_equation(
            step1, step2, to_office_math(r"a+b=c", "latex"),
            paragraph=1, layout="display", numbered=True, chapter=1, label="eq_main",
            font="Cambria Math", font_size=18,
        )
        # Insert a reference to eq_main in paragraph 2, then intentionally corrupt its cached text
        insert_reference_file(step2, path, target="eq_main", paragraph=2, prefix="式 ")
        d = Document(path)
        for fld in d._element.iter(qn("w:fldSimple")):
            if "REF eq_main" in (fld.get(qn("w:instr")) or ""):
                fld.find(".//" + qn("w:t")).text = "(9.9)"
        d.save(path)

    def test_diagnose_and_repair_word_document(self):
        doc_path = self.root / "paper.docx"
        repaired_path = self.root / "paper_fixed.docx"
        self._build_problematic_docx(doc_path)

        report = diagnose_file(doc_path, target_font="Times New Roman", target_size=12)
        codes = {issue["code"] for issue in report["issues"]}
        self.assertIn("LEGACY_OLE_EQUATION", codes)
        self.assertIn("BROKEN_CROSS_REFERENCE", codes)
        self.assertIn("STALE_CROSS_REFERENCE", codes)
        self.assertIn("FONT_MISMATCH", codes)
        self.assertIn("SIZE_MISMATCH", codes)
        self.assertIn("NUMBER_STYLE_MISMATCH", codes)
        self.assertEqual(report["summary"]["nativeEquations"], 1)
        self.assertEqual(report["summary"]["legacyOleEquations"], 1)

        res = repair_file(doc_path, repaired_path, font="Times New Roman", font_size=12)
        self.assertEqual(res["count"], 1)
        self.assertGreaterEqual(res["fixedIssues"], 3)

        after = diagnose_file(repaired_path, target_font="Times New Roman", target_size=12)
        after_codes = {issue["code"] for issue in after["issues"]}
        # Auto-fixable issues are resolved
        for fixed_code in ("FONT_MISMATCH", "SIZE_MISMATCH", "MISSING_OPERATOR_SPACING",
                           "NUMBER_STYLE_MISMATCH", "STALE_CROSS_REFERENCE"):
            self.assertNotIn(fixed_code, after_codes)
        # Non-auto-fixable legacy OLE & broken bookmark remain reported honestly
        self.assertIn("LEGACY_OLE_EQUATION", after_codes)
        self.assertIn("BROKEN_CROSS_REFERENCE", after_codes)

    def test_directory_diagnose_and_batch_repair(self):
        in_dir = self.root / "batch_in"
        sub_dir = in_dir / "nested"
        out_dir = self.root / "batch_out"
        sub_dir.mkdir(parents=True)

        w_file = in_dir / "a.docx"
        p_file = sub_dir / "b.pptx"
        temp_lock = in_dir / "~$ignored.docx"
        temp_lock.write_bytes(b"not a zip")

        insert_equation(None, w_file, to_office_math(r"\nabla\cdot\mathbf{E}=0", "latex"),
                        font="Cambria Math", font_size=16)
        insert_equation(None, p_file, to_office_math(r"x+y=z", "latex"),
                        font="Arial", font_size=20)

        diag = diagnose_directory(in_dir, recursive=True)
        self.assertEqual(diag["fileCount"], 2)
        self.assertEqual(diag["totals"]["nativeEquations"], 2)
        self.assertGreaterEqual(diag["totals"]["autoFixable"], 2)

        batched = batch_directory(in_dir, out_dir, recursive=True, font="Times New Roman", font_size=12)
        self.assertEqual(batched["processedFiles"], 2)
        self.assertEqual(batched["failedFiles"], 0)
        self.assertTrue((out_dir / "a.docx").is_file())
        self.assertTrue((out_dir / "nested" / "b.pptx").is_file())

        after = diagnose_directory(out_dir, recursive=True)
        self.assertEqual(after["totals"]["warnings"], 0)
        self.assertEqual(after["totals"]["errors"], 0)

    def test_cli_new_subcommands_end_to_end(self):
        doc = self.root / "cli.docx"

        def run_cli(*argv):
            buf = io.StringIO()
            with patch("sys.argv", ["formula", *argv]), redirect_stdout(buf):
                code = main()
            self.assertEqual(code, 0, argv)
            return json.loads(buf.getvalue())

        # Insert chemistry equation with chapter numbering & bookmark
        r1 = run_cli("insert", "--output", str(doc), "--chem", r"2H2 + O2 ->[\Delta] 2H2O",
                     "--chapter", "1", "--label", "eq:water")
        self.assertTrue(r1["ok"])
        self.assertEqual(r1["bookmark"], "eq_water")

        # Insert cross-reference
        r2 = run_cli("ref", "--file", str(doc), "--target", "eq:water", "--prefix", "见式 ")
        self.assertEqual(r2["display"], "(1.1)")

        # Diagnose clean document
        r3 = run_cli("diagnose", "--file", str(doc))
        self.assertEqual(r3["summary"]["nativeEquations"], 1)
        self.assertEqual(r3["summary"]["crossReferences"], 1)
        self.assertEqual(r3["summary"]["errors"], 0)

    def test_server_new_endpoints(self):
        app = create_app()
        app.config["STYLE_DATABASE"] = self.root / "styles.sqlite3"
        client = app.test_client()
        headers = {"X-Formula-Editor": "1"}

        # Style save + delete
        self.assertEqual(
            client.post("/api/styles", headers=headers, data={"name": "临时", "font": "Arial", "fontSize": "14"}).status_code,
            201,
        )
        self.assertEqual(client.delete("/api/styles/临时", headers=headers).status_code, 200)
        self.assertEqual(client.delete("/api/styles/临时", headers=headers).status_code, 404)

        # Chem preview
        chem = client.post("/api/chem/preview", headers=headers, data={"chem": "H2O + CO2 <=> H2CO3"}).get_json()
        self.assertTrue(chem["ok"])
        self.assertIn(r"\rightleftharpoons", chem["expanded"])

        # OCR status
        status = client.get("/api/ocr/status").get_json()
        self.assertTrue(status["ok"])
        self.assertIn("localAvailable", status)

        # Inspect -> file-edit -> repair round trip
        sample = self.root / "web_sample.docx"
        insert_equation(None, sample, to_office_math("x+1=2", "latex"), font="Cambria Math", font_size=18)
        raw = sample.read_bytes()

        insp = client.post(
            "/api/inspect", headers=headers,
            data={"file": (io.BytesIO(raw), "web_sample.docx"), "font": "Times New Roman", "fontSize": "12"},
        ).get_json()
        self.assertTrue(insp["ok"])
        self.assertEqual(insp["summary"]["nativeEquations"], 1)
        eq_id = insp["equations"][0]["id"]

        edited_resp = client.post(
            "/api/file-edit", headers=headers,
            data={"file": (io.BytesIO(raw), "web_sample.docx"), "id": eq_id, "latex": r"\frac{a}{b}"},
        )
        self.assertEqual(edited_resp.status_code, 200)
        repaired_resp = client.post(
            "/api/repair", headers=headers,
            data={"file": (io.BytesIO(edited_resp.data), "web_sample.docx"), "font": "Times New Roman", "fontSize": "12"},
        )
        self.assertEqual(repaired_resp.status_code, 200)
        insp2 = client.post(
            "/api/inspect", headers=headers,
            data={"file": (io.BytesIO(repaired_resp.data), "web_sample.docx"), "font": "Times New Roman", "fontSize": "12"},
        ).get_json()
        self.assertEqual(insp2["summary"]["warnings"], 0)
        self.assertEqual(insp2["equations"][0]["latex"], r"\frac{a}{b}")

        # MathML export endpoint
        mml = client.post("/api/mathml", headers=headers, data={"latex": r"\ce{H2O}"}).get_json()
        self.assertTrue(mml["ok"])
        self.assertIn("<math", mml["mathml"])

        # Update info endpoint
        upd = client.get("/api/update/info").get_json()
        self.assertTrue(upd["ok"])
        self.assertTrue(upd["version"])

        # Multi-file batch inspect + batch repair ZIP download
        b1 = client.post(
            "/api/batch-inspect", headers=headers,
            data={
                "files": [
                    (io.BytesIO(raw), "doc1.docx"),
                    (io.BytesIO(repaired_resp.data), "doc2.docx"),
                ],
                "font": "Times New Roman",
                "fontSize": "12",
            },
        ).get_json()
        self.assertTrue(b1["ok"])
        self.assertEqual(b1["fileCount"], 2)

        b_zip = client.post(
            "/api/batch-repair", headers=headers,
            data={
                "files": [
                    (io.BytesIO(raw), "doc1.docx"),
                    (io.BytesIO(repaired_resp.data), "doc2.docx"),
                ],
                "font": "Times New Roman",
                "fontSize": "12",
            },
        )
        self.assertEqual(b_zip.status_code, 200)
        with ZipFile(io.BytesIO(b_zip.data)) as z:
            self.assertEqual(sorted(z.namelist()), ["doc1.formatted.docx", "doc2.formatted.docx"])

    def test_diagnose_detects_duplicate_and_gapped_numbers(self):
        doc_path = self.root / "dup_gap.docx"
        doc = Document()
        for label in ("(1)", "(1)", "(3)"):
            tbl = doc.add_table(1, 3)
            tbl.cell(0, 1).paragraphs[0]._p.append(to_office_math("x=1", "latex"))
            tbl.cell(0, 2).paragraphs[0].text = label
        doc.save(doc_path)
        rep = diagnose_file(doc_path)
        codes = {i["code"] for i in rep["issues"]}
        self.assertIn("DUPLICATE_EQUATION_NUMBER", codes)
        self.assertIn("NUMBER_SEQUENCE_GAP", codes)


if __name__ == "__main__":
    unittest.main()
