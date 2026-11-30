import json
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock
from zipfile import ZipFile

from lxml import etree as ET

from formula_editor.equations import to_office_math
from formula_editor.office import NS, insert_equation, tag
from formula_editor.ribbon import editor_app, read_selection
from formula_editor.server import create_app
from formula_editor.word_fonts import semantic_run_text


class EditorStyleTests(unittest.TestCase):
    headers = {"X-Formula-Editor": "1"}

    def test_mixed_family_is_selectable_and_preserved_on_content_edit(self):
        insert_equation(None, self.folder / "selection.pptx", to_office_math("x+1", "latex"))
        (self.folder / "context.json").write_text(json.dumps(
            {"font": None, "fontSize": 12, "preserveFont": "Times New Roman"}), encoding="utf-8")
        client = self.client(editor_app(self.folder, "powerpoint", "edit", Mock()))
        self.assertIsNone(client.get("/api/ribbon").get_json()["font"])
        response = client.post("/api/ribbon", headers=self.headers,
                               data={"action": "apply", "latex": r"\nabla\times x", "font": ""})
        self.assertEqual(response.status_code, 200)
        with ZipFile(self.folder / "result.pptx") as package:
            slide = ET.fromstring(package.read("ppt/slides/slide1.xml"))
            for r in slide.iter(tag("m:r")):
                face = "Times New Roman" if semantic_run_text(r) == "x" else "Symbol"
                self.assertEqual(r.find("a:rPr/a:latin", NS).get("typeface"), face)
                self.assertEqual(r.find("a:rPr/a:cs", NS).get("typeface"), "Times New Roman")

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def client(self, app):
        app.config["STYLE_DATABASE"] = self.folder / "profiles" / "styles.sqlite3"
        return app.test_client()

    def test_new_editor_defaults_can_be_overridden_or_cleared(self):
        expected = {"font": "Times New Roman", "fontSize": 12}
        for host in ("word", "powerpoint"):
            info = self.client(editor_app(self.folder, host, "insert", Mock())).get("/api/ribbon").get_json()
            self.assertEqual({key: info[key] for key in expected}, expected)
        client = self.client(create_app())
        for form, family, half_points in (({}, "Times New Roman", "24"), ({"fontSize": "16"}, "Times New Roman", "32"),
                                          ({"font": "Arial", "fontSize": ""}, "Arial", None),
                                          ({"font": "", "fontSize": ""}, None, None)):
            with self.subTest(form=form):
                res = client.post("/api/insert", headers=self.headers, data={"host": "word", "latex": "x", **form})
                self.assertEqual(res.status_code, 200)
                with ZipFile(BytesIO(res.data)) as pkg:
                    run = ET.fromstring(pkg.read("word/document.xml")).find(".//m:r", NS)
                fonts, size = run.find("w:rPr/w:rFonts", NS), run.find("w:rPr/w:sz", NS)
                self.assertEqual(fonts.get(tag("w:ascii")) if fonts is not None else None, family)
                self.assertEqual(size.get(tag("w:val")) if size is not None else None, half_points)

    def test_templates_survive_a_new_editor_and_do_not_overwrite_names(self):
        web = self.client(create_app())
        style = {"name": "论文正文", "font": "Times New Roman", "fontSize": 14.5}
        self.assertEqual(web.post("/api/styles", headers=self.headers, data=style).get_json()["template"], style)
        office = self.client(editor_app(self.folder, "word", "insert", Mock()))
        self.assertIn(style, office.get("/api/styles").get_json()["templates"])
        slides = self.client(editor_app(self.folder, "powerpoint", "insert", Mock()))
        self.assertIn(style, slides.get("/api/styles").get_json()["templates"])
        for invalid in ({"fontSize": 12.25}, {"name": " "}, {"font": "", "fontSize": ""}):
            with self.subTest(invalid=invalid):
                response = office.post("/api/styles", headers=self.headers, data={**style, **invalid})
                self.assertEqual(response.status_code, 400)
        self.assertEqual(office.post("/api/styles", headers=self.headers, data={**style, "fontSize": 32}).status_code, 409)
        self.assertEqual(web.get("/api/styles").get_json()["templates"], [style])

    def test_style_only_commit_uses_original_math(self):
        native = self.folder / "selection.pptx"
        insert_equation(None, native, to_office_math(r"\frac{x}{y}", "latex"))
        (self.folder / "context.json").write_text('{"font":"Arial","fontSize":18}', encoding="utf-8")
        session = self.client(editor_app(self.folder, "powerpoint", "edit", Mock()))
        initial = session.get("/api/ribbon").get_json()
        self.assertEqual((initial["font"], initial["fontSize"]), ("Arial", 18))
        action = {"action": "apply", "latex": initial["latex"], "font": "Times New Roman", "fontSize": 32}
        self.assertEqual(session.post("/api/ribbon", headers=self.headers, data=action).status_code, 200)
        decision = json.loads((self.folder / "apply.json").read_text())
        self.assertEqual(decision, {"font": "Times New Roman", "fontSize": 32, "replace": False})
        self.assertFalse((self.folder / "result.pptx").exists())

    def test_download_styles_are_native_in_both_hosts(self):
        client = self.client(create_app())
        for host in ("word", "powerpoint"):
            with self.subTest(host=host):
                response = client.post("/api/insert", headers=self.headers,
                                       data={"host": host, "latex": r"\frac{x}{y}", "font": "Times New Roman",
                                             "fontSize": "15.5"})
                self.assertEqual(response.status_code, 200)
                with ZipFile(BytesIO(response.data)) as package:
                    part = "word/document.xml" if host == "word" else "ppt/slides/slide1.xml"
                    math = ET.fromstring(package.read(part)).find(".//m:oMath", NS)
                self.assertIsNotNone(math.find("m:f", NS))
                for run in math.findall(".//m:r", NS):
                    if host == "word":
                        self.assertEqual(run.find("w:rPr/w:sz", NS).get(tag("w:val")), "31")
                        self.assertEqual(run.find("w:rPr/w:rFonts", NS).get(tag("w:ascii")), "Times New Roman")
                    else:
                        self.assertIsNone(run.find("w:rPr", NS))
                        self.assertEqual(run.find("a:rPr", NS).get("sz"), "1550")
                        self.assertEqual(run.find("a:rPr/a:latin", NS).get("typeface"), "Times New Roman")

    def test_presentation_selection_reads_the_addressed_shape_and_zone(self):
        first = self.folder / "first.pptx"
        second = self.folder / "second.pptx"
        insert_equation(None, first, to_office_math("x", "latex"))
        insert_equation(first, second, to_office_math("y", "latex"))
        with ZipFile(second) as source, ZipFile(self.folder / "selection.pptx", "w") as result:
            for item in source.infolist():
                data = source.read(item)
                if item.filename == "ppt/slides/slide1.xml":
                    slide = ET.fromstring(data)
                    selected = slide.findall(".//p:sp", NS)[-1]
                    shape_id = int(selected.find("p:nvSpPr/p:cNvPr", NS).get("id"))
                    wrapper = ET.fromstring(ET.tostring(selected.find(".//a14:m", NS)))
                    wrapper.find(".//m:t", NS).text = "z"
                    selected.find("p:txBody/a:p", NS).append(wrapper)
                    data = ET.tostring(slide)
                result.writestr(item, data)
        (self.folder / "selection-index.json").write_text(json.dumps({"slide": 1, "shape": shape_id, "zone": 2}))
        self.assertEqual(read_selection(self.folder, "powerpoint"), "z")

    def test_powerpoint_edit_recovers_variables_after_paste(self):
        source = self.folder / "source.pptx"
        insert_equation(None, source, to_office_math(r"x+\text{tag}", "latex"), font="Arial", font_size=18)
        with ZipFile(source) as before, ZipFile(self.folder / "selection.pptx", "w") as after:
            for item in before.infolist():
                data = before.read(item)
                if item.filename == "ppt/slides/slide1.xml":
                    slide = ET.fromstring(data)
                    for run in slide.findall(".//a:rPr", NS):
                        run.attrib.pop("noProof", None)
                    data = ET.tostring(slide)
                after.writestr(item, data)
        self.assertIn(r"x + \text{tag}", read_selection(self.folder, "powerpoint"))
