import os
import posixpath
import tempfile
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
from pptx import Presentation
from pptx.util import Inches

from .equations import MATH, parse_xml
from .word import edit_word, format_math

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rels": "http://schemas.openxmlformats.org/package/2006/relationships",
    "m": MATH,
}


def tag(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def new_package(kind, inline=False):
    stream = BytesIO()
    if kind == ".docx":
        document = Document()
        if inline:
            document.add_paragraph()
        document.save(stream)
    else:
        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[6])
        deck.save(stream)
    stream.seek(0)
    return stream


def related_part(package, parent, rel_type=None, rel_id=None, optional=False):
    directory, name = posixpath.split(parent)
    path = posixpath.join(directory, "_rels", name + ".rels")
    if optional and path not in package.namelist():
        return None
    rels = parse_xml(package.read(path))
    for rel in rels:
        if rel_type and rel.get("Type") != NS["r"] + "/" + rel_type:
            continue
        if rel_id and rel.get("Id") != rel_id:
            continue
        if rel.get("TargetMode") == "External":
            continue
        return posixpath.normpath(posixpath.join(directory, rel.attrib["Target"])).lstrip("/")
    if not optional:
        raise ValueError("Missing Office package relationship.")


def write_changed_parts(package, path, roots):
    with ZipFile(path, "w") as result:
        result.comment = package.comment
        for item in package.infolist():
            root = roots.get(item.filename)
            data = (ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                    if root is not None else package.read(item))
            result.writestr(item, data)


def write_changed_part(package, path, part, root):
    write_changed_parts(package, path, {part: root})


_SCRIPTS = (("latin", "ascii"), ("ea", "eastAsia"), ("cs", "cs"))
_SLIDE_STYLE = "_formulaEditorDrawingStyle"


def _read_slide_styles(source):
    styles = []
    for drawing in list(source.iter(tag("a:rPr"))):
        run = drawing.getparent()
        if run.tag not in (tag("m:r"), tag("m:ctrlPr")):
            continue
        # The formatter can split this run into several pieces. Each copy must
        # inherit the original color, language, links and other DrawingML properties.
        run.set(_SLIDE_STYLE, str(len(styles)))
        styles.append(drawing)
        word = ET.Element(tag("w:rPr"))
        fonts = ET.Element(tag("w:rFonts"))
        for script, attr in _SCRIPTS:
            family = drawing.find("a:" + script, NS)
            if family is not None and family.get("typeface"):
                fonts.set(tag("w:" + attr), family.get("typeface"))
        if fonts.attrib:
            word.append(fonts)
        normal = run.find("m:rPr/m:nor", NS) is not None
        for flag in ("b", "i", "noProof"):
            value = drawing.get(flag)
            if value is not None and (normal or flag == "noProof" or value in ("1", "true")):
                ET.SubElement(word, tag("w:" + flag)).set(tag("w:val"), value)
        run.replace(drawing, word)
    return styles


def _drawing_face(drawing, script, family):
    existing = drawing.find("a:" + script, NS)
    if existing is not None and existing.get("typeface") == family:
        return
    replacement = ET.Element(tag("a:" + script), typeface=family)
    if existing is not None:
        drawing.replace(existing, replacement)
        return
    order = ("latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst")
    following = {tag("a:" + key) for key in order[order.index(script) + 1:]}
    before = next((node for node in drawing if node.tag in following), None)
    if before is None:
        drawing.append(replacement)
    else:
        before.addprevious(replacement)


def slide_math(equation, font, font_size):
    """Use the same formatter for new OMML and existing native PowerPoint math."""
    source = deepcopy(equation)
    styles = _read_slide_styles(source)
    formatted = format_math(source, font, font_size)
    for word in list(formatted.iter(tag("w:rPr"))):
        run = word.getparent()
        index = run.attrib.pop(_SLIDE_STYLE, None)
        drawing = deepcopy(styles[int(index)]) if index is not None else ET.Element(tag("a:rPr"))
        size = word.find("w:sz", NS)
        if size is not None:
            drawing.set("sz", str(int(size.get(tag("w:val"))) * 50))
        for flag in ("b", "i", "noProof"):
            item = word.find("w:" + flag, NS)
            if item is not None:
                drawing.set(flag, "0" if item.get(tag("w:val")) in ("0", "off", "false") else "1")
            elif drawing.get(flag) in ("1", "true") and font is not None:
                drawing.attrib.pop(flag)
        families = word.find("w:rFonts", NS)
        if families is not None:
            for script, attr in _SCRIPTS:
                family = families.get(tag("w:" + attr))
                if family:
                    _drawing_face(drawing, script, family)
            if drawing.find("a:sym", NS) is not None and families.get(tag("w:ascii")):
                _drawing_face(drawing, "sym", families.get(tag("w:ascii")))
        run.replace(word, drawing)
    return formatted


def edit_slide(xml, equation, page_width, page_height, x, y, clipboard_fragment=False,
               font=None, font_size=None):
    tree = xml.find("p:cSld/p:spTree", NS)
    if tree is None:
        raise ValueError("Slide is missing its shape tree.")
    left, top = Inches(x), Inches(y)
    if left >= page_width or top >= page_height:
        raise ValueError("Equation position is outside the slide.")
    # Use the PowerPoint text-box model to construct the surrounding DrawingML.
    scratch = Presentation()
    shapes = scratch.slides.add_slide(scratch.slide_layouts[6]).shapes
    shape = shapes.add_textbox(left, top, min(Inches(5), page_width-left),
                               min(Inches(1), page_height-top))
    ids = [int(node.get("id")) for node in tree.iter(tag("p:cNvPr"))]
    shape_id = max(ids, default=0) + 1
    shape.name = f"Formula {shape_id}"
    shape._element.nvSpPr.cNvPr.set("id", str(shape_id))
    equation = slide_math(equation, font, font_size)
    paragraph = shape.text_frame.paragraphs[0]._p
    wrapper = ET.SubElement(paragraph, tag("a14:m"), nsmap={"a14": NS["a14"]})
    ET.SubElement(wrapper, tag("m:oMathPara")).append(equation)
    if clipboard_fragment:
        # PowerPoint copies a paragraph break when its entire contents are selected.
        # Give the scratch equation real run boundaries so only the math zone is copied.
        for index in (0, 2):
            padding = ET.Element(tag("a:r"))
            ET.SubElement(padding, tag("a:t")).text = "|"
            paragraph.insert(index, padding)
    extension = tree.find("p:extLst", NS)
    tree.insert(tree.index(extension) if extension is not None else len(tree), shape._element)


def insert_equation(source, output, equation, *, slide=None, paragraph=None, x=None, y=None,
                    clipboard_fragment=False, layout=None, numbered=False, font=None, font_size=None,
                    chapter=None, chapter_sep=".", label=None):
    kind = output.suffix.lower()
    if kind not in (".docx", ".pptx") or source and source.suffix.lower() != kind:
        raise ValueError("Use matching .docx or .pptx paths.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    if kind == ".docx" and any(value is not None for value in (slide, x, y)):
        raise ValueError("--slide, --x and --y apply only to PowerPoint.")
    if kind == ".pptx" and paragraph is not None:
        raise ValueError("--paragraph applies only to Word.")
    if kind == ".pptx" and (numbered or layout is not None or chapter is not None or label is not None):
        raise ValueError("--layout, --numbered, --chapter and --label apply only to Word .docx files.")
    bookmark = None
    with ZipFile(source or new_package(kind, inline=paragraph is not None)) as package:
        main = related_part(package, "", rel_type="officeDocument")
        root = parse_xml(package.read(main))
        target = main
        if kind == ".docx":
            number_font = font or "Cambria Math"
            if (numbered or chapter is not None) and not font:
                settings = related_part(package, main, rel_type="settings", optional=True)
                if settings:
                    face = parse_xml(package.read(settings)).find("m:mathPr/m:mathFont", NS)
                    if face is not None:
                        number_font = face.get(tag("m:val")) or number_font
            bookmark = edit_word(root, equation, paragraph, layout=layout, numbered=numbered,
                                 font=font, font_size=font_size, number_font=number_font,
                                 chapter=chapter, chapter_sep=chapter_sep, label=label)
        else:
            slides = root.findall("p:sldIdLst/p:sldId", NS)
            number = 1 if slide is None else slide
            if not 1 <= number <= len(slides):
                raise ValueError(f"Slide {number} is outside the presentation ({len(slides)} slides).")
            size = root.find("p:sldSz", NS)
            target = related_part(package, main, rel_id=slides[number-1].attrib[tag("r:id")])
            root = parse_xml(package.read(target))
            edit_slide(root, equation, int(size.attrib["cx"]), int(size.attrib["cy"]),
                       0.5 if x is None else x, 0.5 if y is None else y, clipboard_fragment, font, font_size)
        # Publish only the completed archive. Linking also rejects competing writers.
        with tempfile.NamedTemporaryFile(dir=output.parent, delete=False) as handle:
            temporary = Path(handle.name)
        try:
            write_changed_part(package, temporary, target, root)
            if os.name == "nt":
                os.rename(temporary, output)
            else:
                os.link(temporary, output)
        finally:
            temporary.unlink(missing_ok=True)
    return bookmark
