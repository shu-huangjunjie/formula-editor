"""Find individual native equations and produce addresses suitable for unattended edits."""
import hashlib
import json
import posixpath
from dataclasses import dataclass
from io import BytesIO

from docx import Document

from .equations import parse_xml
from .office import NS, related_part, tag
from .word import equation_number_info
from .word_fonts import math_for_latex, semantic_run_text


_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_HIDDEN = {_FALLBACK, tag("w:del"), tag("w:moveFrom")}
_PARA_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
STALE = "Unknown or stale equation ID for this document. Run 'formula list' again."

# Pandoc reads the isolated Office text runs used for explicit math spaces as
# \text{...}. Return reusable LaTeX whitespace commands to the editor and CLI.
_SPACE_COMMANDS = {
    r"\text{\,}": r"\,", "\\text{\u205f}": r"\:", "\\text{\u205f\\,}": r"\;",
    r"\text{\quad}": "\\quad ", r"\text{\quad\quad}": "\\qquad ",
    "\\text{\u2060}": r"\!",
}


def _xml_key(node):
    # Prefixes and Office's revision-session stamps can change between live snapshots.
    return (node.tag, sorted((k, v) for k, v in node.attrib.items()
                             if not k.startswith("{" + NS["w"] + "}rsid")),
            node.text if node.tag in (tag("m:t"), tag("w:t"), tag("a:t")) else None,
            [_xml_key(child) for child in node if isinstance(child.tag, str)])


@dataclass
class Equation:
    id: str
    node: object
    location: dict
    part: str = ""

    @classmethod
    def at(cls, scope, address, node, location, part=""):
        data = json.dumps([scope, address, _xml_key(node)], separators=(",", ":")).encode()
        digest = hashlib.sha256(data).hexdigest()[:24]
        return cls(f"{address}-{digest}", node, location, part)


def find_equation(entries, equation_id):
    for entry in entries:
        if entry.id == equation_id:
            return entry
    raise ValueError(STALE)


def _visible(node):
    return not any(parent.tag in _HIDDEN for parent in node.iterancestors())


def _word_parts(package, main, document):
    yield main, document
    directory, filename = posixpath.split(main)
    relations = posixpath.join(directory, "_rels", filename + ".rels")
    if relations not in package.namelist():
        return
    seen = {main}
    for rel in parse_xml(package.read(relations)):
        kind = rel.get("Type", "").removeprefix(NS["r"] + "/")
        if kind not in {"header", "footer", "footnotes", "endnotes", "comments"} or rel.get("TargetMode") == "External":
            continue
        path = posixpath.normpath(posixpath.join(directory, rel.attrib["Target"])).lstrip("/")
        if path not in seen:
            seen.add(path)
            yield path, parse_xml(package.read(path))


def _word_entries(package, main, document, scope):
    for part, root in _word_parts(package, main, document):
        # A deleted duplicate can otherwise inherit its former neighbour's paragraph and index.
        revision = hashlib.sha256(package.read(part)).hexdigest()
        paragraphs = {p: i for i, p in enumerate((p for p in root.iter(tag("w:p")) if _visible(p)), 1)}
        indices = {}
        for node in root.iter(tag("m:oMath")):
            if not _visible(node):
                continue
            paragraph = next(node.iterancestors(tag("w:p")), None)
            if paragraph not in paragraphs:
                continue
            index = indices.get(paragraph, 0) + 1
            indices[paragraph] = index
            number = paragraphs[paragraph]
            location = {"part": part, "paragraph": number, "equation": index}
            address = f"w.{number}.{index}"
            yield Equation.at((scope, part, revision, paragraph.get(_PARA_ID)), address, node, location, part)


def _slide_entries(package, main, presentation, scope):
    for number, slide in enumerate(presentation.findall("p:sldIdLst/p:sldId", NS), 1):
        slide_id = int(slide.attrib["id"])
        part = related_part(package, main, rel_id=slide.attrib[tag("r:id")])
        root = parse_xml(package.read(part))
        tree = root.find("p:cSld/p:spTree", NS)
        if tree is None:
            continue
        zone_counts = {}
        revisions = {}
        for node in tree.iter(tag("m:oMath")):
            if not _visible(node) or next(node.iterancestors(tag("a14:m")), None) is None:
                continue
            shape = next(node.iterancestors(tag("p:sp"), tag("p:graphicFrame")), None)
            if shape is None:
                continue
            body = next(node.iterancestors(tag("p:txBody"), tag("a:txBody")), None)
            if body is None:
                continue
            props = shape.find("*/p:cNvPr", NS)
            if props is None:
                continue
            shape_id = int(props.attrib["id"])
            row = column = 0
            cell = next(node.iterancestors(tag("a:tc")), None)
            if cell is not None:
                tr = cell.getparent()
                row = len(list(tr.itersiblings(tag("a:tr"), preceding=True))) + 1
                column = len(list(cell.itersiblings(tag("a:tc"), preceding=True))) + 1
            key = (shape_id, row, column)
            zone = zone_counts.get(key, 0) + 1
            zone_counts[key] = zone
            location = {"slide": number, "slideId": slide_id, "shapeId": shape_id,
                        "shapeName": props.get("name", ""), "equation": zone}
            if row:
                location.update(row=row, column=column)
            address = f"p.{slide_id}.{shape_id}.{row}.{column}.{zone}"
            if key not in revisions:
                revisions[key] = hashlib.sha256(json.dumps(_xml_key(body)).encode()).hexdigest()
            yield Equation.at((scope, revisions[key]), address, node, location, part)


def package_entries(package, host, scope):
    main = related_part(package, "", rel_type="officeDocument")
    document = parse_xml(package.read(main))
    if host == "word" and document.tag == tag("w:document"):
        return _word_entries(package, main, document, scope)
    if host == "powerpoint" and document.tag == tag("p:presentation"):
        return _slide_entries(package, main, document, scope)
    raise ValueError("The Office package does not match its file type.")


def latex_previews(nodes):
    """Read the whole inventory with one Pandoc call, keeping even unreadable equations addressable."""
    if not nodes:
        return []
    try:
        import pypandoc
    except ImportError:
        return [None] * len(nodes)

    scratch = Document()
    for index, node in enumerate(nodes):
        paragraph = scratch.add_paragraph(str(index))
        paragraph._p.append(math_for_latex(node))
    stream = BytesIO()
    scratch.save(stream)
    previews = [None] * len(nodes)
    try:
        blocks = json.loads(pypandoc.convert_text(stream.getvalue(), "json", format="docx"))["blocks"]
    except (OSError, RuntimeError):
        return previews
    for block in blocks:
        items = block.get("c", [])
        if (block["t"] in ("Para", "Plain") and items and items[0]["t"] == "Str"
                and items[0]["c"].isdecimal() and int(items[0]["c"]) < len(nodes)):
            index = int(items[0]["c"])
            math = next((item["c"][1] for item in items if item["t"] == "Math"), None)
            if math and math.strip():
                for token, command in _SPACE_COMMANDS.items():
                    math = math.replace(token, command)
                previews[index] = math.strip()
    return previews


def list_result(host, entries):
    previews = latex_previews([entry.node for entry in entries])
    rows = []
    for entry, latex in zip(entries, previews):
        row = {"id": entry.id, "location": entry.location, "latex": latex,
               "text": "".join(semantic_run_text(run) for run in entry.node.iter(tag("m:r")))}
        if host == "word":
            info = equation_number_info(entry.node)
            if info is not None:
                row["number"] = info["number"]
                if info["bookmark"]:
                    row["bookmark"] = info["bookmark"]
        rows.append(row)
    return {"host": host, "count": len(rows), "equations": rows}
