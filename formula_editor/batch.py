"""Format native equations directly, with a single package commit or Office donor."""
import re
import sys
from pathlib import Path

from lxml import etree as ET

from .catalog import package_entries
from .equations import parse_xml
from .file_edit import file_scope, package_update
from .office import NS, _drawing_face, slide_math, tag
from .styles import DEFAULT_STYLE, read_style
from .word import NUMBER_LABEL, format_math, format_right_number


def _label_runs(runs, font, size):
    for run in runs:
        if run.tag == tag("a:r"):
            props = run.find(tag("a:rPr"))
            if props is None:
                props = ET.Element(tag("a:rPr"))
                run.insert(0, props)
        else:
            props = run
        props.set("sz", str(round(size * 100)))
        for script in ("latin", "ea", "cs"):
            _drawing_face(props, script, font)
        if props.find(tag("a:sym")) is not None:
            _drawing_face(props, "sym", font)


def _bounds(shape):
    transform = shape.find("p:spPr/a:xfrm", NS)
    if transform is None or transform.get("rot", "0") != "0":
        return None
    offset, extent = transform.find(tag("a:off")), transform.find(tag("a:ext"))
    if offset is None or extent is None:
        return None
    return int(offset.get("x")), int(offset.get("y")), int(extent.get("cx")), int(extent.get("cy"))


def _slide_numbers(root, slide_id, font, size, manifest):
    shapes = list(root.iter(tag("p:sp")))
    rows = {}
    for shape in shapes:
        if shape.find("p:txBody//a14:m", NS) is not None:
            box = _bounds(shape)
            if box:
                rows.setdefault(shape.getparent(), []).append(box)
    for shape in shapes:
        props = shape.find("p:nvSpPr/p:cNvPr", NS)
        body = shape.find("p:txBody", NS)
        if props is None or body is None:
            continue
        text = "".join(body.itertext(tag("a:t"))).strip()
        if not NUMBER_LABEL.fullmatch(text) or body.find(".//m:oMath", NS) is not None:
            continue
        if not re.match(r"(?:公式编号|equation\s*number)(?:\s|\d|$)", props.get("name", ""), re.I):
            # For unnamed labels require a right-aligned, separate text box on the
            # same equation row. Group-local coordinates must have the same parent.
            box = _bounds(shape)
            if (not box or shape.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None
                    or body.find("a:p/a:pPr[@algn='r']", NS) is None):
                continue
            x, y, width, height = box
            if not any(x + width / 2 >= ex + ew and abs(y + height / 2 - ey - eh / 2) <= min(height, eh) / 2
                       for ex, ey, ew, eh in rows.get(shape.getparent(), ())):
                continue
        _label_runs(body.iter(tag("a:r"), tag("a:defRPr"), tag("a:endParaRPr")), font, size)
        if manifest is not None:
            ET.SubElement(manifest, "number", slideId=str(slide_id), shapeId=props.get("id"))


def _trailing_number(wrapper, entry, font, size, manifest):
    # A number can also follow the math zone in the same text paragraph.
    rest = list(wrapper.itersiblings())
    if any(r.tag not in (tag("a:r"), tag("a:endParaRPr")) for r in rest):
        return
    text = "".join(r.findtext(tag("a:t"), "") for r in rest)
    if not NUMBER_LABEL.fullmatch(text.strip()):
        return
    _label_runs(rest, font, size)
    if manifest is not None:
        el = ET.SubElement(manifest, "number", **_address(entry))
        el.text = text


def _address(entry):
    return {k: str(entry.location[k]) for k in ("slideId", "shapeId", "row", "column", "equation")
            if k in entry.location}


def _guard(wrapper):
    # PowerPoint uses these boundaries to copy just the native zone from a hidden donor.
    for adjacent in (wrapper.addprevious, wrapper.addnext):
        marker = ET.Element(tag("a:r"))
        ET.SubElement(marker, tag("a:t")).text = "|"
        adjacent(marker)


def format_all_file(source, output=None, size=DEFAULT_STYLE["fontSize"], *, manifest=None, original=False):
    style = read_style({"fontSize": size}, new_equation=True)
    font, size = style["font"], style["fontSize"]
    with package_update(source, output) as (package, host, destination, changes):
        entries = list(package_entries(package, host, file_scope(source)))
        slides, wrappers = {}, {}
        for entry in entries:
            node = entry.node
            root = node.getroottree().getroot()
            changes[entry.part] = root
            if host == "powerpoint":
                slides[root] = entry.location["slideId"]
                wrapper = next(node.iterancestors(tag("a14:m")))
                wrappers[wrapper] = entry
                if manifest is not None:
                    ET.SubElement(manifest, "equation", **_address(entry))
            if original:
                continue
            if host == "word":
                format_right_number(node, font, size)
            formatter = format_math if host == "word" else slide_math
            formatted = formatter(node, font, size)
            formatted.tail = node.tail
            node.getparent().replace(node, formatted)
        if not original:
            for root, slide_id in slides.items():
                _slide_numbers(root, slide_id, font, size, manifest)
            for wrapper, entry in wrappers.items():
                _trailing_number(wrapper, entry, font, size, manifest)
        if manifest is not None:
            for wrapper in wrappers:
                _guard(wrapper)
    return {"host": host, "count": len(entries), **style, "output": str(destination)}


def _office_request():
    # The add-in sends all Word equations together, or a snapshot of the open presentation.
    request = parse_xml(sys.stdin.buffer.read())
    if request.tag != "batch" or request.getroottree().docinfo.doctype:
        raise ValueError("Expected an Office batch formatting request.")
    size = read_style({"fontSize": request.attrib["size"]})["fontSize"]
    result = ET.Element("batch")
    if request.get("host") == "powerpoint":
        format_all_file(Path(request.attrib["source"]), Path(request.attrib["output"]), size,
                        manifest=result, original=request.get("original") == "1")
    elif request.get("host") == "word":
        for node in request:
            if node.tag != tag("m:oMath"):
                raise ValueError("Expected a Word equation.")
            result.append(format_math(node, DEFAULT_STYLE["font"], size))
    else:
        raise ValueError("Unknown Office host.")
    sys.stdout.buffer.write(ET.tostring(result, encoding="UTF-8"))


if __name__ == "__main__":
    _office_request()
