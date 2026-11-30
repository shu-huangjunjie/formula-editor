"""Native Word equation formatting, placement and sequence fields."""
import math
import re
from copy import deepcopy

from docx.oxml import OxmlElement, parse_xml as parse_word_xml
from docx.oxml.ns import qn
from lxml import etree as ET

from .equations import parse_xml
from .font_fallback import PRIMARY
from .math_spacing import property_enabled, space_binary_operators, strip_upright_anchor
from .word_fonts import (decode_math_run, is_math_font, native_font_runs, ordinary_font_runs,
                         restore_math_run, semantic_run_text, space_equalities, times_font_runs)


def _child(parent, name, **attributes):
    element = ET.SubElement(parent, qn(name))
    namespace = name.split(":", 1)[0]
    for key, value in attributes.items():
        element.set(qn(f"{namespace}:{key}"), value)
    return element


def _apply_font(properties, font, font_size):
    if font is not None:
        fonts = properties.get_or_add_rFonts()
        for script in ("ascii", "hAnsi", "eastAsia", "cs"):
            fonts.set(qn("w:" + script), font)
        for theme in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn("w:" + theme), None)
    if font_size is not None:
        size = properties.get_or_add_sz()
        half_points = str(int(font_size * 2))
        size.set(qn("w:val"), half_points)
        complex_size = properties.find(qn("w:szCs"))
        if complex_size is None:
            complex_size = OxmlElement("w:szCs")
            size.addnext(complex_size)
        complex_size.set(qn("w:val"), half_points)


# Each of these OMML objects has an optional property element with a control character.
_STRUCTURES = {qn("m:" + name): qn("m:" + name + "Pr") for name in (
    "acc", "bar", "borderBox", "box", "d", "eqArr", "f", "func", "groupChr", "limLow",
    "limUpp", "m", "nary", "phant", "rad", "sPre", "sSub", "sSubSup", "sSup",
)}
_STRETCHY_STRUCTURES = {qn("m:" + name) for name in (
    "acc", "bar", "borderBox", "groupChr", "m", "nary", "rad",
)}
_SPACE_DELIMS = {"", "\u2009", "\u205f", "\u200a"}


def _is_spacing_delimiter(node):
    if node.tag != qn("m:d"):
        return False
    props = node.find(qn("m:dPr"))
    if props is None:
        return False
    grow = props.find(qn("m:grow"))
    if grow is None or grow.get(qn("m:val")) not in ("0", "false", "off"):
        return False
    beg = props.find(qn("m:begChr"))
    end = props.find(qn("m:endChr"))
    return (beg is not None and end is not None
            and beg.get(qn("m:val")) in _SPACE_DELIMS
            and end.get(qn("m:val")) in _SPACE_DELIMS)


def _needs_upright_anchor(math_node):
    """Word copies italic/bold from m:oMath's first m:r onto stretchy glyphs in text fonts."""
    if len(math_node) == 0 or math_node[0].tag != qn("m:r"):
        return False
    word_props = math_node[0].find(qn("w:rPr"))
    if not (property_enabled(word_props, "w:i") or property_enabled(word_props, "w:b")):
        return False
    for node in math_node.iter():
        if node.tag in _STRETCHY_STRUCTURES:
            return True
        if node.tag == qn("m:d") and not _is_spacing_delimiter(node):
            return True
    return False


def _insert_upright_anchor(math_node, font, font_size):
    phantom = OxmlElement("m:phant")
    props = _child(phantom, "m:phantPr")
    _child(props, "m:show", val="0")
    _child(props, "m:zeroWid", val="1")
    _child(props, "m:zeroAsc", val="1")
    _child(props, "m:zeroDesc", val="1")
    ctrl = _child(props, "m:ctrlPr")
    rpr = OxmlElement("w:rPr")
    ctrl.append(rpr)
    _apply_font(rpr, font, font_size)
    rpr.get_or_add_b().val = False
    rpr.get_or_add_i().val = False
    _child(phantom, "m:e")
    math_node.insert(0, phantom)


def format_math(equation, font=None, font_size=None):
    """Format this equation's glyphs and control characters without changing document defaults."""
    if font is None and font_size is None:
        result = deepcopy(equation)
        space_binary_operators(result, semantic_run_text)
        return result
    if font is not None:
        font = font.strip()
        if not font:
            raise ValueError("--font requires a font family name.")
    if font_size is not None and (not math.isfinite(font_size) or not 1 <= font_size <= 1638
                                  or (font_size * 2) % 1 != 0):
        raise ValueError("--font-size must be 1 to 1638 points in half-point steps.")
    result = parse_word_xml(ET.tostring(equation))
    times_style = font is not None and font.casefold() == PRIMARY.casefold()
    ordinary = font is not None and (times_style or not is_math_font(font))
    if font is not None:
        strip_upright_anchor(result)
    if ordinary or font is None:
        space_equalities(result, formatted_only=font is None)
    space_binary_operators(result, semantic_run_text)
    for structure in result.iter(*_STRUCTURES):
        properties = structure.find(_STRUCTURES[structure.tag])
        if properties is None:
            properties = ET.Element(_STRUCTURES[structure.tag])
            structure.insert(0, properties)
        if properties.find(qn("m:ctrlPr")) is None:
            _child(properties, "m:ctrlPr")
    for original in list(result.iter(qn("m:r"), qn("m:ctrlPr"))):
        pieces = (original,)
        if original.tag == qn("m:r") and font is not None:
            decode_math_run(original)
            if ordinary:
                pieces = ordinary_font_runs(original)
            else:
                restore_math_run(original)
                pieces = native_font_runs(original)
        for piece in pieces:
            spans = times_font_runs(piece) if times_style and piece.tag == qn("m:r") else ((piece, font),)
            for run, face in spans:
                properties = run.find(qn("w:rPr"))
                if properties is None:
                    properties = OxmlElement("w:rPr")
                    # The math-specific properties precede Word's character properties.
                    run.insert(1 if run.find(qn("m:rPr")) is not None else 0, properties)
                _apply_font(properties, face, font_size)
                if times_style and face != PRIMARY:
                    # The Western face draws the symbol. Retain the logical family
                    # even when there are no Latin letters anywhere in the equation.
                    properties.rFonts.set(qn("w:cs"), PRIMARY)
    if ordinary:
        for math_node in result.iter(qn("m:oMath")):
            if _needs_upright_anchor(math_node):
                _insert_upright_anchor(math_node, font, font_size)
    return result


def _display_paragraph(equation):
    paragraph = OxmlElement("w:p")
    _child(_child(paragraph, "w:pPr"), "w:jc", val="center")
    display = _child(paragraph, "m:oMathPara")
    _child(_child(display, "m:oMathParaPr"), "m:jc", val="center")
    display.append(equation)
    return paragraph


def _numbered_table(display, font, font_size, *, chapter=None, chapter_sep=".", bookmark=None,
                    root=None, need_chapter_reset=False, chapter_reset_value=None):
    table = OxmlElement("w:tbl")
    properties = _child(table, "w:tblPr")
    _child(properties, "w:tblW", w="5000", type="pct")
    borders = _child(properties, "w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        _child(borders, "w:" + edge, val="nil")
    _child(properties, "w:tblLayout", type="fixed")
    margins = _child(properties, "w:tblCellMar")
    for edge in ("top", "left", "bottom", "right"):
        _child(margins, "w:" + edge, w="0", type="dxa")
    grid = _child(table, "w:tblGrid")
    row = _child(table, "w:tr")
    _child(_child(row, "w:trPr"), "w:cantSplit")
    cells = []
    # Percentage widths follow the available text width across page sizes and sections.
    for width in (625, 3750, 625):
        _child(grid, "w:gridCol", w=str(2 * width))
        cell = _child(row, "w:tc")
        cell_properties = _child(cell, "w:tcPr")
        _child(cell_properties, "w:tcW", w=str(width), type="pct")
        _child(cell_properties, "w:vAlign", val="center")
        cells.append(cell)
    _child(cells[0], "w:p")
    cells[1].append(display)
    number = _child(cells[2], "w:p")
    _child(_child(number, "w:pPr"), "w:jc", val="right")

    def _add_styled_run(parent, text):
        run = _child(parent, "w:r")
        if font is not None or font_size is not None:
            props = OxmlElement("w:rPr")
            run.append(props)
            _apply_font(props, font, font_size)
        _child(run, "w:t").text = text
        return run

    def _add_field(instr, cached=None):
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), instr)
        number.append(fld)
        if cached is not None:
            _add_styled_run(fld, cached)
        return fld

    first_field = None
    heading_level = _parse_heading_chapter(chapter)
    if chapter is not None and heading_level is None and need_chapter_reset:
        chap_instr = (f" SEQ Chapter \\r {chapter_reset_value} \\h "
                      if chapter_reset_value is not None else r" SEQ Chapter \h ")
        first_field = _add_field(chap_instr)
        _add_field(r" SEQ Equation \r 0 \h ")

    bm_start = bm_end = None
    if bookmark:
        bm_id = str(_next_bookmark_id(root)) if root is not None else "0"
        bm_start = OxmlElement("w:bookmarkStart")
        bm_start.set(qn("w:id"), bm_id)
        bm_start.set(qn("w:name"), bookmark)
        bm_end = OxmlElement("w:bookmarkEnd")
        bm_end.set(qn("w:id"), bm_id)
        number.append(bm_start)

    _add_styled_run(number, "(")
    if heading_level is not None:
        chap_fld = _add_field(f" STYLEREF {heading_level} \\s \\* MERGEFORMAT ", "1")
        if first_field is None:
            first_field = chap_fld
        _add_styled_run(number, chapter_sep)
        field = _add_field(f" SEQ Equation \\* ARABIC \\s {heading_level} \\* MERGEFORMAT ", "1")
    elif chapter is not None:
        chap_fld = _add_field(r" SEQ Chapter \c \* ARABIC \* MERGEFORMAT ",
                              str(chapter_reset_value or 1))
        if first_field is None:
            first_field = chap_fld
        _add_styled_run(number, chapter_sep)
        field = _add_field(r" SEQ Equation \* ARABIC \* MERGEFORMAT ", "1")
    else:
        field = _add_field(r" SEQ Equation \* ARABIC \* MERGEFORMAT ", "1")
        if first_field is None:
            first_field = field
    _add_styled_run(number, ")")

    if bm_end is not None:
        number.append(bm_end)
    return table, first_field


def _fields(body):
    """Read both simple fields and Word's split instruction/result runs in story order."""
    stack = []
    excluded = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent")}
    tags = {qn("w:" + name) for name in ("fldSimple", "fldChar", "instrText", "t")}
    walk = ET.iterwalk(body, events=("start",), tag=tuple(tags | excluded))
    for _, element in walk:
        if element.tag in excluded:
            walk.skip_subtree()
        elif element.tag == qn("w:fldSimple"):
            yield element, element.get(qn("w:instr"), ""), list(element.iter(qn("w:t")))
            walk.skip_subtree()
        elif element.tag == qn("w:fldChar"):
            kind = element.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append((element, [], []))
            elif kind == "end" and stack:
                start, instruction, result = stack.pop()
                yield start, "".join(instruction), result
        elif stack:
            if element.tag == qn("w:instrText"):
                stack[-1][1].append(element.text or "")
            else:
                stack[-1][2].append(element)


_EQUATION_SEQUENCE = re.compile(r'^\s*SEQ\s+(?:Equation|"Equation")(?=[\s\\]|$)', re.I)
_CHAPTER_SEQUENCE = re.compile(r'^\s*SEQ\s+(?:Chapter|"Chapter")(?=[\s\\]|$)', re.I)
_STYLEREF_FIELD = re.compile(r'^\s*STYLEREF\s+(?:"([^"]+)"|(\S+))(?:\s+(.*))?$', re.I)
_REF_FIELD = re.compile(r'^\s*REF\s+([A-Za-z_][A-Za-z0-9_]*)(?=[\s\\]|$)', re.I)
_RESET_SWITCH = re.compile(r'\\r\s*(\d+)', re.I)
_HEADING_RESET_SWITCH = re.compile(r'\\s\s*(\d+)', re.I)
_HIDDEN_SWITCH = re.compile(r'\\h(?![A-Za-z])', re.I)
_CURRENT_SWITCH = re.compile(r'\\c(?![A-Za-z])', re.I)
_ARABIC_SWITCHES = re.compile(r"(?:\s*(?:\\n|\\h|\\c|\\[rs]\s*\d+|\\\*\s*(?:Arabic|MergeFormat|CharFormat)))*\s*", re.I)
NUMBER_LABEL = re.compile(r"(?:\(\s*\d+(?:[.\-–]\d+)*[a-zA-Z]?\s*\)|（\s*\d+(?:[.\-–]\d+)*[a-zA-Z]?\s*）)")
_HEADING_STYLE_RE = re.compile(r"^(?:Heading|标题|heading)\s*([1-9])$", re.I)


def normalize_bookmark_name(name):
    """Sanitize a user-supplied label into a valid Word bookmark name."""
    raw = (name or "").strip()
    if not raw:
        raise ValueError("Bookmark label cannot be empty.")
    cleaned = re.sub(r"[^A-Za-z0-9_]", "_", raw)
    if not cleaned[0].isalpha():
        cleaned = "EQ_" + cleaned
    cleaned = cleaned[:40]
    return cleaned


def _parse_heading_chapter(chapter):
    if not isinstance(chapter, str):
        return None
    low = chapter.strip().lower()
    if low == "heading":
        return 1
    match = re.fullmatch(r"heading\s*([1-9])", low)
    return int(match.group(1)) if match else None


def _parse_chapter_option(chapter):
    """Validate and normalize --chapter option: None, 'heading[1-9]', 'seq'/'auto', or int >= 1."""
    if chapter is None or chapter == "":
        return None
    if isinstance(chapter, bool):
        return "seq" if chapter else None
    if isinstance(chapter, int):
        if chapter < 1:
            raise ValueError("--chapter must be a positive integer, 'auto', 'seq', or 'heading'.")
        return chapter
    text = str(chapter).strip()
    if not text:
        return None
    if text.isdecimal():
        value = int(text)
        if value < 1:
            raise ValueError("--chapter must be >= 1.")
        return value
    low = text.lower()
    if low in ("auto", "seq"):
        return "seq"
    if _parse_heading_chapter(low) is not None:
        return low
    raise ValueError("--chapter must be a positive integer (e.g. 1), 'auto', 'seq', or 'heading' (or 'heading1'..'heading9').")


def _next_bookmark_id(root):
    if root is None:
        return 0
    ids = []
    for node in root.iter(qn("w:bookmarkStart")):
        raw = node.get(qn("w:id"))
        if raw and raw.isdecimal():
            ids.append(int(raw))
    return max(ids, default=-1) + 1


def _existing_bookmarks(root):
    if root is None:
        return set()
    return {node.get(qn("w:name")) for node in root.iter(qn("w:bookmarkStart")) if node.get(qn("w:name"))}


def _allocate_bookmark(root, preferred=None):
    existing = _existing_bookmarks(root)
    if preferred:
        name = normalize_bookmark_name(preferred)
        if name in existing:
            raise ValueError(f"Bookmark '{name}' already exists in this document.")
        return name
    index = 1
    while f"EQ_{index}" in existing:
        index += 1
    return f"EQ_{index}"


def _is_hidden_field(instruction):
    return bool(_HIDDEN_SWITCH.search(instruction or ""))


def _is_number_field(instruction):
    return bool(_EQUATION_SEQUENCE.match(instruction)
                or _CHAPTER_SEQUENCE.match(instruction)
                or _STYLEREF_FIELD.match(instruction))


def _visible_label_text(container):
    """Collect visible text of a label container, skipping hidden \\h SEQ fields."""
    parts = []
    excluded = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent")}
    hidden_nodes = set()
    for _, instr, result in _fields(container):
        if _is_hidden_field(instr):
            hidden_nodes.update(result)
    for t in container.iter(qn("w:t")):
        if t in hidden_nodes:
            continue
        if any(p.tag in excluded for p in t.iterancestors()):
            continue
        parts.append(t.text or "")
    return "".join(parts).strip()


def _is_number_label(label):
    text = _visible_label_text(label)
    fields = list(_fields(label))
    if fields:
        if not all(_is_number_field(instr) for _, instr, _ in fields):
            return False
        has_eq = any(_EQUATION_SEQUENCE.match(instr) and not _is_hidden_field(instr)
                     for _, instr, _ in fields)
        if not has_eq:
            return False
        visible_fields = [(f, instr, res) for f, instr, res in fields if not _is_hidden_field(instr)]
        if len(visible_fields) == 1:
            result = "".join(t.text or "" for t in visible_fields[0][2]).strip()
            return text in ("(" + result + ")", "（" + result + "）")
        # Multi-field chapter-numbered label like (1.1) or (1-1)
        return bool(NUMBER_LABEL.fullmatch(text))
    return bool(NUMBER_LABEL.fullmatch(text))


def _format_label_runs(runs, font, size):
    for run in runs:
        old = run.find(qn("w:rPr"))
        properties = parse_word_xml(ET.tostring(old)) if old is not None else OxmlElement("w:rPr")
        _apply_font(properties, font, size)
        if old is None:
            run.insert(0, properties)
        else:
            run.replace(old, properties)


def equation_number_location(equation):
    """Locate the right-side number container for a Word equation, if any.

    Returns (kind, container, nodes) where kind is 'cell' or 'tab', or None.
    """
    cell = next(equation.iterancestors(qn("w:tc")), None)
    if cell is not None:
        cells = cell.getparent().findall(qn("w:tc"))
        if (len(cells) in (2, 3) and cells[-2] is cell and list(cell.iter(qn("m:oMath"))) == [equation]
                and (len(cells) == 2 or not "".join(cells[0].itertext(qn("w:t"))).strip())
                and cells[-1].find(".//" + qn("m:oMath")) is None and _is_number_label(cells[-1])):
            return "cell", cells[-1], [cells[-1]]
    anchor = equation
    while anchor.getparent() is not None and anchor.getparent().tag != qn("w:p"):
        anchor = anchor.getparent()
    suffix = list(anchor.itersiblings())
    if (not any(next(node.iter(qn("w:tab")), None) is not None for node in suffix)
            or any(next(node.iter(qn("m:oMath")), None) is not None for node in suffix)):
        return None
    probe = OxmlElement("w:p")
    probe.extend(deepcopy(node) for node in suffix)
    if _is_number_label(probe):
        return "tab", anchor.getparent(), suffix
    return None


def equation_number_info(equation):
    """Return metadata about an equation's right-side number label, or None."""
    loc = equation_number_location(equation)
    if loc is None:
        return None
    kind, container, nodes = loc
    probe = container if kind == "cell" else OxmlElement("w:p")
    if kind == "tab":
        probe.extend(deepcopy(n) for n in nodes)
    text = _visible_label_text(probe)
    fields = list(_fields(probe))
    visible_fields = [(f, i, r) for f, i, r in fields if not _is_hidden_field(i)]
    has_chapter = any(_CHAPTER_SEQUENCE.match(i) or _STYLEREF_FIELD.match(i) for _, i, _ in visible_fields)
    bookmark = None
    for node in nodes:
        for bm in node.iter(qn("w:bookmarkStart")):
            name = bm.get(qn("w:name"), "")
            if name and not name.startswith("_"):
                bookmark = name
                break
        if bookmark:
            break
    return {
        "number": text,
        "bookmark": bookmark,
        "isField": bool(visible_fields),
        "hasChapter": has_chapter,
        "kind": kind,
    }


def format_right_number(equation, font, size):
    """Style an associated table-cell or tab-aligned label without recalculating its fields."""
    loc = equation_number_location(equation)
    if loc is None:
        return
    kind, container, nodes = loc
    if kind == "cell":
        _format_label_runs(container.iter(qn("w:r")), font, size)
    else:
        _format_label_runs((r for node in nodes for r in node.iter(qn("w:r"))), font, size)


def _heading_level_of_paragraph(paragraph):
    style = paragraph.find("w:pPr/w:pStyle", {"w": qn("w:p")[1:].split("}")[0]})
    if style is None:
        return None
    val = style.get(qn("w:val"), "")
    match = _HEADING_STYLE_RE.match(val)
    if match:
        return int(match.group(1))
    if val.isdecimal() and 1 <= int(val) <= 9:
        return int(val)
    return None


def _heading_chapter_number(paragraph, heading_counts, level):
    """Return the heading counter for level, respecting explicit leading numbers if present."""
    heading_counts[level] = heading_counts.get(level, 0) + 1
    for deeper in list(heading_counts):
        if deeper > level:
            del heading_counts[deeper]
    return heading_counts[level]


def _bookmark_display_map(body):
    """Compute visible display text for each bookmark inside the body (ignoring hidden \\h fields)."""
    hidden_nodes = set()
    for _, instr, result in _fields(body):
        if _is_hidden_field(instr):
            hidden_nodes.update(result)
    excluded = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent")}
    active = {}  # id -> (name, [chunks])
    finished = {}
    tags = (qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:t"), *excluded)
    walk = ET.iterwalk(body, events=("start",), tag=tags)
    for _, el in walk:
        if el.tag in excluded:
            walk.skip_subtree()
        elif el.tag == qn("w:bookmarkStart"):
            bid, name = el.get(qn("w:id")), el.get(qn("w:name"), "")
            if bid is not None and name and not name.startswith("_"):
                active[bid] = (name, [])
        elif el.tag == qn("w:bookmarkEnd"):
            bid = el.get(qn("w:id"))
            if bid in active:
                name, chunks = active.pop(bid)
                finished[name] = "".join(chunks).strip()
        elif el.tag == qn("w:t") and active and el not in hidden_nodes:
            text = el.text or ""
            for _, chunks in active.values():
                chunks.append(text)
    return finished


def _set_field_text(result, value):
    if not result:
        return
    result[0].text = value
    for extra in result[1:]:
        extra.text = ""


def _chapter_before_index(body, index):
    """Determine the active SEQ Chapter number immediately before body[index]."""
    chapter = 0
    for child in body[:index]:
        for _, instr, result in _fields(child):
            if not _CHAPTER_SEQUENCE.match(instr):
                continue
            reset = _RESET_SWITCH.search(instr)
            if reset:
                chapter = int(reset.group(1))
            elif not _CURRENT_SWITCH.search(instr):
                chapter += 1
    return chapter


def _refresh_numbers(body, inserted):
    """Recalculate cached SEQ Chapter / STYLEREF / SEQ Equation / REF field results.

    When inserted is None, refreshes all equation/chapter/reference fields in body.
    When inserted is a field element, only marks and updates fields at or after inserted
    (plus any REF fields whose bookmarked target changed).
    """
    number = 0
    chapter = 0
    heading_counts = {}
    last_heading_for_eq = {}
    affected = inserted is None
    excluded = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent")}

    # Walk paragraphs and fields in exact document order so Heading paragraphs reset \s N.
    stack = []
    tags = {qn("w:" + name) for name in ("p", "fldSimple", "fldChar", "instrText", "t")}
    walk = ET.iterwalk(body, events=("start",), tag=tuple(tags | excluded))
    ref_fields = []

    def _process_field(field, instruction, result):
        nonlocal number, chapter, affected
        if field is inserted:
            affected = True
        locked = field.get(qn("w:fldLock"), "").lower() in ("true", "1", "on")

        # 1. Cross-reference REF fields are updated in pass 2 once bookmarks are resolved.
        ref_match = _REF_FIELD.match(instruction)
        if ref_match:
            ref_fields.append((field, ref_match.group(1), result, locked))
            return

        # 2. SEQ Chapter
        chap_match = _CHAPTER_SEQUENCE.match(instruction)
        if chap_match:
            if affected and not locked:
                field.set(qn("w:dirty"), "true")
            cached = "".join(node.text or "" for node in result).strip()
            if locked:
                if cached.isdecimal():
                    chapter = int(cached)
                return
            reset = _RESET_SWITCH.search(instruction)
            is_current = bool(_CURRENT_SWITCH.search(instruction))
            is_hidden = _is_hidden_field(instruction)
            if reset:
                chapter = int(reset.group(1))
            elif not is_current:
                chapter += 1
            if affected and not is_hidden and result and cached != str(chapter):
                _set_field_text(result, str(chapter))
            return

        # 3. STYLEREF N \s (heading chapter number)
        sr_match = _STYLEREF_FIELD.match(instruction)
        if sr_match:
            target_style = (sr_match.group(1) or sr_match.group(2) or "").strip()
            m_lvl = _HEADING_STYLE_RE.match(target_style)
            lvl = int(target_style) if target_style.isdecimal() else (int(m_lvl.group(1)) if m_lvl else None)
            if lvl is not None:
                if affected and not locked:
                    field.set(qn("w:dirty"), "true")
                val = heading_counts.get(lvl, 1)
                cached = "".join(node.text or "" for node in result).strip()
                if affected and not locked and result and cached != str(val):
                    _set_field_text(result, str(val))
            return

        # 4. SEQ Equation
        sequence = _EQUATION_SEQUENCE.match(instruction)
        if sequence is None:
            return
        if affected and not locked:
            # Word evaluates dirty SEQ fields on open, including resets and custom formatting.
            field.set(qn("w:dirty"), "true")
        cached = "".join(node.text or "" for node in result).strip()
        tail = instruction[sequence.end():]
        if locked or not _ARABIC_SWITCHES.fullmatch(tail):
            number = int(cached) if cached.isdecimal() else None
            return
        reset = _RESET_SWITCH.search(tail)
        heading_reset = _HEADING_RESET_SWITCH.search(tail)
        is_hidden = _is_hidden_field(tail)
        is_current = bool(_CURRENT_SWITCH.search(tail))
        if reset:
            number = int(reset.group(1))
        elif is_current:
            pass
        else:
            if heading_reset:
                lvl = int(heading_reset.group(1))
                current_h = heading_counts.get(lvl, 0)
                if last_heading_for_eq.get(lvl) != current_h:
                    number = 0
                    last_heading_for_eq[lvl] = current_h
            if number is not None:
                number += 1
            elif not affected and cached.isdecimal():
                number = int(cached)
        if affected and not is_hidden and number is not None and result and cached != str(number):
            _set_field_text(result, str(number))

    for _, element in walk:
        if element.tag in excluded:
            walk.skip_subtree()
        elif element.tag == qn("w:p"):
            lvl = _heading_level_of_paragraph(element)
            if lvl is not None:
                _heading_chapter_number(element, heading_counts, lvl)
        elif element.tag == qn("w:fldSimple"):
            _process_field(element, element.get(qn("w:instr"), ""), list(element.iter(qn("w:t"))))
            walk.skip_subtree()
        elif element.tag == qn("w:fldChar"):
            kind = element.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append((element, [], []))
            elif kind == "end" and stack:
                start, instruction, result = stack.pop()
                _process_field(start, "".join(instruction), result)
        elif stack:
            if element.tag == qn("w:instrText"):
                stack[-1][1].append(element.text or "")
            else:
                stack[-1][2].append(element)

    # Pass 2: refresh cross-references whose bookmarks resolve in this body.
    if ref_fields:
        bookmarks = _bookmark_display_map(body)
        for field, target_bm, result, locked in ref_fields:
            if target_bm not in bookmarks or locked:
                continue
            expected = bookmarks[target_bm]
            cached = "".join(node.text or "" for node in result).strip()
            if inserted is None or cached != expected:
                field.set(qn("w:dirty"), "true")
                if result and cached != expected:
                    _set_field_text(result, expected)


def refresh_word_numbers(document):
    """Refresh all chapter, equation, and cross-reference fields in a Word document root."""
    body = document.find(qn("w:body")) if document.tag != qn("w:body") else document
    if body is None:
        raise ValueError("Unsupported Word document format.")
    _refresh_numbers(body, None)


def insert_chapter_break(document, paragraph=None, *, chapter=None):
    """Insert a hidden Word chapter break (SEQ Chapter + reset SEQ Equation to 0)."""
    body = document.find(qn("w:body"))
    if body is None:
        raise ValueError("Unsupported Word document format.")
    if chapter is not None:
        if not isinstance(chapter, int) or chapter < 1:
            raise ValueError("--chapter must be a positive integer when specified for chapter-break.")
    section = body.find(qn("w:sectPr"))
    index = body.index(section) if section is not None else len(body)
    if paragraph is not None:
        paragraphs = body.findall(qn("w:p"))
        if not 1 <= paragraph <= len(paragraphs):
            raise ValueError(f"Paragraph {paragraph} is outside the document ({len(paragraphs)} paragraphs).")
        target_p = paragraphs[paragraph - 1]
    else:
        target_p = OxmlElement("w:p")
        ppr = _child(target_p, "w:pPr")
        _child(ppr, "w:spacing", before="0", after="0", line="20", lineRule="exact")
        body.insert(index, target_p)
    # Place hidden fields at the end of the chosen paragraph (invisible in Word because of \h).
    chap_fld = OxmlElement("w:fldSimple")
    chap_fld.set(qn("w:instr"), f" SEQ Chapter \\r {chapter} \\h " if chapter is not None else r" SEQ Chapter \h ")
    chap_fld.set(qn("w:dirty"), "true")
    eq_reset = OxmlElement("w:fldSimple")
    eq_reset.set(qn("w:instr"), r" SEQ Equation \r 0 \h ")
    eq_reset.set(qn("w:dirty"), "true")
    target_p.append(chap_fld)
    target_p.append(eq_reset)
    _refresh_numbers(body, None)
    resolved = chapter if chapter is not None else _chapter_before_index(body, body.index(target_p) + 1)
    return {"chapter": resolved, "paragraph": paragraph}


def _ensure_equation_bookmark(equation, root, preferred=None):
    """Ensure a numbered equation's right-side label is wrapped in a Word bookmark."""
    loc = equation_number_location(equation)
    if loc is None:
        raise ValueError("Target equation does not have a right-side number label to reference.")
    kind, container, nodes = loc
    # Return existing non-internal bookmark if already present.
    for node in nodes:
        for bm in node.iter(qn("w:bookmarkStart")):
            name = bm.get(qn("w:name"), "")
            if name and not name.startswith("_"):
                probe = container if kind == "cell" else OxmlElement("w:p")
                if kind == "tab":
                    probe.extend(deepcopy(n) for n in nodes)
                return name, _visible_label_text(probe)

    bookmark = _allocate_bookmark(root, preferred)
    bm_id = str(_next_bookmark_id(root))
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), bm_id)
    bm_start.set(qn("w:name"), bookmark)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), bm_id)

    if kind == "cell":
        p = container.find(qn("w:p"))
        if p is None:
            raise ValueError("Number cell is missing its paragraph.")
        # Insert bookmarkStart after pPr and any leading hidden \h fields.
        insert_pos = 0
        for idx, child in enumerate(list(p)):
            if child.tag == qn("w:pPr"):
                insert_pos = idx + 1
            elif child.tag == qn("w:fldSimple") and _is_hidden_field(child.get(qn("w:instr"), "")):
                insert_pos = idx + 1
            else:
                break
        p.insert(insert_pos, bm_start)
        p.append(bm_end)
        display = _visible_label_text(container)
    else:
        # Tab-aligned number suffix inside paragraph: wrap from first non-tab run to last node.
        first_node = next((n for n in nodes if next(n.iter(qn("w:tab")), None) is None), nodes[0])
        first_node.addprevious(bm_start)
        nodes[-1].addnext(bm_end)
        probe = OxmlElement("w:p")
        probe.extend(deepcopy(n) for n in nodes)
        display = _visible_label_text(probe)
    return bookmark, display


def insert_reference(document, target, paragraph=None, *, prefix="", font=None, font_size=None,
                     target_equation=None):
    """Insert a live Word REF cross-reference to a bookmarked or numbered equation."""
    body = document.find(qn("w:body"))
    if body is None:
        raise ValueError("Unsupported Word document format.")
    bookmark = None
    display = None

    if target_equation is not None:
        bookmark, display = _ensure_equation_bookmark(target_equation, document)
    else:
        raw = str(target or "").strip()
        if not raw:
            raise ValueError("Specify a target bookmark, equation ID, or numbered equation index.")
        existing = _bookmark_display_map(body)
        # 1. Exact or normalized bookmark match
        candidates = [raw]
        try:
            norm = normalize_bookmark_name(raw)
            if norm not in candidates:
                candidates.append(norm)
        except ValueError:
            pass
        for cand in candidates:
            if cand in existing:
                bookmark, display = cand, existing[cand]
                break
        # 2. Match by displayed number text like "(1.1)" or "1.1" or 1-based numbered index
        if bookmark is None:
            numbered_eqs = [(eq, info) for eq in body.iter(qn("m:oMath"))
                            if (info := equation_number_info(eq)) is not None]
            matched_eq = None
            bare = raw.lstrip("#")
            if bare.isdecimal():
                idx = int(bare)
                if 1 <= idx <= len(numbered_eqs):
                    matched_eq = numbered_eqs[idx - 1][0]
            if matched_eq is None:
                for eq, info in numbered_eqs:
                    num = info["number"].strip()
                    if raw in (num, num.strip("()（）")):
                        matched_eq = eq
                        break
            if matched_eq is None:
                raise ValueError(f"Could not find target equation or bookmark: {target}")
            bookmark, display = _ensure_equation_bookmark(matched_eq, document)

    section = body.find(qn("w:sectPr"))
    index = body.index(section) if section is not None else len(body)
    if paragraph is not None:
        paragraphs = body.findall(qn("w:p"))
        if not 1 <= paragraph <= len(paragraphs):
            raise ValueError(f"Paragraph {paragraph} is outside the document ({len(paragraphs)} paragraphs).")
        target_p = paragraphs[paragraph - 1]
    else:
        target_p = OxmlElement("w:p")
        body.insert(index, target_p)

    def _add_ref_run(parent, text):
        run = _child(parent, "w:r")
        if font is not None or font_size is not None:
            props = OxmlElement("w:rPr")
            run.append(props)
            _apply_font(props, font, font_size)
        t = _child(run, "w:t")
        if text != text.strip():
            t.set(qn("xml:space"), "preserve")
        t.text = text
        return run

    if prefix:
        _add_ref_run(target_p, prefix)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), f" REF {bookmark} \\h \\* MERGEFORMAT ")
    fld.set(qn("w:dirty"), "true")
    target_p.append(fld)
    _add_ref_run(fld, display or "(1)")
    return {"bookmark": bookmark, "display": display or "(1)", "prefix": prefix}


def _strip_redundant_same_chapter_reset(body, start_index, chapter_value):
    """Remove redundant inline hidden reset fields on a displaced first equation of the same chapter."""
    for child in body[start_index:]:
        # Stop at any non-table chapter break or different chapter reset.
        if child.tag != qn("w:tbl"):
            for _, instr, _ in _fields(child):
                if _CHAPTER_SEQUENCE.match(instr):
                    return
            continue
        # Look for our numbered table's right cell containing leading hidden SEQ Chapter \r N \h.
        cells = child.findall("w:tr/w:tc", {"w": qn("w:p")[1:].split("}")[0]})
        if len(cells) not in (2, 3):
            continue
        p = cells[-1].find(qn("w:p"))
        if p is None:
            continue
        flds = [el for el in p if el.tag == qn("w:fldSimple")]
        if len(flds) >= 2:
            i0 = flds[0].get(qn("w:instr"), "")
            i1 = flds[1].get(qn("w:instr"), "")
            m0 = _CHAPTER_SEQUENCE.match(i0) and _is_hidden_field(i0) and _RESET_SWITCH.search(i0)
            m1 = _EQUATION_SEQUENCE.match(i1) and _is_hidden_field(i1) and _RESET_SWITCH.search(i1)
            if m0 and m1 and int(m0.group(1)) == chapter_value and int(m1.group(1)) == 0:
                p.remove(flds[0])
                p.remove(flds[1])
                return
            if _CHAPTER_SEQUENCE.match(i0):
                return


def edit_word(document, equation, paragraph, *, layout=None, numbered=False, font=None, font_size=None,
              number_font=None, chapter=None, chapter_sep=".", label=None):
    body = document.find(qn("w:body"))
    if body is None:
        raise ValueError("Unsupported Word document format.")
    chapter = _parse_chapter_option(chapter)
    if chapter is not None:
        numbered = True
    if chapter_sep not in (".", "-", "–"):
        raise ValueError("--chapter-sep must be '.', '-', or '–'.")
    if layout is None:
        layout = "inline" if paragraph is not None and not numbered else "display"
    if layout not in ("inline", "display"):
        raise ValueError("--layout must be inline or display.")
    if numbered and layout != "display":
        raise ValueError("--numbered requires a display equation.")
    if label and not numbered:
        raise ValueError("--label requires --numbered (or --chapter).")
    section = body.find(qn("w:sectPr"))
    index = body.index(section) if section is not None else len(body)
    anchor = None
    if paragraph is not None:
        paragraphs = body.findall(qn("w:p"))
        if not 1 <= paragraph <= len(paragraphs):
            raise ValueError(f"Paragraph {paragraph} is outside the document ({len(paragraphs)} paragraphs).")
        anchor = paragraphs[paragraph - 1]
        index = body.index(anchor) + 1
    if font is not None:
        font = font.strip()
    equation = format_math(equation, font, font_size)
    if layout == "inline":
        if anchor is None and index and body[index - 1].tag == qn("w:p"):
            candidate = body[index - 1]
            if candidate.find(qn("m:oMathPara")) is None:
                anchor = candidate
        if anchor is None:
            anchor = OxmlElement("w:p")
            body.insert(index, anchor)
        has_text = any(child.tag != qn("w:rPr") and (child.tag != qn("w:t") or child.text)
                       for run in anchor.iter(qn("w:r")) for child in run)
        anchor.append(equation)
        if not has_text:
            # Word itself adds this space when a lone display equation is switched to inline.
            trailing_space = _child(_child(anchor, "w:r"), "w:t")
            trailing_space.set(qn("xml:space"), "preserve")
            trailing_space.text = " "
        return None
    display = _display_paragraph(equation)
    if numbered:
        bookmark = _allocate_bookmark(document, label) if (label or chapter is not None) else None
        need_reset = False
        reset_val = None
        if isinstance(chapter, int):
            current_chap = _chapter_before_index(body, index)
            if current_chap != chapter:
                need_reset = True
                reset_val = chapter
        elif chapter == "seq":
            current_chap = _chapter_before_index(body, index)
            if current_chap == 0:
                need_reset = True
                reset_val = 1
        table, field = _numbered_table(
            display, font or number_font, font_size,
            chapter=chapter, chapter_sep=chapter_sep, bookmark=bookmark, root=document,
            need_chapter_reset=need_reset, chapter_reset_value=reset_val,
        )
        body.insert(index, table)
        if need_reset and reset_val is not None:
            _strip_redundant_same_chapter_reset(body, index + 1, reset_val)
        _refresh_numbers(body, field)
        return bookmark
    else:
        body.insert(index, display)
        return None


def _format_fragment():
    """Exchange a single OMML equation with the live Office add-in over UTF-8 stdio."""
    import argparse
    import sys

    parser = argparse.ArgumentParser()
    parser.add_argument("--format-fragment", action="store_true", required=True)
    parser.parse_args()
    request = parse_xml(sys.stdin.buffer.read())
    if (request.tag != "request" or len(request) != 1 or request[0].tag != qn("m:oMath")
            or request.getroottree().docinfo.doctype):
        raise ValueError("Expected a request containing one Office Math equation.")
    size = request.get("size")
    formatter = format_math
    if request.get("host") == "powerpoint":
        from .office import slide_math
        formatter = slide_math
    result = formatter(request[0], request.get("font"), float(size) if size is not None else None)
    sys.stdout.buffer.write(ET.tostring(result, encoding="UTF-8"))


if __name__ == "__main__":
    import sys

    try:
        _format_fragment()
    except (ValueError, OSError, ET.LxmlError) as error:
        print(error, file=sys.stderr)
        sys.exit(1)
