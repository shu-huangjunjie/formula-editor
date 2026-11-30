"""Use the selected text face throughout Office Math while retaining mathematical styles."""
import re
import sys
from contextlib import ExitStack
from copy import deepcopy
from functools import lru_cache
from itertools import groupby
from unicodedata import category, decomposition, name

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .font_fallback import PRIMARY, missing_symbols
from .math_spacing import (property_enabled as _enabled, split_math_run,
                           strip_upright_anchor, unwrap_binary_spacing)
from .symbol_fonts import decode_text, is_mapped_symbol, math_glyph


@lru_cache(maxsize=128)
def is_math_font(family):
    if sys.platform == "win32" and len(family) < 32:
        import ctypes
        import win32con
        import win32gui

        with ExitStack() as resources:
            context = win32gui.CreateCompatibleDC(0)
            resources.callback(win32gui.DeleteDC, context)
            description = win32gui.LOGFONT()
            description.lfFaceName = family
            description.lfCharSet = win32con.DEFAULT_CHARSET
            font = win32gui.CreateFontIndirect(description)
            resources.callback(win32gui.DeleteObject, font)
            previous = win32gui.SelectObject(context, font)
            resources.callback(win32gui.SelectObject, context, previous)
            if win32gui.GetTextFace(context).casefold() == family.casefold():
                table = int.from_bytes(b"MATH", "little")
                return ctypes.windll.gdi32.GetFontData(ctypes.c_void_p(context), table, 0, None, 0) != -1
    # A document may target a different installation from the machine creating it.
    return "math" in family.casefold() or family.casefold() == "neo euler"


def _ordinary_character(char, style):
    """Resolve a math glyph to a character and type style in an ordinary text face."""
    # Word's native math XML can spell a minus as a hyphen. A normal text run
    # renders those two characters differently; keep the mathematical glyph.
    if char == "-":
        char = "\u2212"
    label = name(char, "")
    for prefix, bold, italic in (("MATHEMATICAL BOLD ITALIC ", True, True),
                                 ("MATHEMATICAL BOLD ", True, False),
                                 ("MATHEMATICAL ITALIC ", False, True)):
        if label.startswith(prefix):
            kind = label[len(prefix):]
            if not (kind.startswith(("CAPITAL ", "SMALL ", "DIGIT ")) or kind.endswith(" SYMBOL")
                    or kind in ("NABLA", "PARTIAL DIFFERENTIAL")):
                break  # Keep the Unicode codepoint for a distinct mathematical alphabet.
            mapping = decomposition(char).split()
            if len(mapping) == 2 and mapping[0] == "<font>":
                return chr(int(mapping[1], 16)), (bold, italic)
    if char == "\u210e":  # Unicode's mathematical italic small h lives in Letterlike Symbols.
        return "h", (False, True)
    # Word folds normal-text ℝ to R on save. Native mathematical alphabets must retain
    # their semantic markup/codepoint, even when their run requests a different family.
    if (label.startswith("MATHEMATICAL ") or decomposition(char).startswith("<font>")) and not is_mapped_symbol(char):
        return char, None
    letter = category(char).startswith("L") and label.startswith(("LATIN ", "GREEK "))
    return char, ("b" in (style or ""), "i" in style if style else letter)


def semantic_run_text(run):
    text = run.findtext(qn("m:t"), "")
    if not text:
        return text
    face = run.find(qn("w:rPr") + "/" + qn("w:rFonts"))
    if face is not None:
        family = next((face.get(qn(key)) for key in ("w:ascii", "w:hAnsi", "w:eastAsia") if face.get(qn(key))), None)
        primary = face.get(qn("w:cs"))
    else:
        fonts = run.find(qn("a:rPr"))
        if fonts is None:
            return text
        latin, cs = fonts.find(qn("a:latin")), fonts.find(qn("a:cs"))
        family = latin.get("typeface") if latin is not None else None
        primary = cs.get("typeface") if cs is not None else None
    math = run.find(qn("m:rPr"))
    owned = primary == PRIMARY and _enabled(math, "m:lit") and _enabled(math, "m:nor")
    return decode_text(text, family, owned)


def decode_math_run(run):
    text = run.find(qn("m:t"))
    if text is not None and text.text:
        text.text = semantic_run_text(run)


def restore_math_run(run):
    """Recover mathematical style from an ordinary-font glyph emitted by this formatter."""
    properties = run.find(qn("m:rPr"))
    if not _enabled(properties, "m:lit") or not _enabled(properties, "m:nor"):
        return
    word = run.find(qn("w:rPr"))
    drawing = run.find(qn("a:rPr"))
    if _enabled(word, "w:noProof"):
        bold, italic = _enabled(word, "w:b"), _enabled(word, "w:i")
    elif drawing is not None:
        # PowerPoint can drop noProof when pasting native math. Its formatter
        # retains the paired literal/normal markers checked above; ordinary
        # LaTeX text runs carry only the normal marker.
        bold, italic = (drawing.get(key) in ("true", "1") for key in ("b", "i"))
    else:
        return
    text = run.findtext(qn("m:t"), "")
    if not text or any(_ordinary_character(char, None)[1] is None for char in text):
        return
    properties.remove(properties.find(qn("m:nor")))
    literal = properties.find(qn("m:lit"))
    if bold:
        original_style = "bi" if italic else "b"
    else:
        default_style = all(_ordinary_character(char, None)[1] == (False, italic) for char in text)
        original_style = None if default_style else ("i" if italic else "p")
    if original_style is None:
        properties.remove(literal)
        if len(properties) == 0:
            run.remove(properties)
    else:
        # Style precedes any explicit break or alignment marker.
        style = OxmlElement("m:sty")
        style.set(qn("m:val"), original_style)
        properties.replace(literal, style)
    if word is not None:
        for key in ("w:noProof", "w:b", "w:i"):
            old = word.find(qn(key))
            if old is not None:
                word.remove(old)
    if drawing is not None:
        for key in ("noProof", "b", "i"):
            drawing.attrib.pop(key, None)


def math_for_latex(equation):
    """Expose the original mathematics to readers that treat every m:nor run as text."""
    result = deepcopy(equation)
    strip_upright_anchor(result)
    unwrap_binary_spacing(result, semantic_run_text)
    for run in result.iter(qn("m:r")):
        decode_math_run(run)
        restore_math_run(run)
    return result


_EQUAL = re.compile(r"(?<![<>=:])=(?![<>=:])")
_COMPACT_ARGUMENTS = {qn("m:" + name) for name in ("sub", "sup", "lim", "deg", "fName")}


def _neighbor_text(node):
    return semantic_run_text(node) if node is not None and node.tag == qn("m:r") else ""


def _box_equality(run):
    base = run.getparent()
    box = base.getparent()
    if (base.tag == qn("m:e") and box.tag == qn("m:box")
            and all(c is run or c.tag == qn("m:argPr") for c in base)):
        # PowerPoint keeps the box on save but can omit its opEmu flag.
        props = box.find(qn("m:boxPr"))
        if props is None:
            props = OxmlElement("m:boxPr")
            box.insert(0, props)
    else:
        box = OxmlElement("m:box")
        run.addprevious(box)
        props = OxmlElement("m:boxPr")
        box.append(props)
        base = OxmlElement("m:e")
        box.append(base)
        base.append(run)
    emulator = props.find(qn("m:opEmu"))
    if emulator is None:
        emulator = OxmlElement("m:opEmu")
        props.insert(0, emulator)
    emulator.set(qn("m:val"), "1")
    # Breaks and alignment points on the operator belong to the outer math line.
    for key, following in (("m:brk", ("m:aln", "m:ctrlPr")), ("m:aln", ("m:ctrlPr",))):
        marker = run.find(qn("m:rPr") + "/" + qn(key))
        if marker is not None and props.find(qn(key)) is None:
            next_prop = next((p for p in props if p.tag in {qn(k) for k in following}), None)
            if next_prop is None:
                props.append(marker)
            else:
                next_prop.addprevious(marker)


def space_equalities(equation, *, formatted_only=False):
    """Let Office space a relation in normal-font math without adding text characters."""
    for run in list(equation.iter(qn("m:r"))):
        raw = run.findtext(qn("m:t"), "")
        if "=" not in raw and "\uf03d" not in raw:
            continue
        props = run.find(qn("m:rPr"))
        normal, literal = _enabled(props, "m:nor"), _enabled(props, "m:lit")
        if (normal and not literal) or (formatted_only and not (normal and literal)):
            continue  # Keep prose literal, and let native math fonts supply their own spacing.
        if len(run.findall(qn("m:t"))) != 1 or any(
                c.tag not in (qn("m:rPr"), qn("w:rPr"), qn("m:t")) for c in run):
            continue
        if any(p.tag in _COMPACT_ARGUMENTS or (p.tag == qn("m:box") and
               _enabled(p.find(qn("m:boxPr")), "m:opEmu")) for p in run.iterancestors()):
            continue
        # Check adjacent runs as well. A font or type-style boundary can split := or ==.
        left = _neighbor_text(run.getprevious())[-1:]
        text = semantic_run_text(run)
        right = _neighbor_text(run.getnext())[:1]
        matches = [m.start() - len(left) for m in _EQUAL.finditer(left + text + right)
                   if len(left) <= m.start() < len(left) + len(text)]
        if not matches:
            continue
        if len(raw) == 1:
            _box_equality(run)
            continue
        start = 0
        for offset in matches:
            if start < offset:
                split_math_run(run, raw[start:offset], start)
            _box_equality(split_math_run(run, raw[offset:offset + 1], offset))
            start = offset + 1
        if start < len(raw):
            split_math_run(run, raw[start:], start)
        run.getparent().remove(run)


def native_font_runs(run):
    # Office can drop half a UTF-16 surrogate when a mathematical bold/italic
    # character shares a run with ordinary operators. Native OMML style markup
    # keeps the vector or variable editable through a Word or PowerPoint resave.
    text = run.find(qn("m:t"))
    props = run.find(qn("m:rPr"))
    if (text is None or not text.text or not any(0x1D400 <= ord(c) <= 0x1D7FF for c in text.text)
            or len(run.findall(qn("m:t"))) != 1
            or any(child.tag not in (qn("m:rPr"), qn("w:rPr"), qn("m:t")) for child in run)
            or (props is not None and any(props.find(qn(k)) is not None for k in ("m:nor", "m:scr", "m:sty")))):
        yield run
        return
    glyphs = []
    for char in text.text:
        base, style = _ordinary_character(char, None) if ord(char) > 0xFFFF else (char, None)
        glyphs.append((base, style if base != char else None))
    if not any(style for _, style in glyphs):
        yield run
        return
    for index, (style, group) in enumerate(groupby(glyphs, key=lambda g: g[1])):
        piece = split_math_run(run, "".join(char for char, _ in group), index)
        if style:
            props = piece.find(qn("m:rPr"))
            if props is None:
                props = OxmlElement("m:rPr")
                piece.insert(0, props)
            bold, italic = style
            variant = OxmlElement("m:sty")
            variant.set(qn("m:val"), "bi" if bold and italic else "b" if bold else "i")
            props.insert(1 if props.find(qn("m:lit")) is not None else 0, variant)
        yield piece
    run.getparent().remove(run)


def times_font_runs(run):
    """Write mathematical glyphs in their physical font and its native encoding."""
    text = run.find(qn("m:t"))
    if (text is None or not text.text or len(run.findall(qn("m:t"))) != 1
            or any(child.tag not in (qn("m:rPr"), qn("w:rPr"), qn("m:t")) for child in run)):
        yield run, PRIMARY
        return
    props = run.find(qn("w:rPr"))
    missing = missing_symbols(_enabled(props, "w:b"), _enabled(props, "w:i"))
    math = run.find(qn("m:rPr"))
    if not (_enabled(math, "m:nor") and _enabled(math, "m:lit")):
        # Genuine text and native mathematical alphabets carry their own semantics.
        yield run, PRIMARY
        return
    glyphs = (math_glyph(char, missing) for char in text.text)
    faces = [(face, "".join(char for _, char in group)) for face, group in groupby(glyphs, key=lambda g: g[0])]
    for index, (face, value) in enumerate(faces):
        piece = run if len(faces) == 1 else split_math_run(run, value, index)
        if len(faces) == 1:
            text.text = value
        yield piece, face
    if len(faces) > 1:
        run.getparent().remove(run)


def ordinary_font_runs(run):
    """Split a math run at type-style boundaries; preserve real text and native script markup."""
    math_props = run.find(qn("m:rPr"))
    if _enabled(math_props, "m:nor"):
        yield run
        return
    script = math_props.find(qn("m:scr")) if math_props is not None else None
    text = run.find(qn("m:t"))
    simple_tags = {qn("m:rPr"), qn("w:rPr"), qn("m:t")}
    if (text is None or not text.text or len(run.findall(qn("m:t"))) != 1
            or any(child.tag not in simple_tags for child in run)
            or (script is not None and script.get(qn("m:val")) != "roman")):
        yield run
        return
    style = math_props.find(qn("m:sty")) if math_props is not None else None
    math_style = style.get(qn("m:val")) if style is not None else None
    if math_style is None and run.getparent().tag == qn("m:fName") and len(text.text) > 1:
        math_style = "p"
    glyphs = (_ordinary_character(char, math_style) for char in text.text)
    for index, (style_pair, group) in enumerate(groupby(glyphs, key=lambda item: item[1])):
        piece = split_math_run(run, "".join(char for char, _ in group), index)
        properties = piece.find(qn("m:rPr"))
        if style_pair is None:
            yield piece
            continue
        if properties is None:
            properties = OxmlElement("m:rPr")
            piece.insert(0, properties)
        # Normal text and math script/style are alternatives in the OMML schema.
        for key in ("m:lit", "m:nor", "m:scr", "m:sty"):
            old = properties.find(qn(key))
            if old is not None:
                properties.remove(old)
        # Mark mathematical glyphs, including operators, for lossless LaTeX readback.
        properties.insert(0, OxmlElement("m:lit"))
        properties.insert(1, OxmlElement("m:nor"))
        word = piece.find(qn("w:rPr"))
        if word is None:
            word = OxmlElement("w:rPr")
            properties.addnext(word)
        bold, italic = style_pair
        if word.find(qn("w:b")) is None:
            word.get_or_add_b().val = bold
        if word.find(qn("w:i")) is None:
            word.get_or_add_i().val = italic
        word.get_or_add_noProof().val = True
        yield piece
    run.getparent().remove(run)
