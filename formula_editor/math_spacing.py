"""Context-sensitive spacing for editable Office Math in Word and PowerPoint."""
import re
from copy import deepcopy
from unicodedata import category, normalize

from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn


_THIN = "\u2009"
_MEDIUM = "\u205f"
_HAIR = "\u200a"
_NEGATIVE_THIN = "\u2060"
_BINARY = {"+": _MEDIUM, "-": _MEDIUM, "−": _MEDIUM,
           "·": _THIN, "⋅": _THIN, "×": _THIN}
_OBJECT = "\ufffc"  # One complete operand, such as a fraction or a delimited expression.
_SIGNIFICANT = re.compile(r"[^\s\u200b\u2060]")
_COMPACT = {qn("m:" + n) for n in ("sub", "sup", "lim", "deg", "fName")}
_RUN = qn("m:r")
_TEXT = qn("m:t")
_RUN_PARTS = {qn("m:rPr"), qn("w:rPr"), _TEXT}
_MATH = "{" + nsmap["m"] + "}"
_FUNCTIONS = frozenset("sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh coth "
                       "exp ln log lg lim sup inf max min det gcd".split())


def property_enabled(props, key):
    item = props.find(qn(key)) if props is not None else None
    return item is not None and item.get(qn(key.split(":")[0] + ":val"), "1") not in ("0", "false", "off")


def is_upright_anchor(node):
    """Identify our hidden zero-size phantom that shields Word stretchy glyphs from run italic/bold."""
    if node is None or node.tag != qn("m:phant"):
        return False
    props = node.find(qn("m:phantPr"))
    if props is None:
        return False
    show = props.find(qn("m:show"))
    if show is None or show.get(qn("m:val")) not in ("0", "false", "off"):
        return False
    if not all(property_enabled(props, "m:" + key) for key in ("zeroWid", "zeroAsc", "zeroDesc")):
        return False
    base = node.find(qn("m:e"))
    return base is not None and all(child.tag == qn("m:argPr") for child in base)


def strip_upright_anchor(equation):
    """Remove any leading upright-style anchor phantom before LaTeX export or restyling."""
    for owner in equation.iter(qn("m:oMath")):
        while len(owner) > 0 and is_upright_anchor(owner[0]):
            owner.remove(owner[0])


def split_math_run(run, text, offset):
    piece = deepcopy(run)
    value = piece.find(_TEXT)
    value.text = text
    if text != text.strip():
        value.set(qn("xml:space"), "preserve")
    if offset:
        for key in ("m:brk", "m:aln"):
            marker = piece.find(qn("m:rPr") + "/" + qn(key))
            if marker is not None:
                marker.getparent().remove(marker)
    run.addprevious(piece)
    return piece


def _property(element, name, value):
    child = OxmlElement("m:" + name)
    child.set(qn("m:val"), value)
    element.append(child)


def _pad(run, left, right, delimiter):
    # A non-growing OMML delimiter can use mathematical spaces as its two
    # boundaries. Their widths scale with the equation, even for Symbol PUA
    # glyphs that PowerPoint cannot classify. The math text remains one glyph.
    if delimiter is None:
        delimiter = OxmlElement("m:d")
        props = OxmlElement("m:dPr")
        delimiter.append(props)
        _property(props, "begChr", left)
        _property(props, "endChr", right)
        _property(props, "grow", "0")
        base = OxmlElement("m:e")
        delimiter.append(base)
    else:
        props = delimiter.find(qn("m:dPr"))
        props.find(qn("m:begChr")).set(qn("m:val"), left)
        props.find(qn("m:endChr")).set(qn("m:val"), right)
        base = delimiter.find(qn("m:e"))
    run.addprevious(delimiter)
    base.append(run)


def unwrap_binary_spacing(equation, run_text):
    """Remove only our single-operator layout before LaTeX export or restyling."""
    unwrapped = {}
    for delimiter in list(equation.iter(qn("m:d"))):
        props = delimiter.find(qn("m:dPr"))
        bases = delimiter.findall(qn("m:e"))
        if props is None or len(bases) != 1:
            continue
        bounds = [props.find(qn("m:" + k)) for k in ("begChr", "endChr")]
        if any(b is None for b in bounds):
            continue
        values = {b.get(qn("m:val")) for b in bounds}
        if not values <= {"", _THIN, _MEDIUM, _HAIR} or values == {""}:
            continue
        children = [c for c in bases[0] if c.tag != qn("m:argPr")]
        if len(children) == 1 and children[0].tag == _RUN and run_text(children[0]) in _BINARY:
            delimiter.getparent().replace(delimiter, children[0])
            unwrapped[children[0]] = delimiter
    return unwrapped


def _compact(parent):
    for node in (parent, *parent.iterancestors()):
        if node.tag in _COMPACT:
            return True
        if node.tag == qn("m:box") and property_enabled(node.find(qn("m:boxPr")), "m:opEmu"):
            return True
        size = node.find(qn("m:argPr") + "/" + qn("m:argSz"))
        if size is not None and size.get(qn("m:val"), "").startswith("-"):
            return True
    return False


def _row(parent, run_text):
    """Keep run offsets within this argument; nested structures count as atoms."""
    fragments, spans = [], []
    offset = 0
    for item in parent:
        if item.tag == _RUN:
            text = run_text(item)
            props = item.find(qn("m:rPr"))
            normal, literal = property_enabled(props, "m:nor"), property_enabled(props, "m:lit")
            if normal and not literal:
                if _SIGNIFICANT.search(text):
                    text = _OBJECT  # Operators written inside prose stay literal.
            elif text in _FUNCTIONS and (
                item.find("m:rPr/m:sty[@m:val='p']", nsmap) is not None or
                (normal and literal and not property_enabled(item.find(qn("w:rPr")), "w:i"))
            ):
                text = "("  # A signed function argument, e.g. sin −x.
            elif any(c in _BINARY for c in text):
                if len(item.findall(_TEXT)) == 1 and all(c.tag in _RUN_PARTS for c in item):
                    spans.append((item, offset, offset + len(text)))
        elif item.tag == qn("m:box"):
            only = item.find(qn("m:e"))
            inner = [c for c in only if c.tag != qn("m:argPr")] if only is not None else []
            text = run_text(inner[0]) if len(inner) == 1 and inner[0].tag == _RUN else ""
            if len(text) != 1:
                text = "=" if property_enabled(item.find(qn("m:boxPr")), "m:opEmu") else _OBJECT
        elif isinstance(item.tag, str) and item.tag.startswith(_MATH):
            if item.tag.endswith("Pr") or is_upright_anchor(item):
                continue
            text = _OBJECT
        else:
            continue
        fragments.append(text)
        offset += len(text)
    return "".join(fragments), spans


def _side_gap(default, explicit):
    if not explicit:
        return default
    # A LaTeX negative thin space removes 3/18 em from the automatic allowance.
    if explicit == _NEGATIVE_THIN and default == _MEDIUM:
        return _HAIR
    return ""  # A supplied space already owns this side.


def _binary_offsets(text, enclosing_bar):
    tokens = list(_SIGNIFICANT.finditer(text))
    ends_operand = False
    open_bars = {enclosing_bar} if enclosing_bar in ("|", "‖") else set()
    for index, token in enumerate(tokens):
        char = token[0]
        if char in _BINARY and ends_operand and index + 1 < len(tokens):
            following = tokens[index + 1][0]
            if category(following) not in ("Pe", "Pf") and following not in "=<>≤≥≠≈:;,*/·⋅×÷":
                pos = token.start()
                left = _side_gap(_BINARY[char], text[tokens[index - 1].end():pos])
                right = _side_gap(_BINARY[char], text[pos + 1:tokens[index + 1].start()])
                if left or right:
                    yield pos, (left, right)
        if char in "|‖":
            ends_operand = char in open_bars and ends_operand
            if ends_operand:
                open_bars.remove(char)
            else:
                open_bars.add(char)
        else:
            kind = category(char)
            ends_operand = (kind[0] in "LNM" or kind in ("Pe", "Pf")
                            or char in (_OBJECT + "∞∅!′″‴'°%‰")
                            or normalize("NFKC", char) in ("∇", "∂"))


def space_binary_operators(equation, run_text):
    unwrapped = unwrap_binary_spacing(equation, run_text)
    parents = dict.fromkeys(r.getparent() for r in equation.iter(_RUN))
    for parent in parents:
        if _compact(parent):
            continue
        text, spans = _row(parent, run_text)
        if not spans:
            continue
        # The Office transform can make the outermost bars in |x|−|y| a
        # delimiter and leave both inner bars as runs in the same argument.
        owner = parent.getparent()
        first = (owner.find("m:dPr/m:begChr", nsmap)
                 if parent.tag == qn("m:e") and owner is not None and owner.tag == qn("m:d") else None)
        matches = iter(_binary_offsets(text, first.get(qn("m:val")) if first is not None else None))
        match = next(matches, None)
        for run, start, end in spans:
            raw = run.findtext(_TEXT)
            cut = 0
            while match and match[0] < end:
                position, gaps = match
                match = next(matches, None)
                if position < start:
                    continue
                i = position - start
                if cut < i:
                    split_math_run(run, raw[cut:i], cut)
                symbol = run if len(raw) == 1 else split_math_run(run, raw[i:i + 1], i)
                _pad(symbol, *gaps, unwrapped.get(symbol))
                cut = i + 1
            if cut and len(raw) > 1:
                if cut < len(raw):
                    split_math_run(run, raw[cut:], cut)
                parent.remove(run)
