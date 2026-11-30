import os
from functools import lru_cache
from pathlib import Path

from latex2mathml.converter import convert
from lxml import etree as ET

from .chemistry import chem_to_latex, expand_chemistry

MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MATHML = "http://www.w3.org/1998/Math/MathML"


# The Office transform discards mspace. Preserve the standard TeX math spaces
# as separate text runs so the formatter can respect either side independently.
_MATH_SPACES = {3: "\u2006", 4: "\u205f", 5: "\u205f\u200a",
                18: "\u2003", 36: "\u2003\u2003", -3: "\u2060"}
_NAMED_MU = {"thinmathspace": 3, "mediummathspace": 4, "thickmathspace": 5,
             "negativethinmathspace": -3}


def _preserve_math_spaces(math):
    for space in math.iter(f"{{{MATHML}}}mspace"):
        width = space.get("width", "").strip()
        mu = _NAMED_MU.get(width)
        if mu is None and width.endswith(("em", "mu")):
            try:
                units = float(width[:-2]) * (18 if width.endswith("em") else 1)
            except ValueError:
                continue
            mu = next((n for n in _MATH_SPACES if abs(n - units) < .02), None)
        if mu in _MATH_SPACES and not (space.get("height") or space.get("depth")):
            space.tag = f"{{{MATHML}}}mtext"
            space.attrib.pop("width", None)
            space.text = _MATH_SPACES[mu]


def parse_xml(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))


@lru_cache(maxsize=1)
def stylesheet():
    override = os.environ.get("FORMULA_MML2OMML")
    if override:
        candidates = [Path(override)]
    else:
        candidates = [
            Path(root) / "Microsoft Office" / version / "MML2OMML.XSL"
            for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)")
            if (root := os.environ.get(key))
            for version in ("root/Office16", "Office16", "Office15")
        ]
    for path in candidates:
        if path.is_file():
            return ET.XSLT(ET.parse(str(path)), access_control=ET.XSLTAccessControl.DENY_ALL)
    raise ValueError("Install desktop Office or set FORMULA_MML2OMML to MML2OMML.XSL.")


def to_mathml(source, source_format="latex"):
    """Convert LaTeX (with optional \\ce/\\pu) or chem expression into Presentation MathML."""
    if not (source or "").strip():
        raise ValueError("The equation is empty.")
    try:
        if source_format == "chem":
            return convert(chem_to_latex(source))
        if source_format == "latex":
            return convert(expand_chemistry(source))
        if source_format == "mathml":
            return source
    except Exception as error:
        raise ValueError(f"Invalid {source_format} equation ({type(error).__name__}).") from error
    raise ValueError(f"Unsupported source format: {source_format}")


def to_office_math(source, source_format):
    if not source.strip():
        raise ValueError("The equation is empty.")
    try:
        xml = to_mathml(source, source_format)
        math = parse_xml(xml.encode("utf-8"))
    except ValueError:
        raise
    except Exception as error:
        raise ValueError(f"Invalid {source_format} equation ({type(error).__name__}).") from error
    if math.tag != f"{{{MATHML}}}math" or math.getroottree().docinfo.doctype:
        raise ValueError("Expected a MathML math element without a document type.")
    _preserve_math_spaces(math)
    math.set("display", "inline")
    equation = stylesheet()(math).getroot()
    if equation is None or equation.tag != f"{{{MATH}}}oMath" or not len(equation):
        raise ValueError("Could not convert the expression to Office Math.")
    return equation
