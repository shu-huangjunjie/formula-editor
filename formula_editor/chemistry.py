"""ChemType / mhchem compiler: expand \\ce{...} and \\pu{...} to standard LaTeX for Office Math."""
import re

_ARROWS = (
    ("<=>>", r"\rightleftharpoons"),
    ("<<=>", r"\rightleftharpoons"),
    ("<=>", r"\rightleftharpoons"),
    ("<-->", r"\longleftrightarrow"),
    ("<->", r"\longleftrightarrow"),
    ("->", r"\longrightarrow"),
    ("<-", r"\longleftarrow"),
)

_BOND_MAP = {
    "-": r"\text{-}",
    "=": "=",
    "#": r"\equiv",
    "~": r"\sim",
    "~-": r"\simeq",
    "~=": r"\approx",
    "~--": r"\approx",
    "-~-": r"\approx",
    "...": r"\cdots",
    "....": r"\cdots",
    "->": r"\rightarrow",
    "<-": r"\leftarrow",
}

_STATES = frozenset({"s", "l", "g", "aq"})
_CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")


def _read_balanced(text, start, open_ch="{", close_ch="}"):
    """Read balanced delimited content starting at text[start] == open_ch.

    Returns (inner_content, next_index) or raises ValueError if unbalanced.
    """
    if start >= len(text) or text[start] != open_ch:
        raise ValueError(f"Expected '{open_ch}' at position {start}.")
    depth = 0
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            i += 2
            continue
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return text[start + 1:i], i + 1
        i += 1
    raise ValueError(f"Unclosed '{open_ch}' in chemical expression.")


def _compile_annotation(raw):
    """Compile an arrow condition like 'Δ', '\\Delta', 'H2O', 'T_1', 'p_1', '催化剂', '200 °C'."""
    s = raw.strip()
    if not s:
        return ""
    if s.startswith("$") and s.endswith("$") and len(s) >= 2:
        return s[1:-1].strip()
    if "\\" in s:
        return s
    if _CJK_RE.search(s):
        return r"\text{" + s + "}"
    # Math variable with subscript/superscript like T_1, p_1, k_2, x^2
    if re.fullmatch(r"[A-Za-z](?:_(?:\{[^{}]+\}|[A-Za-z0-9]+)|\^(?:\{[^{}]+\}|[A-Za-z0-9+\-]+))+", s):
        return s
    # Short chemical condition like MnO2, H2SO4, H+, OH-, O2, Ni, Pt
    if re.fullmatch(r"[A-Z][A-Za-z0-9()+\-^_{}.]*", s) and (
        any(c.isdigit() for c in s) or s.endswith(("+", "-")) or len(s) <= 3
    ):
        return chem_to_latex(s)
    if re.fullmatch(r"[0-9.\s]+°?[CFK]", s):
        return unit_to_latex(s)
    return r"\text{" + s + "}"


def _compile_script_content(raw):
    """Compile explicit _{...} or ^{...} content inside \\ce{...}."""
    s = raw.strip()
    if not s:
        return ""
    if s.startswith("$") and s.endswith("$") and len(s) >= 2:
        return s[1:-1].strip()
    # Replace embedded $...$ math expressions
    if "$" in s:
        out = []
        i = 0
        while i < len(s):
            if s[i] == "$":
                end = s.find("$", i + 1)
                if end != -1:
                    out.append(s[i + 1:end])
                    i = end + 1
                    continue
            out.append(s[i])
            i += 1
        return "".join(out)
    # Charge shorthand like 2+, 3-, +, - or digits
    if re.fullmatch(r"[0-9]*[+\-]|\d+", s):
        return s
    if "\\" in s:
        return s
    # Plain letters like 'aq', 'max' -> upright
    if re.fullmatch(r"[A-Za-z]+", s):
        return r"\text{" + s + "}"
    return s


def _split_top_level_spaces(expr):
    """Split expr into tokens separated by whitespace outside {}, [], and $...$."""
    tokens = []
    buf = []
    brace = bracket = 0
    in_math = False
    i = 0
    n = len(expr)
    while i < n:
        ch = expr[i]
        if ch == "\\" and i + 1 < n:
            buf.append(expr[i:i + 2])
            i += 2
            continue
        if ch == "$":
            in_math = not in_math
            buf.append(ch)
            i += 1
            continue
        if not in_math:
            if ch == "{":
                brace += 1
            elif ch == "}" and brace > 0:
                brace -= 1
            elif ch == "[":
                bracket += 1
            elif ch == "]" and bracket > 0:
                bracket -= 1
        if ch.isspace() and brace == 0 and bracket == 0 and not in_math:
            if buf:
                tokens.append("".join(buf))
                buf = []
        else:
            buf.append(ch)
        i += 1
    if buf:
        tokens.append("".join(buf))
    return tokens


def _match_arrow(token):
    """If token is a reaction arrow (with optional [above][below]), return compiled LaTeX."""
    for sym, cmd in _ARROWS:
        if token.startswith(sym):
            rest = token[len(sym):]
            if not rest:
                return cmd
            if not rest.startswith("["):
                continue
            top, pos = _read_balanced(rest, 0, "[", "]")
            bot = None
            if pos < len(rest):
                if rest[pos] != "[":
                    continue
                bot, pos = _read_balanced(rest, pos, "[", "]")
                if pos != len(rest):
                    continue
            top_tex = _compile_annotation(top)
            bot_tex = _compile_annotation(bot) if bot is not None else ""
            result = cmd
            if top_tex:
                result = r"\overset{" + top_tex + "}{" + result + "}"
            if bot_tex:
                result = r"\underset{" + bot_tex + "}{" + result + "}"
            return result
    return None


def _compile_species(token):
    """Compile a single non-space chemical species token (e.g. 2Fe2(SO4)3, CuSO4.5H2O, ^{238}_{92}U)."""
    out = []
    i = 0
    n = len(token)

    # Check if the token starts with a stoichiometric fraction like 1/2 or integer/decimal coefficient.
    frac_match = re.match(r"^(\d+)/(\d+)$", token)
    if frac_match:
        return rf"\frac{{{frac_match.group(1)}}}{{{frac_match.group(2)}}}"

    # Leading stoichiometric number (e.g. 2H2O, 0.5O2, 12H+)
    at_species_start = True

    while i < n:
        ch = token[i]

        # Inline math $...$
        if ch == "$":
            end = token.find("$", i + 1)
            if end != -1:
                out.append(token[i + 1:end])
                i = end + 1
                at_species_start = False
                continue

        # Backslash commands: \bond{...}, \text{...}, or standard LaTeX commands
        if ch == "\\":
            m_cmd = re.match(r"\\([A-Za-z]+)", token[i:])
            if m_cmd:
                name = m_cmd.group(1)
                j = i + 1 + len(name)
                if name == "bond" and j < n and token[j] == "{":
                    inner, j = _read_balanced(token, j, "{", "}")
                    out.append(_BOND_MAP.get(inner.strip(), inner.strip()))
                    i = j
                    at_species_start = False
                    continue
                out.append("\\" + name)
                i = j
                # Copy immediate brace argument verbatim if present (e.g. \text{...}, \mathrm{...})
                if i < n and token[i] == "{":
                    inner, i = _read_balanced(token, i, "{", "}")
                    out.append("{" + inner + "}")
                at_species_start = False
                continue
            elif i + 1 < n:
                out.append(token[i:i + 2])
                i += 2
                at_species_start = False
                continue

        # Leading stoichiometric number right at start of species or after hydrate dot
        if at_species_start and ch.isdigit():
            m_num = re.match(r"\d+(?:\.\d+)?", token[i:])
            out.append(m_num.group(0))
            i += len(m_num.group(0))
            at_species_start = False
            continue

        # Prescript isotope notation at start of species: ^{238}_{92}U, ^14C, _{92}^{238}U
        if at_species_start and ch in ("^", "_"):
            out.append("{}")
            at_species_start = False
            # Fall through to handle ^ / _ cleanly below

        # Explicit superscript or subscript
        if ch in ("^", "_"):
            op = ch
            i += 1
            if i < n and token[i] == "{":
                inner, i = _read_balanced(token, i, "{", "}")
                out.append(op + "{" + _compile_script_content(inner) + "}")
            elif i < n and token[i] == "$":
                end = token.find("$", i + 1)
                if end != -1:
                    out.append(op + "{" + token[i + 1:end] + "}")
                    i = end + 1
                else:
                    out.append(op)
            else:
                # Shorthand charge/number like ^2+, ^3-, ^+, ^-, ^14, _92
                m_short = re.match(r"(\d*[+\-]|\d+|[A-Za-z])", token[i:])
                if m_short:
                    out.append(op + "{" + _compile_script_content(m_short.group(1)) + "}")
                    i += len(m_short.group(1))
                else:
                    out.append(op)
            continue

        # State of matter (s), (l), (g), (aq) or precipitate/gas (v), (^)
        if ch == "(":
            m_state = re.match(r"\((s|l|g|aq)\)(?=$|[^A-Za-z0-9])", token[i:])
            if m_state and out:
                out.append(r"\,(\text{" + m_state.group(1) + "})")
                i += len(m_state.group(0))
                at_species_start = False
                continue
            if token[i:i + 3] == "(v)":
                out.append(r"\downarrow")
                i += 3
                continue
            if token[i:i + 3] == "(^)":
                out.append(r"\uparrow")
                i += 3
                continue
            out.append("(")
            i += 1
            at_species_start = False
            continue

        if ch in (")", "[", "]"):
            out.append(ch)
            i += 1
            at_species_start = False
            continue

        # Brace group {...} inside a species (e.g. {H2O} or {n})
        if ch == "{":
            inner, i = _read_balanced(token, i, "{", "}")
            out.append("{" + chem_to_latex(inner) + "}")
            at_species_start = False
            continue

        # Leading stoichiometric variable after hydrate dot or species start: e.g. Fe2O3.xH2O, nH2O
        if at_species_start and ch in ("x", "y", "z", "n", "m") and i + 1 < n and "A" <= token[i + 1] <= "Z":
            out.append(ch)
            i += 1
            at_species_start = False
            continue

        # ASCII letters (chemical element symbols / groups) -> upright \text{...}
        # (\text guarantees upright rendering in Office Math even for single letters like H, O, C, N.)
        if ("A" <= ch <= "Z") or ("a" <= ch <= "z"):
            m_letters = re.match(r"[A-Za-z]+", token[i:])
            word = m_letters.group(0)
            out.append(r"\text{" + word + "}")
            i += len(word)
            at_species_start = False
            continue

        # CJK / Chinese annotations inside chemical formulas (e.g. HNO3(稀), H2SO4(浓)) -> \text{...}
        if _CJK_RE.match(ch):
            m_cjk = re.match(r"[\u3400-\u9fff\uf900-\ufaff]+", token[i:])
            out.append(r"\text{" + m_cjk.group(0) + "}")
            i += len(m_cjk.group(0))
            at_species_start = False
            continue

        # Digits after element or closing paren/bracket -> subscript integer.
        # Keep '.' separate so hydrate adducts like CuSO4.5H2O compile to \cdot 5H2O.
        if ch.isdigit():
            m_dig = re.match(r"\d+", token[i:])
            out.append("_{" + m_dig.group(0) + "}")
            i += len(m_dig.group(0))
            at_species_start = False
            continue

        # Hydrate / adduct dot ('.' or '*') between chemical moieties
        if ch in (".", "*"):
            out.append(r"\cdot ")
            i += 1
            at_species_start = True  # Next number like 5 in CuSO4.5H2O is stoichiometric!
            continue

        # Triple bond '#'
        if ch == "#":
            out.append(r"\equiv ")
            i += 1
            at_species_start = False
            continue

        # Double bond '=' inside a molecule (e.g. CH2=CH2): emit compact literal \text{=}
        # so it is not widened by mathematical equality spacing.
        if ch == "=":
            out.append(r"\text{=}")
            i += 1
            at_species_start = False
            continue

        # '+' or '-': trailing charge (e.g. H+, OH-, NH4+, e-) vs inline single bond (H-C-H)
        if ch in ("+", "-"):
            # Look ahead: if at end of token, or followed by another same charge (++, --) or state (aq)
            rem = token[i:]
            m_charge = re.match(r"^([+\-]+)(?=$|\((?:s|l|g|aq)\)|[)\]])", rem)
            if m_charge and out:
                signs = m_charge.group(1)
                charge = f"{len(signs)}{signs[0]}" if len(signs) > 1 else signs
                out.append("^{" + charge + "}")
                i += len(signs)
                continue
            if ch == "-" and out and i + 1 < n:
                # Single bond between atoms: e.g. H-C-H or CH3-CH3
                out.append(r"\text{-}")
                i += 1
                at_species_start = False
                continue
            out.append(ch)
            i += 1
            at_species_start = False
            continue

        # Any other character (Greek Unicode, degree, punctuation)
        out.append(ch)
        i += 1
        at_species_start = False

    return "".join(out)


def chem_to_latex(expr):
    """Convert an mhchem expression (the interior of \\ce{...}) to standard LaTeX."""
    raw = (expr or "").strip()
    if not raw:
        raise ValueError("Chemical expression is empty.")
    tokens = _split_top_level_spaces(raw)
    compiled = []
    for idx, tok in enumerate(tokens):
        if tok == "+":
            compiled.append("+")
        elif tok == "-":
            compiled.append("-")
        elif tok == "=":
            compiled.append("=")
        elif tok == "v" and idx > 0:
            compiled.append(r"\downarrow")
        elif tok == "^" and idx > 0:
            compiled.append(r"\uparrow")
        elif tok in ("(s)", "(l)", "(g)", "(aq)"):
            state = tok[1:-1]
            compiled.append(r"\,(\text{" + state + "})")
        else:
            arrow = _match_arrow(tok)
            if arrow is not None:
                compiled.append(arrow)
            else:
                compiled.append(_compile_species(tok))
    return " ".join(compiled)


def unit_to_latex(expr):
    """Convert a \\pu{...} physical unit expression to standard LaTeX."""
    raw = (expr or "").strip()
    if not raw:
        raise ValueError("Physical unit expression is empty.")
    tokens = _split_top_level_spaces(raw)
    out = []
    for tok in tokens:
        # Scientific notation like 1.2e-3 or 6.02E23
        m_sci = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)[eE]([+-]?\d+)", tok)
        if m_sci:
            out.append(rf"{m_sci.group(1)} \times 10^{{{m_sci.group(2)}}}")
            continue
        if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", tok):
            out.append(tok)
            continue
        # Unit token with optional slashes and exponents, e.g. m/s^2, mol-1, J/(mol*K), °C
        parts = []
        i = 0
        while i < len(tok):
            ch = tok[i]
            if ch in ("/", "(", ")", "°", "%"):
                parts.append(ch)
                i += 1
            elif ch in ("*", "."):
                parts.append(r"\cdot ")
                i += 1
            elif ch == "^":
                i += 1
                if i < len(tok) and tok[i] == "{":
                    inner, i = _read_balanced(tok, i, "{", "}")
                    parts.append("^{" + inner + "}")
                else:
                    m_exp = re.match(r"[+-]?\d+", tok[i:])
                    if m_exp:
                        parts.append("^{" + m_exp.group(0) + "}")
                        i += len(m_exp.group(0))
            elif ch.isalpha() or ch in ("μ", "µ", "Ω", "Ω", "Å"):
                m_u = re.match(r"[A-Za-zμµΩΩÅ]+", tok[i:])
                unit = m_u.group(0)
                parts.append(r"\text{" + unit + "}" if unit.isascii() else unit)
                i += len(unit)
                # Shorthand negative/positive exponent attached directly to unit: mol-1, s-2
                m_sh = re.match(r"([+-]?\d+)", tok[i:])
                if m_sh:
                    parts.append("^{" + m_sh.group(1) + "}")
                    i += len(m_sh.group(1))
            else:
                parts.append(ch)
                i += 1
        out.append("".join(parts))
    return r"\,".join(out)


def expand_chemistry(latex):
    """Expand all \\ce{...} and \\pu{...} macros inside a LaTeX string."""
    if not latex or (r"\ce" not in latex and r"\pu" not in latex):
        return latex
    out = []
    i = 0
    n = len(latex)
    while i < n:
        if latex[i] == "\\":
            # Skip escaped backslash \\
            if i + 1 < n and latex[i + 1] == "\\":
                out.append("\\\\")
                i += 2
                continue
            for macro, compiler in ((r"\ce", chem_to_latex), (r"\pu", unit_to_latex)):
                if latex.startswith(macro, i):
                    after = i + len(macro)
                    # Ensure macro is not a prefix of another command like \center
                    if after < n and latex[after].isalpha():
                        continue
                    j = after
                    while j < n and latex[j].isspace():
                        j += 1
                    if j < n and latex[j] == "{":
                        inner, end = _read_balanced(latex, j, "{", "}")
                        out.append(compiler(inner))
                        i = end
                        break
            else:
                out.append(latex[i])
                i += 1
        else:
            out.append(latex[i])
            i += 1
    return "".join(out)
