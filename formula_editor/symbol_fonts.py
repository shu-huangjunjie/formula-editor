"""Translate between Unicode mathematics and the two Windows symbol-font encodings."""
import sys
from functools import lru_cache
from unicodedata import category, name

from .font_fallback import COMPANION, FONT_DIR, PRIMARY, _windows_cmap, companion_coverage


SYMBOL = "Symbol"
EXTRA = "MT Extra"
STYLE_FACES = (SYMBOL, EXTRA, COMPANION)

# Whole glyphs from the published MT Extra encoding. Assembly pieces and accents
# that require positioning belong to Office Math's structure/layout engine.
# https://www-archive.mozilla.org/projects/mathml/fonts/encoding/mtextra
_EXTRA_SLOTS = {
    "◃": 0x3C, "▹": 0x3E, "∐": 0x43, "ƛ": 0x44, "∩": 0x49, "…": 0x4B,
    "⋯": 0x4C, "⋮": 0x4D, "⋰": 0x4E, "⋱": 0x4F, "∵": 0x51, "∪": 0x55,
    "‵": 0x60, "↦": 0x61, "↕": 0x62, "⇕": 0x63, "≻": 0x66, "ℏ": 0x68,
    "ℓ": 0x6C, "∓": 0x6D, "∘": 0x6F, "≺": 0x70, "︶": 0x7B, "︸": 0x7D,
}


@lru_cache(maxsize=1)
def _encodings():
    # A Windows symbol font maps U+F000 + a byte to a glyph. For the few
    # synonymous codepoints which share one slot, Office also accepts the low
    # byte. Using both spellings preserves e.g. Ω versus Ω on a native resave.
    aliases = {"∆", "Ω", "µ", "⁄", "⋅"}
    mappings = {SYMBOL: {}, EXTRA: {}}
    for line in (FONT_DIR / "Adobe-Symbol.txt").read_text(encoding="ascii").splitlines():
        fields = line.partition("#")[0].split()
        if not fields:
            continue
        code, slot = (int(field, 16) for field in fields)
        char = chr(code)
        if (code < 128 and char not in "!%()/+<=>[]{}|") or category(char) in ("Co", "Zs"):
            continue
        if char != "ƒ":  # An ordinary Latin variable belongs to the primary font.
            mappings[SYMBOL][char] = slot
    # Office's MathML transform commonly uses MIDDLE DOT for LaTeX \cdot.
    mappings[SYMBOL]["·"] = 0xD7
    mappings[EXTRA].update(_EXTRA_SLOTS)
    encode, decode = {}, {}
    for face, table in mappings.items():
        encode[face], decode[face] = {}, {}
        for char, slot in table.items():
            private = chr(0xF000 + slot)
            unchanged = ord(char) == slot and slot < 128
            stored = chr(slot) if char in aliases or unchanged else private
            encode[face][char] = (slot, stored)
            decode[face][stored] = char
            if unchanged:
                decode[face][private] = char  # Word may expose the high spelling via COM.
    return encode, decode


@lru_cache(maxsize=2)
def _installed_slots(face):
    if sys.platform != "win32":
        return None  # Offline authoring for Office uses the published encoding.
    filename = "symbol.ttf" if face == SYMBOL else "MTEXTRA.TTF"
    return _windows_cmap(face, filename, symbol=True) or frozenset()


def is_mapped_symbol(char):
    encodings, _ = _encodings()
    return char in encodings[SYMBOL] or char in encodings[EXTRA]


@lru_cache(maxsize=4096)
def _symbol_glyph(char):
    encodings, _ = _encodings()
    faces = (EXTRA, SYMBOL) if char == "…" else (SYMBOL, EXTRA)
    for face in faces:
        if char in encodings[face]:
            slot, stored = encodings[face][char]
            installed = _installed_slots(face)
            if installed is None or 0xF000 + slot in installed:
                return face, stored
    return None


def math_glyph(char, missing):
    glyph = _symbol_glyph(char)
    if glyph is not None:
        return glyph
    code = ord(char)
    math_symbol = is_mapped_symbol(char) or category(char) == "Sm" or name(char, "").startswith("GREEK ")
    if code in missing or (math_symbol and code in companion_coverage()):
        return COMPANION, char
    return PRIMARY, char


def decode_text(text, face, formatter_owned):
    if face not in (SYMBOL, EXTRA):
        return text
    _, decodings = _encodings()
    table = decodings[face]
    # Foreign Unicode equations may legitimately store a Latin letter in a
    # run that requests Symbol. Only interpret low-byte aliases in our runs.
    return "".join(table.get(c, c) if formatter_owned or 0xF000 <= ord(c) <= 0xF0FF else c for c in text)
